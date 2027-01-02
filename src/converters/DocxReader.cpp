/****************************************************************************
**
** Document.Editor - A cross-platform rich text document editor built with Qt6 and C++17.
** Copyright (C) 2027  Semagsoft
**
** This program is free software; you can redistribute it and/or modify
** it under the terms of the GNU General Public License as published by
** the Free Software Foundation; either version 2 of the License, or
** (at your option) any later version.
**
** This program is distributed in the hope that it will be useful,
** but WITHOUT ANY WARRANTY; without even the implied warranty of
** MERCHANTABILITY or FITNESS FOR A PARTICULAR PURPOSE.  See the
** GNU General Public License for more details.
**
** You should have received a copy of the GNU General Public License along
** with this program; if not, write to the Free Software Foundation, Inc.,
** 51 Franklin Street, Fifth Floor, Boston, MA 02110-1301 USA.
**
***************************************************************************/
#include "DocxConverter.h"

#include "DocxCommon.h"
#include "DocxNumberingParser.h"
#include "DocxParagraphParser.h"
#include "DocxTableParser.h"
#include "DocxXmlUtils.h"

#include "miniz.h"

#include <QByteArray>
#include <QColor>
#include <QDebug>
#include <QDir>
#include <QFileInfo>
#include <QMarginsF>
#include <QStringList>
#include <QTextCursor>
#include <QTextDocument>
#include <QUrl>
#include <QXmlStreamReader>

#include <climits>
#include <new>

// ---- section (sectPr) parsing --------------------------------------------
struct SectProps
{
    bool hasSize = false;
    QSizeF size;
    bool hasMargins = false;
    QMarginsF margins;
    QString type; // w:type val: nextPage/continuous/evenPage/oddPage
    int cols = 0;
    bool titlePage = false;
    QColor background; // from sectPr w:shd
    bool hasPgNumStart = false;
    int pgNumStart = 0;
    QString pgNumFmt;
    QMap<QString, QString> headerRelByVariant; // variant -> relId
    QMap<QString, QString> footerRelByVariant;
};

// Parses a w:sectPr element (reader positioned at its start tag).
static SectProps parseSectPrStream(QXmlStreamReader& r)
{
    SectProps sp;
    while (r.readNext() != QXmlStreamReader::Invalid)
    {
        if (r.isEndElement() && r.name().toString() == QLatin1String("sectPr"))
            break;
        if (!r.isStartElement())
            continue;
        const QString n = r.name().toString();
        auto a = r.attributes();
        auto aval = [&](const char* local) {
            return a.value(QLatin1String(local)).toString();
        };
        if (n == QLatin1String("pgSz"))
        {
            const QString w = aval("w:w"), h = aval("w:h");
            if (!w.isEmpty() && !h.isEmpty())
            {
                qreal pw = twipToPx(w.toInt()), ph = twipToPx(h.toInt());
                const QString orient = aval("w:orient");
                if (orient == QLatin1String("landscape") && pw < ph)
                    qSwap(pw, ph);
                else if (orient == QLatin1String("portrait") && pw > ph)
                    qSwap(pw, ph);
                sp.size = QSizeF(pw, ph);
                sp.hasSize = true;
            }
        }
        else if (n == QLatin1String("pgMar"))
        {
            QMarginsF m = sp.margins;
            if (!aval("w:top").isEmpty())
                m.setTop(twipToPx(aval("w:top").toInt()));
            if (!aval("w:bottom").isEmpty())
                m.setBottom(twipToPx(aval("w:bottom").toInt()));
            if (!aval("w:left").isEmpty())
                m.setLeft(twipToPx(aval("w:left").toInt()));
            if (!aval("w:right").isEmpty())
                m.setRight(twipToPx(aval("w:right").toInt()));
            sp.margins = m;
            sp.hasMargins = true;
        }
        else if (n == QLatin1String("type"))
        {
            sp.type = aval("w:val");
        }
        else if (n == QLatin1String("cols"))
        {
            sp.cols = aval("w:num").toInt();
        }
        else if (n == QLatin1String("titlePg"))
        {
            const QString v = aval("w:val");
            sp.titlePage = !(v == QLatin1String("0") || v == QLatin1String("false"));
        }
        else if (n == QLatin1String("pgNumType"))
        {
            if (!aval("w:start").isEmpty())
            {
                sp.pgNumStart = aval("w:start").toInt();
                sp.hasPgNumStart = true;
            }
            sp.pgNumFmt = aval("w:fmt");
        }
        else if (n == QLatin1String("shd"))
        {
            const QString fill = aval("w:fill");
            if (fill.size() == 6)
            {
                bool ok = false;
                const int rgb = fill.toInt(&ok, 16);
                if (ok)
                    sp.background = QColor((rgb >> 16) & 0xFF, (rgb >> 8) & 0xFF, rgb & 0xFF);
            }
        }
        else if (n == QLatin1String("headerReference") || n == QLatin1String("footerReference"))
        {
            QString variant = aval("w:type");
            if (variant.isEmpty())
                variant = QStringLiteral("default");
            const QString rid = aval("r:id");
            if (!rid.isEmpty())
            {
                if (n == QLatin1String("headerReference"))
                    sp.headerRelByVariant.insert(variant, rid);
                else
                    sp.footerRelByVariant.insert(variant, rid);
            }
        }
        else
        {
            skipElement(r);
        }
    }
    return sp;
}

static SectProps parseSectPrXml(const QString& xml)
{
    SectProps sp;
    if (xml.isEmpty())
        return sp;
    QXmlStreamReader r(xml);
    while (!r.atEnd())
    {
        r.readNext();
        if (r.isStartElement() && r.name().toString() == QLatin1String("sectPr"))
            return parseSectPrStream(r);
    }
    return sp;
}

static PageSection::BreakType breakTypeFor(const QString& type)
{
    if (type == QLatin1String("continuous"))
        return PageSection::BreakType::Continuous;
    if (type == QLatin1String("evenPage"))
        return PageSection::BreakType::EvenPage;
    if (type == QLatin1String("oddPage"))
        return PageSection::BreakType::OddPage;
    return PageSection::BreakType::NextPage;
}

static void parsePartRels(const QMap<QString, QByteArray>& files,
    const QString& relsPath,
    QMap<QString, ImageRel>& images,
    QMap<QString, QString>& links,
    QMap<QString, QString>* headerFooterTargets)
{
    if (!files.contains(relsPath))
        return;
    QXmlStreamReader relR(files[relsPath]);
    while (!relR.atEnd())
    {
        relR.readNext();
        if (!relR.isStartElement() || relR.name().toString() != QLatin1String("Relationship"))
            continue;
        auto a = relR.attributes();
        const QString id = a.value(QLatin1String("Id")).toString();
        const QString target = a.value(QLatin1String("Target")).toString();
        const QString type = a.value(QLatin1String("Type")).toString();
        if (id.isEmpty() || target.isEmpty())
            continue;
        if (type.contains(QLatin1String("image")))
        {
            const QString mediaPath = QDir::cleanPath(QLatin1String("word/") + target);
            if (mediaPath.startsWith(QStringLiteral("word/")) && files.contains(mediaPath))
            {
                ImageRel ir;
                ir.data = files[mediaPath];
                ir.target = target;
                images[id] = ir;
            }
        }
        else if (type.contains(QLatin1String("hyperlink")))
        {
            const QString scheme = QUrl(target).scheme().toLower();
            static const QStringList allowed = {QStringLiteral("http"),
                QStringLiteral("https"),
                QStringLiteral("ftp"),
                QStringLiteral("ftps"),
                QStringLiteral("mailto")};
            if (allowed.contains(scheme))
                links[id] = target;
        }
        else if (headerFooterTargets &&
            (type.endsWith(QLatin1String("/header")) || type.endsWith(QLatin1String("/footer"))))
        {
            const QString path = QDir::cleanPath(QLatin1String("word/") + target);
            if (path.startsWith(QStringLiteral("word/")))
                headerFooterTargets->insert(id, path);
        }
    }
}

// Parses a header/footer part into its own small document.
static std::shared_ptr<QTextDocument> buildHeaderFooterDoc(const QString& partPath,
    const QMap<QString, QByteArray>& files,
    const DocxStyles& styles,
    const QMap<int, NumDef>& numbering)
{
    if (!files.contains(partPath))
        return nullptr;
    const QString base = QFileInfo(partPath).fileName();
    QMap<QString, ImageRel> images;
    QMap<QString, QString> links;
    parsePartRels(files, QStringLiteral("word/_rels/%1.rels").arg(base), images, links, nullptr);

    auto doc = std::make_shared<QTextDocument>();
    doc->setPageSize(QSizeF(816, 200));
    QTextCursor cursor(doc.get());
    QMap<QPair<int, int>, QTextList*> activeLists;
    bool first = true;
    QXmlStreamReader xml(files[partPath]);
    while (!xml.atEnd())
    {
        xml.readNext();
        if (!xml.isStartElement())
            continue;
        const QString n = xml.name().toString();
        if (n == QLatin1String("p"))
        {
            ParaBuffer pb = parseParagraph(xml, images, links, styles);
            if (first)
            {
                cursor.setBlockFormat(pb.blockFmt);
                first = false;
            }
            else
            {
                cursor.insertBlock(pb.blockFmt);
            }
            insertRunsIntoCursor(cursor, pb.runs, doc.get());
        }
        else if (n == QLatin1String("tbl"))
        {
            parseTable(xml, cursor, images, links, doc.get(), activeLists, numbering, styles);
            first = false;
        }
        else if (n == QLatin1String("hdr") || n == QLatin1String("ftr") ||
            n == QLatin1String("sdt") || n == QLatin1String("sdtContent"))
        {
            continue;
        }
        else
        {
            skipElement(xml);
        }
    }
    return doc;
}

bool DocxConverter::loadFromDocx(const QByteArray& zipData,
    QTextDocument* doc,
    QMarginsF& outMargins,
    QColor& outPageBackground,
    QVector<PageSection>* outSections)
{
    if (zipData.isEmpty())
    {
        qWarning() << "DOCX data is empty";
        return false;
    }

    mz_zip_archive zip;
    mz_zip_zero_struct(&zip);
    if (!mz_zip_reader_init_mem(&zip, zipData.constData(), zipData.size(), 0))
    {
        qDebug() << "ZIP error:" << mz_zip_get_last_error(&zip);
        return false;
    }

    // Bound decompression: a tiny .docx can declare huge uncompressed sizes
    // (zip bomb) or exceed INT_MAX, which would truncate the size_t cast below.
    constexpr mz_uint64 kMaxEntrySize = 256ull * 1024 * 1024;
    constexpr mz_uint64 kMaxTotalSize = 512ull * 1024 * 1024;
    mz_uint64 totalSize = 0;
    QMap<QString, QByteArray> files;
    const mz_uint numFiles = mz_zip_reader_get_num_files(&zip);
    for (mz_uint i = 0; i < numFiles; ++i)
    {
        mz_zip_archive_file_stat st;
        if (!mz_zip_reader_file_stat(&zip, i, &st))
            continue;
        if (st.m_is_directory)
            continue;
        if (st.m_uncomp_size > kMaxEntrySize || st.m_uncomp_size > kMaxTotalSize - totalSize)
        {
            qWarning() << "Skipping oversized ZIP entry:" << st.m_filename;
            continue;
        }
        if (st.m_uncomp_size > static_cast<mz_uint64>(INT_MAX))
        {
            qWarning() << "Skipping ZIP entry too large for memory:" << st.m_filename;
            continue;
        }
        const mz_uint size = static_cast<mz_uint>(st.m_uncomp_size);
        QByteArray data;
        try
        {
            data.resize(static_cast<int>(size));
        }
        catch (const std::bad_alloc&)
        {
            qWarning() << "Out of memory extracting ZIP entry:" << st.m_filename;
            mz_zip_reader_end(&zip);
            return false;
        }
        if (!mz_zip_reader_extract_to_mem(&zip, i, data.data(), size, 0))
        {
            mz_zip_reader_end(&zip);
            return false;
        }
        totalSize += st.m_uncomp_size;
        files[QString::fromUtf8(st.m_filename)] = data;
    }
    mz_zip_reader_end(&zip);

    if (!files.contains(QLatin1String("word/document.xml")))
        return false;

    QMap<int, NumDef> numbering;
    if (files.contains(QLatin1String("word/numbering.xml")))
        numbering = parseNumbering(files[QLatin1String("word/numbering.xml")]);

    DocxStyles docxStyles;
    if (files.contains(QLatin1String("word/styles.xml")))
        docxStyles = parseDocxStyles(files[QLatin1String("word/styles.xml")]);

    QMap<QString, ImageRel> imageDataByRelId;
    QMap<QString, QString> hyperlinkTargets;
    QMap<QString, QString> headerFooterTargets; // relId -> word/headerN.xml part
    parsePartRels(files,
        QLatin1String("word/_rels/document.xml.rels"),
        imageDataByRelId,
        hyperlinkTargets,
        &headerFooterTargets);

    doc->clear();
    QTextCursor cursor(doc);
    bool firstBlock = true;

    QMap<QPair<int, int>, QTextList*> activeLists;

    qreal pgW = 816, pgH = 1056;
    QMarginsF margins(96, 96, 96, 96);

    QByteArray docXmlRaw = files[QLatin1String("word/document.xml")];

    // Fail-safe: validate document.xml before mutating the target document so a
    // malformed file cannot leave partial content behind on failure.
    {
        QXmlStreamReader validator(docXmlRaw);
        while (!validator.atEnd())
            validator.readNext();
        if (validator.hasError())
        {
            qDebug() << "XML validation error in word/document.xml at line"
                     << validator.lineNumber() << "column" << validator.columnNumber() << ":"
                     << validator.errorString();
            return false;
        }
    }

    QXmlStreamReader xml(docXmlRaw);
    QColor docBackground; // w:background at document level

    // Section tracking: curProps accumulates the sectPr that ends the
    // current section (from a paragraph's pPr or the body-level sectPr).
    QVector<PageSection> sectionAccum;
    PageSection curSection;
    SectProps curProps;
    bool finalizedFinal = false;
    QMap<QString, std::shared_ptr<QTextDocument>> headerDocCache;
    auto resolveHeaderDoc = [&](const QString& relId) -> std::shared_ptr<QTextDocument> {
        const QString part = headerFooterTargets.value(relId);
        if (part.isEmpty())
            return nullptr;
        auto it = headerDocCache.find(part);
        if (it != headerDocCache.end())
            return it.value();
        auto built = buildHeaderFooterDoc(part, files, docxStyles, numbering);
        headerDocCache.insert(part, built);
        return built;
    };
    auto finalizeSection = [&]() {
        if (curProps.hasSize)
            curSection.pageSize = curProps.size;
        if (curProps.hasMargins)
            curSection.margins = curProps.margins;
        curSection.titlePage = curProps.titlePage;
        if (curProps.background.isValid())
            curSection.background = curProps.background;
        if (curProps.cols > 0)
            curSection.columns = curProps.cols;
        if (curProps.hasPgNumStart)
            curSection.pageNumberStart = curProps.pgNumStart;
        if (!curProps.pgNumFmt.isEmpty())
            curSection.pageNumberFormat = curProps.pgNumFmt;
        for (auto it = curProps.headerRelByVariant.constBegin();
            it != curProps.headerRelByVariant.constEnd();
            ++it)
        {
            auto h = resolveHeaderDoc(it.value());
            if (it.key() == QLatin1String("first"))
                curSection.firstHeader = h;
            else if (it.key() == QLatin1String("even"))
                curSection.evenHeader = h;
            else
                curSection.header = h;
        }
        for (auto it = curProps.footerRelByVariant.constBegin();
            it != curProps.footerRelByVariant.constEnd();
            ++it)
        {
            auto f = resolveHeaderDoc(it.value());
            if (it.key() == QLatin1String("first"))
                curSection.firstFooter = f;
            else if (it.key() == QLatin1String("even"))
                curSection.evenFooter = f;
            else
                curSection.footer = f;
        }
        sectionAccum.append(curSection);
    };

    while (!xml.atEnd())
    {
        xml.readNext();

        if (xml.isEndElement())
        {
            if (xml.name().toString() == QLatin1String("document"))
                break;
            continue;
        }
        if (!xml.isStartElement())
            continue;

        QString n = xml.name().toString();

        if (n == QLatin1String("document") || n == QLatin1String("body") ||
            n == QLatin1String("sdt") || n == QLatin1String("sdtContent") ||
            n == QLatin1String("smartTag") || n == QLatin1String("ins") ||
            n == QLatin1String("customXml"))
            continue; // transparent wrappers: descend into contained blocks

        if (n == QLatin1String("p"))
        {
            ParaBuffer pb = parseParagraph(xml, imageDataByRelId, hyperlinkTargets, docxStyles);

            if (firstBlock)
            {
                cursor.setBlockFormat(pb.blockFmt);
                firstBlock = false;
            }
            else
            {
                cursor.insertBlock(pb.blockFmt);
            }

            if (cursor.blockFormat().alignment() != pb.align)
            {
                QTextBlockFormat bf = cursor.blockFormat();
                bf.setAlignment(pb.align);
                cursor.setBlockFormat(bf);
            }

            QPair<int, int> listKey(pb.numId, pb.ilvl);
            if (pb.numId >= 0 && numbering.contains(pb.numId))
            {
                const NumDef& nd = numbering[pb.numId];
                if (nd.levels.isEmpty())
                    continue;
                int level = qBound(0, pb.ilvl, nd.levels.size() - 1);
                const NumLevel& nl = nd.levels[level];

                if (!activeLists.contains(listKey))
                {
                    QTextListFormat lf;
                    lf.setStyle(nl.style);
                    lf.setIndent(nl.indent + level);
                    QTextList* list = cursor.createList(lf);
                    activeLists[listKey] = list;
                }
                activeLists[listKey]->add(cursor.block());
            }

            insertRunsIntoCursor(cursor, pb.runs, doc);

            if (!pb.sectionPrXml.isEmpty())
            {
                curProps = parseSectPrXml(pb.sectionPrXml);
                const QString nextType = curProps.type;
                finalizeSection();
                const PageSection prev = sectionAccum.last();
                curSection = PageSection();
                curSection.startBlock = cursor.block().blockNumber() + 1;
                curSection.breakType = breakTypeFor(nextType);
                curSection.pageSize = prev.pageSize;
                curSection.margins = prev.margins;
                curProps = SectProps();
            }
            continue;
        }

        if (n == QLatin1String("tbl"))
        {
            parseTable(xml,
                cursor,
                imageDataByRelId,
                hyperlinkTargets,
                doc,
                activeLists,
                numbering,
                docxStyles);
            firstBlock = false;
            continue;
        }

        if (n == QLatin1String("background"))
        {
            const QString c = xml.attributes().value(QLatin1String("w:color")).toString();
            if (c.size() == 6)
            {
                bool ok = false;
                const int rgb = c.toInt(&ok, 16);
                if (ok)
                    docBackground = QColor((rgb >> 16) & 0xFF, (rgb >> 8) & 0xFF, rgb & 0xFF);
            }
            continue;
        }

        if (n == QLatin1String("sectPr"))
        {
            curProps = parseSectPrStream(xml);
            finalizeSection();
            finalizedFinal = true;
            continue;
        }

        skipElement(xml);
    }

    if (xml.hasError())
    {
        qDebug() << "XML error:" << xml.errorString() << "at line" << xml.lineNumber();
        doc->clear();
        return false;
    }

    if (sectionAccum.isEmpty() && !finalizedFinal)
    {
        finalizeSection();
    }
    for (PageSection& sec : sectionAccum)
        if (!sec.background.isValid() && docBackground.isValid())
            sec.background = docBackground;
    if (!sectionAccum.isEmpty())
    {
        // Legacy single-geometry outs follow the first section; the full
        // section list goes to outSections when requested.
        pgW = sectionAccum.first().pageSize.width();
        pgH = sectionAccum.first().pageSize.height();
        margins = sectionAccum.first().margins;
        if (outSections)
            *outSections = sectionAccum;
    }

    doc->setPageSize(QSizeF(pgW, pgH));
    outMargins = margins;
    outPageBackground = (!sectionAccum.isEmpty() && sectionAccum.first().background.isValid())
        ? sectionAccum.first().background
        : (docBackground.isValid() ? docBackground : QColor(Qt::white));

    return true;
}
