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

bool DocxConverter::loadFromDocx(
    const QByteArray& zipData, QTextDocument* doc, QMarginsF& outMargins, QColor& outPageBackground)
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
    if (files.contains(QLatin1String("word/_rels/document.xml.rels")))
    {
        QXmlStreamReader relR(files[QLatin1String("word/_rels/document.xml.rels")]);
        while (!relR.atEnd())
        {
            relR.readNext();
            if (!relR.isStartElement() || relR.name().toString() != QLatin1String("Relationship"))
                continue;
            auto a = relR.attributes();
            QString id = a.value(QLatin1String("Id")).toString();
            QString target = a.value(QLatin1String("Target")).toString();
            QString type = a.value(QLatin1String("Type")).toString();
            if (!id.isEmpty() && !target.isEmpty())
            {
                if (type.contains(QLatin1String("image")))
                {
                    // Keep the media rel target inside word/ — a "../word/document.xml"
                    // target must not alias another entry as an "image".
                    const QString mediaPath = QDir::cleanPath(QLatin1String("word/") + target);
                    if (mediaPath.startsWith(QStringLiteral("word/")) && files.contains(mediaPath))
                    {
                        ImageRel ir;
                        ir.data = files[mediaPath];
                        ir.target = target;
                        imageDataByRelId[id] = ir;
                    }
                }
                else if (type.contains(QLatin1String("hyperlink")))
                {
                    // Only allow safe external schemes; a crafted document
                    // could otherwise smuggle javascript:/file: into anchors.
                    const QString scheme = QUrl(target).scheme().toLower();
                    static const QStringList allowed = {QStringLiteral("http"),
                        QStringLiteral("https"),
                        QStringLiteral("ftp"),
                        QStringLiteral("ftps"),
                        QStringLiteral("mailto")};
                    if (allowed.contains(scheme))
                        hyperlinkTargets[id] = target;
                }
            }
        }
    }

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

        if (n == QLatin1String("sectPr"))
        {
            while (xml.readNext() != QXmlStreamReader::Invalid)
            {
                if (xml.isEndElement() && xml.name().toString() == QLatin1String("sectPr"))
                    break;
                if (!xml.isStartElement())
                    continue;
                QString sn = xml.name().toString();
                if (sn == QLatin1String("pgSz"))
                {
                    auto a = xml.attributes();
                    QString w = a.value(QLatin1String("w:w")).toString();
                    QString h = a.value(QLatin1String("w:h")).toString();
                    if (!w.isEmpty())
                        pgW = twipToPx(w.toInt());
                    if (!h.isEmpty())
                        pgH = twipToPx(h.toInt());
                }
                else if (sn == QLatin1String("pgMar"))
                {
                    auto a = xml.attributes();
                    QString top = a.value(QLatin1String("w:top")).toString();
                    QString bottom = a.value(QLatin1String("w:bottom")).toString();
                    QString left = a.value(QLatin1String("w:left")).toString();
                    QString right = a.value(QLatin1String("w:right")).toString();
                    if (!top.isEmpty())
                        margins.setTop(twipToPx(top.toInt()));
                    if (!bottom.isEmpty())
                        margins.setBottom(twipToPx(bottom.toInt()));
                    if (!left.isEmpty())
                        margins.setLeft(twipToPx(left.toInt()));
                    if (!right.isEmpty())
                        margins.setRight(twipToPx(right.toInt()));
                }
                else
                {
                    skipElement(xml);
                }
            }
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

    doc->setPageSize(QSizeF(pgW, pgH));
    outMargins = margins;
    outPageBackground = QColor(Qt::white);

    return true;
}
