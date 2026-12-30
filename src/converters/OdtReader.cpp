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
** 51 Franklin Street, Fifth Floor, Boston, MA 02110 USA.
**
****************************************************************************/
#include "OdtConverter.h"

#include "miniz.h"

#include <QByteArray>
#include <QColor>
#include <QDebug>
#include <QDir>
#include <QImage>
#include <QMarginsF>
#include <QTextBlockFormat>
#include <QTextCharFormat>
#include <QTextCursor>
#include <QTextDocument>
#include <QTextImageFormat>
#include <QTextList>
#include <QTextListFormat>
#include <QTextTable>
#include <QUrl>
#include <QUuid>
#include <QXmlStreamReader>

#include <climits>
#include <new>

// ODF (OpenDocument) namespace URIs.
static const QString NS_TEXT = QStringLiteral("urn:oasis:names:tc:opendocument:xmlns:text:1.0");
static const QString NS_TABLE = QStringLiteral("urn:oasis:names:tc:opendocument:xmlns:table:1.0");
static const QString NS_DRAW = QStringLiteral("urn:oasis:names:tc:opendocument:xmlns:drawing:1.0");
static const QString NS_STYLE = QStringLiteral("urn:oasis:names:tc:opendocument:xmlns:style:1.0");
static const QString NS_FO = QStringLiteral("urn:oasis:names:tc:opendocument:xmlns:fo:1.0");
static const QString NS_XLINK = QStringLiteral("http://www.w3.org/1999/xlink");

static const QString CONTENT_XML = QStringLiteral("content.xml");
static const QString STYLES_XML = QStringLiteral("styles.xml");
static const QString PICTURES_DIR = QStringLiteral("Pictures/");

static inline QString localName(QXmlStreamReader& r)
{
    return r.name().toString();
}

static inline bool isElement(QXmlStreamReader& r, const QString& ns, const QString& name)
{
    return r.isStartElement() && r.namespaceUri() == ns && r.name().toString() == name;
}

// Converts an ODF length (e.g. "21cm", "8.5in", "12pt") to pixels at 96 DPI.
// Returns -1 if the value cannot be parsed.
static inline qreal odtLengthToPx(QStringView value)
{
    QStringView v = value.trimmed();
    if (v.isEmpty())
        return -1;
    qreal factor = 96.0; // default: treat bare numbers as pixels
    if (v.endsWith(QLatin1String("cm"), Qt::CaseInsensitive))
    {
        factor = 96.0 / 2.54;
        v = v.chopped(2);
    }
    else if (v.endsWith(QLatin1String("mm"), Qt::CaseInsensitive))
    {
        factor = 96.0 / 25.4;
        v = v.chopped(2);
    }
    else if (v.endsWith(QLatin1String("in"), Qt::CaseInsensitive))
    {
        factor = 96.0;
        v = v.chopped(2);
    }
    else if (v.endsWith(QLatin1String("pt"), Qt::CaseInsensitive))
    {
        factor = 96.0 / 72.0;
        v = v.chopped(2);
    }
    bool ok = false;
    qreal n = v.toDouble(&ok);
    return ok ? n * factor : -1;
}

// A resolved image: data plus optional display size.
struct OdtImageRel
{
    QByteArray data;
    qreal width = -1;
    qreal height = -1;
};

// Extracts all files from the ODT zip into a map, enforcing size bounds
// against zip bombs. Returns false on unrecoverable ZIP/XML errors.
static bool extractOdtFiles(
    const QByteArray& zipData, QMap<QString, QByteArray>& files, QString* errorDetail = nullptr)
{
    if (zipData.isEmpty())
    {
        if (errorDetail)
            *errorDetail = QStringLiteral("ODT data is empty");
        return false;
    }

    mz_zip_archive zip;
    mz_zip_zero_struct(&zip);
    if (!mz_zip_reader_init_mem(&zip, zipData.constData(), zipData.size(), 0))
    {
        if (errorDetail)
            *errorDetail = QStringLiteral("Failed to open ODT ZIP archive");
        return false;
    }

    constexpr mz_uint64 kMaxEntrySize = 256ull * 1024 * 1024;
    constexpr mz_uint64 kMaxTotalSize = 512ull * 1024 * 1024;
    mz_uint64 totalSize = 0;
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
            qWarning() << "Skipping oversized ODT ZIP entry:" << st.m_filename;
            continue;
        }
        if (st.m_uncomp_size > static_cast<mz_uint64>(INT_MAX))
        {
            qWarning() << "Skipping ODT ZIP entry too large for memory:" << st.m_filename;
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
            qWarning() << "Out of memory extracting ODT ZIP entry:" << st.m_filename;
            mz_zip_reader_end(&zip);
            if (errorDetail)
                *errorDetail = QStringLiteral("Out of memory extracting ODT entry");
            return false;
        }
        if (!mz_zip_reader_extract_to_mem(&zip, i, data.data(), size, 0))
        {
            mz_zip_reader_end(&zip);
            if (errorDetail)
                *errorDetail = QStringLiteral("Failed to extract ODT ZIP entry");
            return false;
        }
        totalSize += st.m_uncomp_size;
        files[QString::fromUtf8(st.m_filename)] = data;
    }
    mz_zip_reader_end(&zip);

    if (!files.contains(CONTENT_XML))
    {
        if (errorDetail)
            *errorDetail = QStringLiteral("ODT archive is missing content.xml");
        return false;
    }
    return true;
}

// Parses styles.xml for page width/height and margins from
// <style:page-layout-properties fo:page-width="..." fo:page-height="..." .../>.
static void parseOdtPageGeometry(
    const QByteArray& stylesXml, qreal& outPageW, qreal& outPageH, QMarginsF& outMargins)
{
    QXmlStreamReader r(stylesXml);
    outPageW = 816;
    outPageH = 1056;
    outMargins = QMarginsF(96, 96, 96, 96); // 1 inch at 96 DPI

    while (!r.atEnd())
    {
        r.readNext();
        if (!r.isStartElement())
            continue;
        if (r.namespaceUri() == NS_STYLE &&
            r.name().toString() == QLatin1String("page-layout-properties"))
        {
            auto a = r.attributes();
            if (auto pageW = a.value(NS_FO, QLatin1String("page-width")); !pageW.isEmpty())
            {
                if (qreal px = odtLengthToPx(pageW); px > 0)
                    outPageW = px;
            }
            if (auto pageH = a.value(NS_FO, QLatin1String("page-height")); !pageH.isEmpty())
            {
                if (qreal px = odtLengthToPx(pageH); px > 0)
                    outPageH = px;
            }
            if (auto margin = a.value(NS_FO, QLatin1String("margin")); !margin.isEmpty())
            {
                if (qreal px = odtLengthToPx(margin); px > 0)
                    outMargins = QMarginsF(px, px, px, px);
            }
            if (auto top = a.value(NS_FO, QLatin1String("margin-top")); !top.isEmpty())
            {
                if (qreal px = odtLengthToPx(top); px > 0)
                    outMargins.setTop(px);
            }
            if (auto bottom = a.value(NS_FO, QLatin1String("margin-bottom")); !bottom.isEmpty())
            {
                if (qreal px = odtLengthToPx(bottom); px > 0)
                    outMargins.setBottom(px);
            }
            if (auto left = a.value(NS_FO, QLatin1String("margin-left")); !left.isEmpty())
            {
                if (qreal px = odtLengthToPx(left); px > 0)
                    outMargins.setLeft(px);
            }
            if (auto right = a.value(NS_FO, QLatin1String("margin-right")); !right.isEmpty())
            {
                if (qreal px = odtLengthToPx(right); px > 0)
                    outMargins.setRight(px);
            }
        }
    }
}

// Inserts image run fragments (as QTextImageFormat) into the cursor, embedding
// the image as a document resource keyed by a UUID.
static void insertOdtImage(
    QTextCursor& cursor, QTextDocument* doc, const OdtImageRel& rel, const QTextCharFormat& baseFmt)
{
    const QString resourceName =
        QStringLiteral("odt_image_%1").arg(QUuid::createUuid().toString(QUuid::WithoutBraces));
    QTextImageFormat imgFmt;
    imgFmt.setName(resourceName);
    if (rel.width > 0)
        imgFmt.setWidth(rel.width);
    if (rel.height > 0)
        imgFmt.setHeight(rel.height);
    imgFmt.setForeground(baseFmt.foreground());
    doc->addResource(QTextDocument::ImageResource, QUrl(resourceName), rel.data);
    cursor.insertImage(imgFmt);
}

// Resolves a draw:image xlink:href to embedded image data from the ODT zip.
static OdtImageRel resolveOdtImage(QXmlStreamReader& r, const QMap<QString, QByteArray>& files)
{
    OdtImageRel rel;
    auto a = r.attributes();
    QString href = a.value(NS_XLINK, QLatin1String("href")).toString();
    if (href.isEmpty())
        href = a.value(QLatin1String("href")).toString();
    if (!href.isEmpty())
    {
        // href may be relative (e.g. "Pictures/....png") or absolute-ish.
        QString key = href;
        if (key.startsWith(QLatin1String("./")))
            key = key.mid(2);
        if (files.contains(key))
        {
            rel.data = files[key];
        }
        else if (files.contains(PICTURES_DIR + key))
        {
            rel.data = files[PICTURES_DIR + key];
        }
    }
    // Optional display size from svg:width / svg:height or draw attributes.
    QString w = a.value(QStringLiteral("urn:oasis:names:tc:opendocument:xmlns:svg-compatible:1.0"),
                     QLatin1String("width"))
                    .toString();
    if (w.isEmpty())
        w = a.value(NS_DRAW, QLatin1String("width")).toString();
    if (!w.isEmpty())
    {
        if (qreal px = odtLengthToPx(w); px > 0)
            rel.width = px;
    }
    QString h = a.value(QStringLiteral("urn:oasis:names:tc:opendocument:xmlns:svg-compatible:1.0"),
                     QLatin1String("height"))
                    .toString();
    if (h.isEmpty())
        h = a.value(NS_DRAW, QLatin1String("height")).toString();
    if (!h.isEmpty())
    {
        if (qreal px = odtLengthToPx(h); px > 0)
            rel.height = px;
    }
    return rel;
}

// Parses the children of a text:p / text:h element into run fragments inserted at cursor.
// The caller is positioned on the paragraph start element; this function reads
// until the matching paragraph end element. Handles text:span (with
// style:text-properties for bold/italic/color), text:line-break, text:tab,
// draw:frame (image).
static void parseOdtParagraphContent(QXmlStreamReader& r,
    QTextCursor& cursor,
    QTextDocument* doc,
    const QMap<QString, QByteArray>& files)
{
    // depth tracks nesting inside the paragraph: 0 = at paragraph content level,
    // >0 = inside a nested element. We stop when depth drops below 0, which
    // happens on the matching paragraph end element.
    int depth = 0;

    while (!r.atEnd() && depth >= 0)
    {
        r.readNext();
        if (r.isStartElement())
        {
            ++depth;
            QString ns = r.namespaceUri().toString();
            QString n = r.name().toString();
            if (ns == NS_TEXT && n == QLatin1String("span"))
            {
                // A text:span may contain a style:text-properties child that
                // carries run-level formatting (bold, italic, color, ...).
                QTextCharFormat spanFmt = cursor.charFormat();
                r.readNext();
                if (r.isStartElement() && r.namespaceUri() == NS_STYLE &&
                    r.name().toString() == QLatin1String("text-properties"))
                {
                    auto a = r.attributes();
                    if (auto fw = a.value(NS_FO, QLatin1String("font-weight")); !fw.isEmpty())
                    {
                        if (fw.toString().toLower() == QLatin1String("bold"))
                            spanFmt.setFontWeight(QFont::Bold);
                    }
                    if (a.value(NS_FO, QLatin1String("font-style")).toString().toLower() ==
                        QLatin1String("italic"))
                        spanFmt.setFontItalic(true);
                    if (a.value(NS_FO, QLatin1String("text-underline-style")).toString() ==
                        QLatin1String("solid"))
                        spanFmt.setFontUnderline(true);
                    if (auto color = a.value(NS_FO, QLatin1String("color")); !color.isEmpty())
                    {
                        QColor c(color.toString());
                        if (c.isValid())
                            spanFmt.setForeground(c);
                    }
                    // Skip to the end of style:text-properties.
                    int propDepth = 1;
                    while (!r.atEnd() && propDepth > 0)
                    {
                        r.readNext();
                        if (r.isStartElement())
                            ++propDepth;
                        else if (r.isEndElement())
                            --propDepth;
                    }
                }

                // Read the text content of the span (including nested spans).
                QString text;
                int spanDepth = depth; // depth already accounts for text:span
                while (!r.atEnd() && spanDepth > 0)
                {
                    r.readNext();
                    if (r.isStartElement())
                    {
                        ++spanDepth;
                        QString childNs = r.namespaceUri().toString();
                        QString childN = r.name().toString();
                        if (childNs == NS_DRAW && childN == QLatin1String("image"))
                        {
                            OdtImageRel rel = resolveOdtImage(r, files);
                            if (!rel.data.isEmpty())
                                insertOdtImage(cursor, doc, rel, spanFmt);
                        }
                        else if (childNs == NS_DRAW && childN == QLatin1String("frame"))
                        {
                            // draw:frame wraps draw:image; recurse into it.
                            int frameDepth = spanDepth;
                            while (!r.atEnd() && spanDepth >= frameDepth)
                            {
                                r.readNext();
                                if (r.isStartElement())
                                    ++spanDepth;
                                else if (r.isEndElement())
                                    --spanDepth;
                                if (r.namespaceUri() == NS_DRAW &&
                                    r.name().toString() == QLatin1String("image") &&
                                    r.isStartElement())
                                {
                                    OdtImageRel rel = resolveOdtImage(r, files);
                                    if (!rel.data.isEmpty())
                                        insertOdtImage(cursor, doc, rel, spanFmt);
                                }
                            }
                        }
                        else if (childNs == NS_STYLE && childN == QLatin1String("text-properties"))
                        {
                            // Already processed above; skip its subtree.
                            int skipDepth = spanDepth;
                            while (!r.atEnd() && skipDepth > 0)
                            {
                                r.readNext();
                                if (r.isStartElement())
                                    ++skipDepth;
                                else if (r.isEndElement())
                                    --skipDepth;
                            }
                        }
                    }
                    else if (r.isEndElement())
                    {
                        --spanDepth;
                    }
                    else if (r.isCharacters() && spanDepth > 0)
                    {
                        text += r.text().toString();
                    }
                }
                if (!text.isEmpty())
                    cursor.insertText(text, spanFmt);
            }
            else if (ns == NS_TEXT && n == QLatin1String("line-break"))
            {
                cursor.insertBlock();
            }
            else if (ns == NS_TEXT && n == QLatin1String("tab"))
            {
                cursor.insertText(QStringLiteral("\t"));
            }
            else if (ns == NS_DRAW && n == QLatin1String("frame"))
            {
                // A draw:frame wraps a draw:image; recurse into it.
                int frameDepth = depth;
                while (!r.atEnd() && depth > 0)
                {
                    r.readNext();
                    if (r.isStartElement())
                    {
                        ++depth;
                        if (r.namespaceUri() == NS_DRAW &&
                            r.name().toString() == QLatin1String("image"))
                        {
                            OdtImageRel rel = resolveOdtImage(r, files);
                            if (!rel.data.isEmpty())
                                insertOdtImage(cursor, doc, rel, cursor.charFormat());
                        }
                    }
                    else if (r.isEndElement())
                    {
                        --depth;
                        if (depth == frameDepth - 1)
                            break;
                    }
                }
            }
            else
            {
                // Unknown element: skip its subtree.
                while (!r.atEnd() && depth > 0)
                {
                    r.readNext();
                    if (r.isStartElement())
                        ++depth;
                    else if (r.isEndElement())
                        --depth;
                }
            }
        }
        else if (r.isEndElement())
        {
            --depth;
            if (depth <= 0)
                break; // paragraph close (</text:p> or </text:h>)
        }
        else if (r.isCharacters() && depth == 0)
        {
            // Direct text child of the paragraph.
            cursor.insertText(r.text().toString());
        }
    }
}

// Reads a table:table element and inserts a QTextTable at the cursor.
static void parseOdtTable(
    QXmlStreamReader& r, QTextCursor& cursor, const QMap<QString, QByteArray>& files)
{
    (void)files;
    int rows = 0, cols = 0;
    auto a = r.attributes();
    // table:number-rows / table:number-columns are hints; we count real cells.
    (void)a;

    QVector<QVector<QString>> cells;
    QVector<QString> currentRow;
    QString currentCellText;
    int depth = 1;

    auto flushCell = [&]() {
        if (!currentCellText.isEmpty() || !currentRow.isEmpty())
            currentRow.append(currentCellText);
        currentCellText.clear();
    };

    while (!r.atEnd() && depth > 0)
    {
        r.readNext();
        if (r.isStartElement())
        {
            ++depth;
            QString ns = r.namespaceUri().toString();
            QString n = r.name().toString();
            if (ns == NS_TABLE && n == QLatin1String("table-cell"))
            {
                currentCellText.clear();
            }
            else if (ns == NS_TABLE && n == QLatin1String("table-row"))
            {
                currentRow.clear();
            }
            else if (ns == NS_TEXT && n == QLatin1String("p"))
            {
                // Paragraph inside a cell: gather all text, including text
                // nested inside text:span elements.
                QString paraText;
                int pDepth = depth;
                while (!r.atEnd() && depth > 0)
                {
                    r.readNext();
                    if (r.isStartElement())
                        ++depth;
                    else if (r.isEndElement())
                    {
                        --depth;
                        if (depth == pDepth - 1)
                            break;
                    }
                    else if (r.isCharacters() && depth >= pDepth)
                    {
                        paraText += r.text().toString();
                    }
                }
                if (!paraText.isEmpty())
                {
                    if (!currentCellText.isEmpty())
                        currentCellText.append(QLatin1Char('\n'));
                    currentCellText.append(paraText);
                }
            }
            else if (ns == NS_DRAW && n == QLatin1String("image"))
            {
                OdtImageRel rel = resolveOdtImage(r, files);
                if (!rel.data.isEmpty())
                {
                    // Placeholder marker for images in cells (image embedding in
                    // table cells is a v2 enhancement).
                    currentCellText.append(QStringLiteral("[image]"));
                }
            }
        }
        else if (r.isEndElement())
        {
            --depth;
            QString ns = r.namespaceUri().toString();
            QString n = r.name().toString();
            if (ns == NS_TABLE && n == QLatin1String("table-cell"))
            {
                flushCell();
            }
            else if (ns == NS_TABLE && n == QLatin1String("table-row"))
            {
                flushCell();
                if (!currentRow.isEmpty())
                {
                    cells.append(currentRow);
                    cols = qMax(cols, currentRow.size());
                    currentRow.clear();
                }
                ++rows;
            }
            else if (ns == NS_TABLE && n == QLatin1String("table"))
            {
                break;
            }
        }
        else if (r.isCharacters() && depth == 1)
        {
            currentCellText += r.text().toString();
        }
    }

    if (cells.isEmpty())
        return;

    // Normalize all rows to the same column count.
    for (auto& row : cells)
        while (row.size() < cols)
            row.append(QString());

    QTextTable* table = cursor.insertTable(rows, cols);
    for (int row = 0; row < rows; ++row)
    {
        for (int col = 0; col < cols; ++col)
        {
            QTextCursor cellCursor = table->cellAt(row, col).firstCursorPosition();
            cellCursor.insertText(cells[row][col]);
        }
    }
}

bool OdtConverter::loadFromOdt(
    const QByteArray& zipData, QTextDocument* doc, QMarginsF& outMargins, QColor& outPageBackground)
{
    QMap<QString, QByteArray> files;
    QString errorDetail;
    if (!extractOdtFiles(zipData, files, &errorDetail))
    {
        qWarning() << "ODT load failed:" << errorDetail;
        return false;
    }

    const QByteArray stylesXml = files.contains(STYLES_XML) ? files[STYLES_XML] : QByteArray();
    qreal pgW = 816, pgH = 1056;
    QMarginsF margins(96, 96, 96, 96);
    parseOdtPageGeometry(stylesXml, pgW, pgH, margins);

    const QByteArray contentXml = files[CONTENT_XML];

    // Fail-safe: validate content.xml before mutating the live document.
    {
        QXmlStreamReader validator(contentXml);
        while (!validator.atEnd())
            validator.readNext();
        if (validator.hasError())
        {
            qDebug() << "XML validation error in content.xml at line" << validator.lineNumber()
                     << "column" << validator.columnNumber() << ":" << validator.errorString();
            return false;
        }
    }

    doc->clear();
    QTextCursor cursor(doc);
    bool firstBlock = true;

    QXmlStreamReader xml(contentXml);
    while (!xml.atEnd())
    {
        xml.readNext();

        if (xml.isEndElement())
        {
            if (xml.namespaceUri() == NS_TEXT && xml.name().toString() == QLatin1String("text"))
                break;
            continue;
        }
        if (!xml.isStartElement())
            continue;

        QString ns = xml.namespaceUri().toString();
        QString n = xml.name().toString();

        // Top-level office:document-content / office:body / office:text.
        if (ns == QStringLiteral("urn:oasis:names:tc:opendocument:xmlns:office:1.0") &&
            (n == QLatin1String("document-content") || n == QLatin1String("body") ||
                n == QLatin1String("text")))
        {
            continue;
        }

        if (ns == NS_TEXT && (n == QLatin1String("p") || n == QLatin1String("h")))
        {
            // Paragraph alignment from text:style-name is resolved via styles;
            // default to left. Headings use text:outline-level for level.
            Qt::Alignment align = Qt::AlignLeft;
            auto a = xml.attributes();
            if (auto alignAttr = a.value(NS_FO, QLatin1String("text-align")); !alignAttr.isEmpty())
            {
                QString al = alignAttr.toString().toLower();
                if (al == QLatin1String("center"))
                    align = Qt::AlignCenter;
                else if (al == QLatin1String("right"))
                    align = Qt::AlignRight;
                else if (al == QLatin1String("justify"))
                    align = Qt::AlignJustify;
            }

            const bool breakBeforePage =
                a.value(NS_FO, QLatin1String("break-before")).toString().toLower() ==
                QLatin1String("page");
            if (firstBlock)
            {
                QTextBlockFormat bf = cursor.blockFormat();
                bf.setAlignment(align);
                bf.setPageBreakPolicy(breakBeforePage ? QTextFormat::PageBreak_AlwaysBefore
                                                      : QTextFormat::PageBreakFlags());
                cursor.setBlockFormat(bf);
                firstBlock = false;
            }
            else
            {
                cursor.insertBlock();
                // insertBlock() inherits the previous block's format,
                // including any page-break policy; set it explicitly.
                QTextBlockFormat bf = cursor.blockFormat();
                bf.setAlignment(align);
                bf.setPageBreakPolicy(breakBeforePage ? QTextFormat::PageBreak_AlwaysBefore
                                                      : QTextFormat::PageBreakFlags());
                cursor.setBlockFormat(bf);
            }

            // Heading style: apply a larger/bolder font based on outline level.
            if (n == QLatin1String("h"))
            {
                int level = 1;
                if (auto lvl = a.value(NS_TEXT, QLatin1String("outline-level")); !lvl.isEmpty())
                    level = qBound(1, lvl.toInt(), 6);
                QTextCharFormat cf = cursor.charFormat();
                cf.setFontPointSize(16.0 - level * 1.5);
                cf.setFontWeight(QFont::Bold);
                cursor.setCharFormat(cf);
            }

            parseOdtParagraphContent(xml, cursor, doc, files);

            if (cursor.blockFormat().alignment() != align)
            {
                QTextBlockFormat bf = cursor.blockFormat();
                bf.setAlignment(align);
                cursor.setBlockFormat(bf);
            }
            continue;
        }

        if (ns == NS_TABLE && n == QLatin1String("table"))
        {
            parseOdtTable(xml, cursor, files);
            firstBlock = false;
            continue;
        }

        // text:list / text:list-item: treat list items as paragraphs.
        if (ns == NS_TEXT && n == QLatin1String("list-item"))
        {
            if (!firstBlock)
            {
                cursor.insertBlock();
            }
            firstBlock = false;
            parseOdtParagraphContent(xml, cursor, doc, files);
            continue;
        }

        // Unknown top-level element: skip its subtree.
        int depth = 1;
        while (!xml.atEnd() && depth > 0)
        {
            xml.readNext();
            if (xml.isStartElement())
                ++depth;
            else if (xml.isEndElement())
                --depth;
        }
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
