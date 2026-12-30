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

#include <QBuffer>
#include <QColor>
#include <QDebug>
#include <QImage>
#include <QMap>
#include <QMarginsF>
#include <QMetaType>
#include <QTextBlockFormat>
#include <QTextCharFormat>
#include <QTextDocument>
#include <QTextImageFormat>
#include <QTextList>
#include <QTextListFormat>
#include <QTextTable>
#include <QUrl>
#include <QUuid>
#include <QXmlStreamWriter>

// ODF namespace URIs used by the writer.
static const QString NS_OFFICE = QStringLiteral("urn:oasis:names:tc:opendocument:xmlns:office:1.0");
static const QString NS_TEXT = QStringLiteral("urn:oasis:names:tc:opendocument:xmlns:text:1.0");
static const QString NS_TABLE = QStringLiteral("urn:oasis:names:tc:opendocument:xmlns:table:1.0");
static const QString NS_DRAW = QStringLiteral("urn:oasis:names:tc:opendocument:xmlns:drawing:1.0");
static const QString NS_STYLE = QStringLiteral("urn:oasis:names:tc:opendocument:xmlns:style:1.0");
static const QString NS_FO = QStringLiteral("urn:oasis:names:tc:opendocument:xmlns:fo:1.0");
static const QString NS_SVG =
    QStringLiteral("urn:oasis:names:tc:opendocument:xmlns:svg-compatible:1.0");
static const QString NS_XLINK = QStringLiteral("http://www.w3.org/1999/xlink");
static const QString NS_META = QStringLiteral("urn:oasis:names:tc:opendocument:xmlns:meta:1.0");

static const QString MIMETYPE = QStringLiteral("mimetype");
static const QString MIMETYPE_VALUE = QStringLiteral("application/vnd.oasis.opendocument.text");
static const QString CONTENT_XML = QStringLiteral("content.xml");
static const QString STYLES_XML = QStringLiteral("styles.xml");
static const QString META_XML = QStringLiteral("meta.xml");
static const QString SETTINGS_XML = QStringLiteral("settings.xml");
static const QString MANIFEST_XML = QStringLiteral("META-INF/manifest.xml");
static const QString PICTURES_DIR = QStringLiteral("Pictures/");

static constexpr qreal PX_PER_CM = 96.0 / 2.54;

static inline QString pxToCm(qreal px)
{
    return QString::number(px / PX_PER_CM, 'f', 2) + QLatin1String("cm");
}

// Streams zip output into a QByteArray (the write target for the ODT writer).
static size_t zipAppendCallback(void* pOpaque, mz_uint64 fileOfs, const void* pBuf, size_t n)
{
    QByteArray* buffer = static_cast<QByteArray*>(pOpaque);
    if (fileOfs > static_cast<mz_uint64>(buffer->size()))
        return 0;
    if (fileOfs < static_cast<mz_uint64>(buffer->size()))
        buffer->truncate(static_cast<int>(fileOfs));
    buffer->append(static_cast<const char*>(pBuf), static_cast<int>(n));
    return n;
}

static bool addZipFile(mz_zip_archive* zip, const QString& name, const QByteArray& data)
{
    return mz_zip_writer_add_mem(
        zip, name.toUtf8().constData(), data.constData(), data.size(), MZ_BEST_COMPRESSION);
}

// Writes a run's text, splitting on soft line separators (U+2028) so that each
// line break becomes its own text:line-break instead of a literal control char.
static void writeOdtText(QXmlStreamWriter& w, const QString& text)
{
    const QStringList parts = text.split(QChar::LineSeparator);
    for (int i = 0; i < parts.size(); ++i)
    {
        if (!parts.at(i).isEmpty())
            w.writeCharacters(parts.at(i));
        if (i + 1 < parts.size())
        {
            w.writeStartElement(NS_TEXT, QLatin1String("line-break"));
            w.writeEndElement();
        }
    }
}

// Writes a single text run (QTextFragment) as a text:span with inline styling.
static void writeOdtTextRun(QXmlStreamWriter& w, const QTextCharFormat& cf, const QString& text)
{
    w.writeStartElement(NS_TEXT, QLatin1String("span"));

    w.writeStartElement(NS_STYLE, QLatin1String("text-properties"));
    if (cf.fontWeight() == QFont::Bold)
        w.writeAttribute(NS_FO, QLatin1String("font-weight"), QLatin1String("bold"));
    if (cf.fontItalic())
        w.writeAttribute(NS_FO, QLatin1String("font-style"), QLatin1String("italic"));
    if (cf.fontUnderline())
        w.writeAttribute(NS_FO, QLatin1String("text-underline-style"), QLatin1String("solid"));
    if (cf.fontStrikeOut())
        w.writeAttribute(NS_FO, QLatin1String("text-line-through-style"), QLatin1String("solid"));
    QColor color = cf.foreground().color();
    if (color.isValid())
        w.writeAttribute(NS_FO, QLatin1String("color"), color.name().mid(1));
    w.writeEndElement(); // style:text-properties

    if (!text.isEmpty())
        writeOdtText(w, text);

    w.writeEndElement(); // text:span
}

// Writes an image fragment as a draw:frame containing draw:image. Returns the
// package picture name used for the href (empty if the image could not be
// written).
static QString writeOdtImage(QXmlStreamWriter& w,
    const QTextDocument* doc,
    const QTextImageFormat& imgFmt,
    int& imageCounter,
    QMap<QString, QString>& resourceToPicName,
    QMap<QString, QByteArray>& embeddedImages)
{
    QString resourceName = imgFmt.name();
    if (resourceName.isEmpty())
        return QString();

    // Reuse an already-written picture for the same resource.
    if (resourceToPicName.contains(resourceName))
    {
        const QString picName = resourceToPicName[resourceName];
        w.writeStartElement(NS_DRAW, QLatin1String("frame"));
        w.writeAttribute(NS_TEXT, QLatin1String("anchor-type"), QLatin1String("as-char"));
        w.writeStartElement(NS_DRAW, QLatin1String("image"));
        w.writeAttribute(NS_XLINK, QLatin1String("href"), picName);
        if (imgFmt.width() > 0)
            w.writeAttribute(NS_SVG, QLatin1String("width"), pxToCm(imgFmt.width()));
        if (imgFmt.height() > 0)
            w.writeAttribute(NS_SVG, QLatin1String("height"), pxToCm(imgFmt.height()));
        w.writeEndElement(); // draw:image
        w.writeEndElement(); // draw:frame
        return picName;
    }

    QUrl url(resourceName);
    QVariant res = doc->resource(QTextDocument::ImageResource, url);
    QImage img;
    if (!res.isNull())
    {
        if (res.userType() == qMetaTypeId<QImage>())
            img = res.value<QImage>();
        else if (res.userType() == qMetaTypeId<QByteArray>())
            img = QImage::fromData(res.toByteArray());
    }
    if (img.isNull())
        return QString();

    QByteArray ba;
    QBuffer buf(&ba);
    buf.open(QIODevice::WriteOnly);
    if (!img.save(&buf, "PNG"))
        return QString();

    ++imageCounter;
    const QString picName =
        QStringLiteral("Pictures/image%1.png").arg(imageCounter, 4, 10, QChar(QLatin1Char('0')));
    resourceToPicName[resourceName] = picName;
    embeddedImages[picName] = ba;

    w.writeStartElement(NS_DRAW, QLatin1String("frame"));
    w.writeAttribute(NS_TEXT, QLatin1String("anchor-type"), QLatin1String("as-char"));
    w.writeStartElement(NS_DRAW, QLatin1String("image"));
    w.writeAttribute(NS_XLINK, QLatin1String("href"), picName);
    if (imgFmt.width() > 0)
        w.writeAttribute(NS_SVG, QLatin1String("width"), pxToCm(imgFmt.width()));
    if (imgFmt.height() > 0)
        w.writeAttribute(NS_SVG, QLatin1String("height"), pxToCm(imgFmt.height()));
    w.writeEndElement(); // draw:image
    w.writeEndElement(); // draw:frame
    return picName;
}

QByteArray OdtConverter::saveToOdt(
    const QTextDocument* doc, const QMarginsF& margins, const QColor& pageBackground)
{
    QByteArray zipBuffer;
    mz_zip_archive zip;
    mz_zip_zero_struct(&zip);
    zip.m_pWrite = zipAppendCallback;
    zip.m_pIO_opaque = &zipBuffer;
    if (!mz_zip_writer_init_v2(&zip, 0, 0))
        return {};

    // 1. mimetype MUST be the first entry and MUST be stored uncompressed.
    const QByteArray mimeValue = MIMETYPE_VALUE.toUtf8();
    if (!mz_zip_writer_add_mem(
            &zip, MIMETYPE.toUtf8().constData(), mimeValue.constData(), mimeValue.size(), 0))
    {
        mz_zip_writer_end(&zip);
        return {};
    }

    // 2. content.xml
    QMap<QString, QString> resourceToPicName;
    QMap<QString, QByteArray> embeddedImages;
    int imageCounter = 0;

    {
        QString xml;
        QXmlStreamWriter w(&xml);
        w.setAutoFormatting(false);
        w.writeStartDocument();
        w.writeStartElement(NS_OFFICE, QLatin1String("document-content"));
        w.writeAttribute(NS_OFFICE, QLatin1String("version"), QLatin1String("1.2"));
        w.writeNamespace(NS_TEXT, QLatin1String("text"));
        w.writeNamespace(NS_TABLE, QLatin1String("table"));
        w.writeNamespace(NS_DRAW, QLatin1String("draw"));
        w.writeNamespace(NS_STYLE, QLatin1String("style"));
        w.writeNamespace(NS_FO, QLatin1String("fo"));
        w.writeNamespace(NS_SVG, QLatin1String("svg"));
        w.writeNamespace(NS_XLINK, QLatin1String("xlink"));

        w.writeStartElement(NS_OFFICE, QLatin1String("body"));
        w.writeStartElement(NS_OFFICE, QLatin1String("text"));

        // Track unique lists for text:list output.
        QSet<quintptr> seenLists;

        QTextBlock block = doc->begin();
        while (block.isValid())
        {
            QTextList* list = block.textList();
            if (list)
            {
                quintptr ptr = reinterpret_cast<quintptr>(list);
                if (!seenLists.contains(ptr))
                {
                    seenLists.insert(ptr);

                    w.writeStartElement(NS_TEXT, QLatin1String("list"));
                    w.writeAttribute(NS_TEXT, QLatin1String("style-name"), QLatin1String("List"));

                    QTextBlock b = block;
                    while (b.isValid() && b.textList() == list)
                    {
                        w.writeStartElement(NS_TEXT, QLatin1String("list-item"));
                        w.writeStartElement(NS_TEXT, QLatin1String("p"));
                        w.writeAttribute(NS_STYLE,
                            QLatin1String("paragraph-style-name"),
                            QLatin1String("Text Body"));

                        QTextCursor cursor(b);
                        cursor.select(QTextCursor::BlockUnderCursor);
                        QString text = cursor.selectedText();

                        w.writeStartElement(NS_TEXT, QLatin1String("span"));
                        w.writeStartElement(NS_STYLE, QLatin1String("text-properties"));
                        w.writeAttribute(
                            NS_FO, QLatin1String("font-weight"), QLatin1String("bold"));
                        w.writeEndElement(); // style:text-properties
                        writeOdtText(w, text);
                        w.writeEndElement(); // text:span
                        w.writeEndElement(); // text:p
                        w.writeEndElement(); // text:list-item

                        b = b.next();
                    }
                    w.writeEndElement(); // text:list
                    block = b;
                    continue;
                }
            }

            // Table: if the block is inside a QTextTable, write the whole table
            // from the first cell and skip past it.
            QTextCursor probeCursor(block);
            QTextTable* probeTable = probeCursor.currentTable();
            if (probeTable)
            {
                QTextCursor firstCursor = probeTable->cellAt(0, 0).firstCursorPosition();
                if (firstCursor.block() == block)
                {
                    w.writeStartElement(NS_TABLE, QLatin1String("table"));
                    w.writeAttribute(NS_TABLE, QLatin1String("style-name"), QLatin1String("Table"));

                    for (int row = 0; row < probeTable->rows(); ++row)
                    {
                        w.writeStartElement(NS_TABLE, QLatin1String("table-row"));
                        for (int col = 0; col < probeTable->columns(); ++col)
                        {
                            w.writeStartElement(NS_TABLE, QLatin1String("table-cell"));
                            w.writeAttribute(
                                NS_TABLE, QLatin1String("style-name"), QLatin1String("Table Cell"));

                            QTextCursor cellCursor =
                                probeTable->cellAt(row, col).firstCursorPosition();
                            w.writeStartElement(NS_TEXT, QLatin1String("p"));
                            w.writeAttribute(NS_STYLE,
                                QLatin1String("paragraph-style-name"),
                                QLatin1String("Text Body"));

                            bool cellHadContent = false;
                            for (QTextBlock::iterator it = cellCursor.block().begin(); !it.atEnd();
                                ++it)
                            {
                                QTextFragment fragment = it.fragment();
                                if (!fragment.isValid())
                                    continue;
                                QTextCharFormat cf = fragment.charFormat();
                                QString text = fragment.text();

                                if (cf.isImageFormat())
                                {
                                    QTextImageFormat imgFmt = cf.toImageFormat();
                                    writeOdtImage(w,
                                        doc,
                                        imgFmt,
                                        imageCounter,
                                        resourceToPicName,
                                        embeddedImages);
                                    cellHadContent = true;
                                    continue;
                                }

                                writeOdtTextRun(w, cf, text);
                                cellHadContent = true;
                            }

                            if (!cellHadContent)
                                writeOdtText(w, QString());

                            w.writeEndElement(); // text:p
                            w.writeEndElement(); // table:table-cell
                        }
                        w.writeEndElement(); // table:table-row
                    }

                    w.writeEndElement(); // table:table
                }

                // Skip past the entire table.
                block = probeTable->lastCursorPosition().block().next();
                continue;
            }

            // Regular paragraph.
            w.writeStartElement(NS_TEXT, QLatin1String("p"));
            w.writeAttribute(
                NS_STYLE, QLatin1String("paragraph-style-name"), QLatin1String("Text Body"));

            const QTextBlock prevBlock = block.previous();
            const bool prevFlagged = prevBlock.isValid() &&
                doc->frameAt(prevBlock.position()) == doc->rootFrame() &&
                (prevBlock.blockFormat().pageBreakPolicy() & QTextFormat::PageBreak_AlwaysBefore);
            if ((block.blockFormat().pageBreakPolicy() & QTextFormat::PageBreak_AlwaysBefore) &&
                !prevFlagged)
                w.writeAttribute(NS_FO, QLatin1String("break-before"), QLatin1String("page"));

            Qt::Alignment align = block.blockFormat().alignment();
            if (align != Qt::AlignLeft)
            {
                QString al;
                if (align == Qt::AlignCenter)
                    al = QLatin1String("center");
                else if (align == Qt::AlignRight)
                    al = QLatin1String("right");
                else if (align == Qt::AlignJustify)
                    al = QLatin1String("justify");
                w.writeAttribute(NS_FO, QLatin1String("text-align"), al);
            }

            bool blockHadContent = false;
            for (QTextBlock::iterator it = block.begin(); !it.atEnd(); ++it)
            {
                QTextFragment fragment = it.fragment();
                if (!fragment.isValid())
                    continue;
                QTextCharFormat cf = fragment.charFormat();
                QString text = fragment.text();

                if (cf.isImageFormat())
                {
                    QTextImageFormat imgFmt = cf.toImageFormat();
                    writeOdtImage(w, doc, imgFmt, imageCounter, resourceToPicName, embeddedImages);
                    blockHadContent = true;
                    continue;
                }

                writeOdtTextRun(w, cf, text);
                blockHadContent = true;
            }

            if (!blockHadContent)
                writeOdtText(w, QString());

            w.writeEndElement(); // text:p

            block = block.next();
        }

        w.writeEndElement(); // office:text
        w.writeEndElement(); // office:body
        w.writeEndElement(); // office:document-content
        w.writeEndDocument();

        if (!addZipFile(&zip, CONTENT_XML, xml.toUtf8()))
        {
            mz_zip_writer_end(&zip);
            return {};
        }
    }

    // 3. styles.xml (page geometry + default styles)
    {
        QString xml;
        QXmlStreamWriter w(&xml);
        w.setAutoFormatting(false);
        w.writeStartDocument();
        w.writeStartElement(NS_OFFICE, QLatin1String("document-styles"));
        w.writeAttribute(NS_OFFICE, QLatin1String("version"), QLatin1String("1.2"));
        w.writeNamespace(NS_STYLE, QLatin1String("style"));
        w.writeNamespace(NS_FO, QLatin1String("fo"));
        w.writeNamespace(NS_TEXT, QLatin1String("text"));

        w.writeStartElement(NS_OFFICE, QLatin1String("styles"));

        // Default style.
        w.writeStartElement(NS_STYLE, QLatin1String("default-style"));
        w.writeStartElement(NS_STYLE, QLatin1String("text-properties"));
        w.writeAttribute(NS_FO, QLatin1String("font-family"), QLatin1String("Liberation Serif"));
        w.writeAttribute(NS_FO, QLatin1String("font-size"), QLatin1String("12pt"));
        w.writeEndElement(); // style:text-properties
        w.writeEndElement(); // style:default-style

        // Page layout with geometry and margins.
        w.writeStartElement(NS_STYLE, QLatin1String("page-layout"));
        w.writeAttribute(NS_STYLE, QLatin1String("name"), QLatin1String("Report"));
        w.writeStartElement(NS_STYLE, QLatin1String("page-layout-properties"));
        w.writeAttribute(NS_FO, QLatin1String("page-width"), pxToCm(doc->pageSize().width()));
        w.writeAttribute(NS_FO, QLatin1String("page-height"), pxToCm(doc->pageSize().height()));
        w.writeAttribute(NS_FO, QLatin1String("margin-top"), pxToCm(margins.top()));
        w.writeAttribute(NS_FO, QLatin1String("margin-bottom"), pxToCm(margins.bottom()));
        w.writeAttribute(NS_FO, QLatin1String("margin-left"), pxToCm(margins.left()));
        w.writeAttribute(NS_FO, QLatin1String("margin-right"), pxToCm(margins.right()));
        if (pageBackground.isValid() && pageBackground != QColor(Qt::white))
        {
            w.writeAttribute(
                NS_FO, QLatin1String("background-color"), pageBackground.name().mid(1));
        }
        w.writeEndElement(); // style:page-layout-properties
        w.writeEndElement(); // style:page-layout

        // Master page referencing the layout.
        w.writeStartElement(NS_STYLE, QLatin1String("master-page"));
        w.writeAttribute(NS_STYLE, QLatin1String("name"), QLatin1String("Default"));
        w.writeStartElement(NS_STYLE, QLatin1String("master-page-properties"));
        w.writeAttribute(NS_STYLE, QLatin1String("page-layout-name"), QLatin1String("Report"));
        w.writeEndElement(); // style:master-page-properties
        w.writeEndElement(); // style:master-page

        // Paragraph styles.
        auto writeParagraphStyle = [&](const QString& name, const QString& parent) {
            w.writeStartElement(NS_STYLE, QLatin1String("style"));
            w.writeAttribute(NS_STYLE, QLatin1String("name"), name);
            w.writeAttribute(NS_STYLE, QLatin1String("family"), QLatin1String("paragraph"));
            if (!parent.isEmpty())
                w.writeAttribute(NS_STYLE, QLatin1String("parent-style-name"), parent);
            w.writeStartElement(NS_STYLE, QLatin1String("paragraph-properties"));
            w.writeAttribute(NS_FO, QLatin1String("margin-top"), QLatin1String("0cm"));
            w.writeAttribute(NS_FO, QLatin1String("margin-bottom"), QLatin1String("0cm"));
            w.writeEndElement(); // style:paragraph-properties
            w.writeStartElement(NS_STYLE, QLatin1String("text-properties"));
            w.writeEndElement(); // style:text-properties
            w.writeEndElement(); // style:style
        };
        writeParagraphStyle(QLatin1String("Text Body"), QString());
        writeParagraphStyle(QLatin1String("Heading"), QLatin1String("Text Body"));

        w.writeEndElement(); // office:styles
        w.writeEndElement(); // office:document-styles
        w.writeEndDocument();

        if (!addZipFile(&zip, STYLES_XML, xml.toUtf8()))
        {
            mz_zip_writer_end(&zip);
            return {};
        }
    }

    // 4. meta.xml (minimal)
    {
        QString xml;
        QXmlStreamWriter w(&xml);
        w.setAutoFormatting(false);
        w.writeStartDocument();
        w.writeStartElement(NS_OFFICE, QLatin1String("document-meta"));
        w.writeAttribute(NS_OFFICE, QLatin1String("version"), QLatin1String("1.2"));
        w.writeNamespace(NS_META, QLatin1String("meta"));
        w.writeStartElement(NS_OFFICE, QLatin1String("meta"));
        w.writeStartElement(NS_META, QLatin1String("generator"));
        w.writeCharacters(QStringLiteral("Document.Editor"));
        w.writeEndElement(); // meta:generator
        w.writeEndElement(); // office:meta
        w.writeEndElement(); // office:document-meta
        w.writeEndDocument();

        if (!addZipFile(&zip, META_XML, xml.toUtf8()))
        {
            mz_zip_writer_end(&zip);
            return {};
        }
    }

    // 5. settings.xml (minimal)
    {
        QString xml;
        QXmlStreamWriter w(&xml);
        w.setAutoFormatting(false);
        w.writeStartDocument();
        w.writeStartElement(NS_OFFICE, QLatin1String("document-settings"));
        w.writeAttribute(NS_OFFICE, QLatin1String("version"), QLatin1String("1.2"));
        w.writeStartElement(NS_OFFICE, QLatin1String("settings"));
        w.writeEndElement(); // office:settings
        w.writeEndElement(); // office:document-settings
        w.writeEndDocument();

        if (!addZipFile(&zip, SETTINGS_XML, xml.toUtf8()))
        {
            mz_zip_writer_end(&zip);
            return {};
        }
    }

    // 6. META-INF/manifest.xml
    {
        QStringList entries;
        entries << MIMETYPE << CONTENT_XML << STYLES_XML << META_XML << SETTINGS_XML;
        for (auto it = embeddedImages.constBegin(); it != embeddedImages.constEnd(); ++it)
            entries << it.key();

        QString xml;
        QXmlStreamWriter w(&xml);
        w.setAutoFormatting(false);
        w.writeStartDocument();
        w.writeStartElement(NS_OFFICE, QLatin1String("manifest"));
        w.writeAttribute(NS_OFFICE, QLatin1String("version"), QLatin1String("1.2"));
        for (const QString& path : entries)
        {
            QString mediaType;
            if (path == MIMETYPE)
                mediaType = MIMETYPE_VALUE;
            else if (path == CONTENT_XML || path == STYLES_XML || path == META_XML ||
                path == SETTINGS_XML || path == MANIFEST_XML)
                mediaType = QLatin1String("text/xml");
            else
                mediaType = QLatin1String("image/png");
            w.writeStartElement(NS_OFFICE, QLatin1String("file-entry"));
            w.writeAttribute(NS_OFFICE, QLatin1String("path"), QLatin1String("/") + path);
            w.writeAttribute(NS_OFFICE, QLatin1String("media-type"), mediaType);
            w.writeEndElement(); // office:file-entry
        }
        w.writeEndElement(); // office:manifest
        w.writeEndDocument();

        if (!addZipFile(&zip, MANIFEST_XML, xml.toUtf8()))
        {
            mz_zip_writer_end(&zip);
            return {};
        }
    }

    // Add embedded picture data as zip entries.
    for (auto it = embeddedImages.constBegin(); it != embeddedImages.constEnd(); ++it)
    {
        if (!addZipFile(&zip, it.key(), it.value()))
        {
            mz_zip_writer_end(&zip);
            return {};
        }
    }

    if (!mz_zip_writer_finalize_archive(&zip))
    {
        mz_zip_writer_end(&zip);
        return {};
    }
    bool end_ok = mz_zip_writer_end(&zip);
    if (!end_ok)
        return {};
    return zipBuffer;
}
