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
#include <QSet>
#include <QTextBlockFormat>
#include <QTextCharFormat>
#include <QTextDocument>
#include <QTextImageFormat>
#include <QTextList>
#include <QTextListFormat>
#include <QTextTable>
#include <QTextTableCellFormat>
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
static const QString NS_MANIFEST =
    QStringLiteral("urn:oasis:names:tc:opendocument:xmlns:manifest:1.0");

static const QString MIMETYPE = QStringLiteral("mimetype");
static const QString MIMETYPE_VALUE = QStringLiteral("application/vnd.oasis.opendocument.text");
static const QString CONTENT_XML = QStringLiteral("content.xml");
static const QString STYLES_XML = QStringLiteral("styles.xml");
static const QString META_XML = QStringLiteral("meta.xml");
static const QString SETTINGS_XML = QStringLiteral("settings.xml");
static const QString MANIFEST_XML = QStringLiteral("META-INF/manifest.xml");

static constexpr qreal PX_PER_CM = 96.0 / 2.54;

static inline QString pxToCm(qreal px)
{
    return QString::number(px / PX_PER_CM, 'f', 3) + QLatin1String("cm");
}

// Entry writer with sizes/CRC in the local header (no data descriptor).
// LibreOffice's ODF type detection rejects a mimetype entry carrying a
// data descriptor, which the streaming add_mem path always emits.
struct MemEntrySource
{
    const char* data = nullptr;
    size_t size = 0;
};

static size_t memEntryRead(void* opaque, mz_uint64 fileOfs, void* pBuf, size_t n)
{
    auto* src = static_cast<MemEntrySource*>(opaque);
    if (fileOfs >= src->size)
        return 0;
    const size_t avail = src->size - static_cast<size_t>(fileOfs);
    const size_t take = n < avail ? n : avail;
    memcpy(pBuf, src->data + fileOfs, take);
    return take;
}

static bool addZipEntry(
    mz_zip_archive* zip, const QString& name, const QByteArray& data, mz_uint levelAndFlags)
{
    MemEntrySource src {data.constData(), static_cast<size_t>(data.size())};
    return mz_zip_writer_add_read_buf_callback(zip,
        name.toUtf8().constData(),
        memEntryRead,
        &src,
        static_cast<mz_uint64>(data.size()),
        nullptr,
        nullptr,
        0,
        levelAndFlags | MZ_ZIP_FLAG_WRITE_HEADER_SET_SIZE,
        nullptr,
        0,
        nullptr,
        0);
}

static bool addZipFile(mz_zip_archive* zip, const QString& name, const QByteArray& data)
{
    return addZipEntry(zip, name, data, MZ_BEST_COMPRESSION);
}

// ---------------------------------------------------------------------------
// Automatic-style registry. ODF consumers (LibreOffice, Word) only honor
// formatting carried by referenced styles, so every distinct char/block
// format gets a named automatic style emitted in content.xml.
// ---------------------------------------------------------------------------
struct OdtStyleRegistry
{
    struct TextStyle
    {
        QTextCharFormat fmt;
    };
    struct ParaStyle
    {
        QTextBlockFormat fmt;
        QString userStyle; // original style name (for heading detection)
        QString masterName; // ODT master page this paragraph starts
    };
    struct ListStyle
    {
        QTextListFormat::Style style = QTextListFormat::ListDisc;
        int indent = 1;
    };
    struct CellStyle
    {
        QColor background;
    };

    QMap<QString, QString> textNameByKey;
    QVector<TextStyle> textStyles;
    QMap<QString, QString> paraNameByKey;
    QVector<ParaStyle> paraStyles;
    QMap<quintptr, QString> listNameByPtr;
    QVector<ListStyle> listStyles;
    QMap<QString, QString> cellNameByKey;
    QVector<CellStyle> cellStyles;
    QSet<QString> fontFamilies;
    int maxTableCols = 0;
    QSet<quintptr> seenTables;

    static QString num(qreal v) { return QString::number(v, 'f', 3); }

    QString textKey(const QTextCharFormat& cf) const
    {
        QString k;
        k += QString::number(cf.fontWeight()) + QLatin1Char('|');
        k += (cf.fontItalic() ? QLatin1Char('1') : QLatin1Char('0'));
        k += QLatin1Char('|');
        k += (cf.fontUnderline() ? QLatin1Char('1') : QLatin1Char('0'));
        k += QLatin1Char('|');
        k += (cf.fontStrikeOut() ? QLatin1Char('1') : QLatin1Char('0'));
        k += QLatin1Char('|');
        k += num(cf.fontPointSize()) + QLatin1Char('|');
        k += cf.fontFamilies().toStringList().join(QLatin1Char(','));
        k += QLatin1Char('|');
        k += cf.foreground().color().name();
        k += QLatin1Char('|');
        k += cf.background().color().name();
        k += QLatin1Char('|');
        k += QString::number(static_cast<int>(cf.verticalAlignment()));
        k += QLatin1Char('|');
        k += QString::number(static_cast<int>(cf.fontCapitalization()));
        k += QLatin1Char('|');
        k += cf.isAnchor() ? cf.anchorHref() : QString {};
        return k;
    }

    QString textStyleName(const QTextCharFormat& cf)
    {
        const QString key = textKey(cf);
        auto it = textNameByKey.find(key);
        if (it != textNameByKey.end())
            return it.value();
        const QString name = QStringLiteral("T%1").arg(textStyles.size() + 1);
        textStyles.append({cf});
        textNameByKey.insert(key, name);
        for (const QString& f : cf.fontFamilies().toStringList())
            if (!f.isEmpty())
                fontFamilies.insert(f);
        return name;
    }

    QString paraKey(const QTextBlockFormat& bf, const QString& masterName) const
    {
        QString k;
        k += QString::number(static_cast<int>(bf.alignment())) + QLatin1Char('|');
        k += num(bf.leftMargin()) + QLatin1Char('|');
        k += num(bf.rightMargin()) + QLatin1Char('|');
        k += num(bf.topMargin()) + QLatin1Char('|');
        k += num(bf.bottomMargin()) + QLatin1Char('|');
        k += num(bf.textIndent()) + QLatin1Char('|');
        k += num(bf.lineHeight()) + QLatin1Char('|');
        k += QString::number(static_cast<int>(bf.lineHeightType())) + QLatin1Char('|');
        k += (bf.pageBreakPolicy() & QTextFormat::PageBreak_AlwaysBefore ? QLatin1Char('1')
                                                                         : QLatin1Char('0'));
        k += QLatin1Char('|');
        k += bf.background().color().name();
        k += QLatin1Char('|');
        k += bf.property(QTextFormat::UserProperty).toString();
        k += QLatin1Char('|');
        k += masterName;
        return k;
    }

    QString paraStyleName(const QTextBlockFormat& bf, const QString& masterName = {})
    {
        const QString key = paraKey(bf, masterName);
        auto it = paraNameByKey.find(key);
        if (it != paraNameByKey.end())
            return it.value();
        const QString name = QStringLiteral("P%1").arg(paraStyles.size() + 1);
        paraStyles.append({bf, bf.property(QTextFormat::UserProperty).toString(), masterName});
        paraNameByKey.insert(key, name);
        return name;
    }

    QString listStyleName(QTextList* list)
    {
        const quintptr key = reinterpret_cast<quintptr>(list);
        auto it = listNameByPtr.find(key);
        if (it != listNameByPtr.end())
            return it.value();
        const QTextListFormat lf = list->format();
        const QString name = QStringLiteral("L%1").arg(listStyles.size() + 1);
        listStyles.append({lf.style(), qMax(1, lf.indent())});
        listNameByPtr.insert(key, name);
        return name;
    }

    QString cellStyleName(const QColor& bg)
    {
        const QString key = bg.name();
        auto it = cellNameByKey.find(key);
        if (it != cellNameByKey.end())
            return it.value();
        const QString name = QStringLiteral("C%1").arg(cellStyles.size() + 1);
        cellStyles.append({bg});
        cellNameByKey.insert(key, name);
        return name;
    }
};

// "Heading 1" / "Heading_1" / "heading1" -> level 1..6, else 0.
static int headingLevelFor(const QString& userStyle)
{
    QString k = userStyle.toLower();
    k.remove(QLatin1Char(' ')).remove(QLatin1Char('_'));
    if (k.startsWith(QLatin1String("heading")))
    {
        const QString rest = k.mid(7);
        if (rest.size() == 1 && rest[0].isDigit())
        {
            const int lvl = rest[0].digitValue();
            if (lvl >= 1 && lvl <= 6)
                return lvl;
        }
    }
    return 0;
}

// Writes run text with ODF whitespace handling: tabs and soft line breaks
// become elements, space runs beyond the first become text:s.
static void writeOdtText(QXmlStreamWriter& w, const QString& text)
{
    const QStringList parts = text.split(QChar::LineSeparator);
    for (int pi = 0; pi < parts.size(); ++pi)
    {
        const QString& part = parts.at(pi);
        int i = 0;
        while (i < part.size())
        {
            const QChar ch = part.at(i);
            if (ch == QLatin1Char('\t'))
            {
                w.writeStartElement(NS_TEXT, QLatin1String("tab"));
                w.writeEndElement();
                ++i;
            }
            else if (ch == QLatin1Char(' '))
            {
                int run = 0;
                while (i + run < part.size() && part.at(i + run) == QLatin1Char(' '))
                    ++run;
                w.writeCharacters(QStringLiteral(" "));
                if (run > 1)
                {
                    w.writeStartElement(NS_TEXT, QLatin1String("s"));
                    w.writeAttribute(NS_TEXT, QLatin1String("c"), QString::number(run - 1));
                    w.writeEndElement();
                }
                i += run;
            }
            else
            {
                int run = i;
                while (run < part.size() && part.at(run) != QLatin1Char(' ') &&
                    part.at(run) != QLatin1Char('\t'))
                    ++run;
                w.writeCharacters(part.mid(i, run - i));
                i = run;
            }
        }
        if (pi + 1 < parts.size())
        {
            w.writeStartElement(NS_TEXT, QLatin1String("line-break"));
            w.writeEndElement();
        }
    }
}

// Writes an image fragment as draw:frame/draw:image. Size goes on the frame
// (where ODF consumers look for it), the href on the image.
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

    const bool cached = resourceToPicName.contains(resourceName);
    QString picName = resourceToPicName.value(resourceName);
    if (!cached)
    {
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
        picName = QStringLiteral("Pictures/image%1.png").arg(imageCounter, 4, 10, QLatin1Char('0'));
        resourceToPicName.insert(resourceName, picName);
        embeddedImages.insert(picName, ba);
    }

    w.writeStartElement(NS_DRAW, QLatin1String("frame"));
    w.writeAttribute(NS_TEXT, QLatin1String("anchor-type"), QLatin1String("as-char"));
    if (imgFmt.width() > 0)
        w.writeAttribute(NS_SVG, QLatin1String("width"), pxToCm(imgFmt.width()));
    if (imgFmt.height() > 0)
        w.writeAttribute(NS_SVG, QLatin1String("height"), pxToCm(imgFmt.height()));
    w.writeStartElement(NS_DRAW, QLatin1String("image"));
    w.writeAttribute(NS_XLINK, QLatin1String("href"), picName);
    w.writeEndElement();
    w.writeEndElement();
    return picName;
}

struct OdtWriteCtx
{
    QMap<int, QString> masterByStartBlock;
    const QTextDocument* doc = nullptr;
    OdtStyleRegistry* reg = nullptr;
    int imageCounter = 0;
    QMap<QString, QString> resourceToPicName;
    QMap<QString, QByteArray> embeddedImages;
};

// Writes all fragments of one block as inline content.
static void writeBlockRuns(QXmlStreamWriter& w, const QTextBlock& block, OdtWriteCtx& ctx)
{
    for (QTextBlock::iterator it = block.begin(); !it.atEnd(); ++it)
    {
        QTextFragment fragment = it.fragment();
        if (!fragment.isValid())
            continue;
        const QTextCharFormat cf = fragment.charFormat();
        const QString text = fragment.text();

        if (cf.isImageFormat())
        {
            writeOdtImage(w,
                ctx.doc,
                cf.toImageFormat(),
                ctx.imageCounter,
                ctx.resourceToPicName,
                ctx.embeddedImages);
            continue;
        }
        if (text.isEmpty())
            continue;

        const QString styleName = ctx.reg->textStyleName(cf);
        const bool isLink = cf.isAnchor() && !cf.anchorHref().isEmpty();
        if (isLink)
        {
            w.writeStartElement(NS_TEXT, QLatin1String("a"));
            w.writeAttribute(NS_XLINK, QLatin1String("href"), cf.anchorHref());
        }
        w.writeStartElement(NS_TEXT, QLatin1String("span"));
        w.writeAttribute(NS_TEXT, QLatin1String("style-name"), styleName);
        writeOdtText(w, text);
        w.writeEndElement(); // text:span
        if (isLink)
            w.writeEndElement(); // text:a
    }
}

// Writes one paragraph (text:p or text:h for recognized heading styles).
static void writeParagraph(QXmlStreamWriter& w, const QTextBlock& block, OdtWriteCtx& ctx)
{
    const QTextBlockFormat bf = block.blockFormat();
    const QString userStyle = bf.property(QTextFormat::UserProperty).toString();
    const int headingLevel = headingLevelFor(userStyle);
    if (headingLevel > 0)
    {
        w.writeStartElement(NS_TEXT, QLatin1String("h"));
        w.writeAttribute(NS_TEXT, QLatin1String("outline-level"), QString::number(headingLevel));
    }
    else
    {
        w.writeStartElement(NS_TEXT, QLatin1String("p"));
    }
    w.writeAttribute(NS_TEXT,
        QLatin1String("style-name"),
        ctx.reg->paraStyleName(bf, ctx.masterByStartBlock.value(block.blockNumber())));
    writeBlockRuns(w, block, ctx);
    w.writeEndElement();
}

static void writeTable(QXmlStreamWriter& w, QTextTable* table, OdtWriteCtx& ctx, qreal usableCm)
{
    w.writeStartElement(NS_TABLE, QLatin1String("table"));
    w.writeAttribute(NS_TABLE, QLatin1String("name"), QLatin1String("Table1"));
    w.writeAttribute(NS_TABLE, QLatin1String("style-name"), QLatin1String("Tbl1"));

    const int cols = table->columns();
    const QList<QTextLength> constraints = table->format().columnWidthConstraints();
    for (int c = 0; c < cols; ++c)
    {
        w.writeStartElement(NS_TABLE, QLatin1String("table-column"));
        w.writeAttribute(NS_TABLE, QLatin1String("style-name"), QStringLiteral("Col%1").arg(c + 1));
        w.writeEndElement();
    }

    for (int row = 0; row < table->rows(); ++row)
    {
        w.writeStartElement(NS_TABLE, QLatin1String("table-row"));
        for (int col = 0; col < cols;)
        {
            QTextTableCell cell = table->cellAt(row, col);
            const int cSpan = cell.columnSpan();
            const int rSpan = cell.rowSpan();
            if (cell.row() != row || cell.column() != col)
            {
                // Continuation of a merged region.
                w.writeStartElement(NS_TABLE, QLatin1String("covered-table-cell"));
                w.writeEndElement();
                ++col;
                continue;
            }
            w.writeStartElement(NS_TABLE, QLatin1String("table-cell"));
            const QColor cellBg = cell.format().toTableCellFormat().background().color();
            if (cellBg.isValid())
                w.writeAttribute(
                    NS_TABLE, QLatin1String("style-name"), ctx.reg->cellStyleName(cellBg));
            if (cSpan > 1)
                w.writeAttribute(
                    NS_TABLE, QLatin1String("number-columns-spanned"), QString::number(cSpan));
            if (rSpan > 1)
                w.writeAttribute(
                    NS_TABLE, QLatin1String("number-rows-spanned"), QString::number(rSpan));

            QTextCursor cellCursor = cell.firstCursorPosition();
            QTextBlock block = cellCursor.block();
            const int cellEnd = cell.lastPosition();
            bool wroteAny = false;
            while (block.isValid() && block.position() <= cellEnd)
            {
                writeParagraph(w, block, ctx);
                wroteAny = true;
                block = block.next();
            }
            if (!wroteAny)
            {
                w.writeStartElement(NS_TEXT, QLatin1String("p"));
                w.writeEndElement();
            }
            w.writeEndElement(); // table-cell
            col += cSpan;
        }
        w.writeEndElement(); // table-row
    }
    (void)usableCm;
    w.writeEndElement(); // table
}

// ---------------------------------------------------------------------------
// Automatic styles emission.
// ---------------------------------------------------------------------------
static void writeTextProperties(QXmlStreamWriter& w, const QTextCharFormat& cf)
{
    w.writeStartElement(NS_STYLE, QLatin1String("text-properties"));
    const QStringList families = cf.fontFamilies().toStringList();
    if (!families.isEmpty() && !families.first().isEmpty())
        w.writeAttribute(NS_STYLE, QLatin1String("font-name"), families.first());
    if (cf.fontPointSize() > 0)
    {
        QString sz = QString::number(cf.fontPointSize(), 'f', 2);
        while (sz.endsWith(QLatin1Char('0')))
            sz.chop(1);
        if (sz.endsWith(QLatin1Char('.')))
            sz.chop(1);
        w.writeAttribute(NS_FO, QLatin1String("font-size"), sz + QLatin1String("pt"));
    }
    if (cf.fontWeight() >= QFont::Bold)
        w.writeAttribute(NS_FO, QLatin1String("font-weight"), QLatin1String("bold"));
    else if (cf.fontWeight() > QFont::Normal)
        w.writeAttribute(NS_FO, QLatin1String("font-weight"), QString::number(cf.fontWeight()));
    if (cf.fontItalic())
        w.writeAttribute(NS_FO, QLatin1String("font-style"), QLatin1String("italic"));
    if (cf.fontUnderline())
        w.writeAttribute(NS_STYLE, QLatin1String("text-underline-style"), QLatin1String("solid"));
    if (cf.fontStrikeOut())
        w.writeAttribute(
            NS_STYLE, QLatin1String("text-line-through-style"), QLatin1String("solid"));
    const QColor fg = cf.foreground().color();
    if (fg.isValid())
        w.writeAttribute(NS_FO, QLatin1String("color"), fg.name());
    const QColor bg = cf.background().color();
    if (bg.isValid())
        w.writeAttribute(NS_FO, QLatin1String("background-color"), bg.name());
    if (cf.verticalAlignment() == QTextCharFormat::AlignSuperScript)
        w.writeAttribute(NS_STYLE, QLatin1String("text-position"), QLatin1String("super"));
    else if (cf.verticalAlignment() == QTextCharFormat::AlignSubScript)
        w.writeAttribute(NS_STYLE, QLatin1String("text-position"), QLatin1String("sub"));
    switch (cf.fontCapitalization())
    {
    case QFont::AllUppercase:
        w.writeAttribute(NS_STYLE, QLatin1String("text-transform"), QLatin1String("uppercase"));
        break;
    case QFont::AllLowercase:
        w.writeAttribute(NS_STYLE, QLatin1String("text-transform"), QLatin1String("lowercase"));
        break;
    case QFont::Capitalize:
        w.writeAttribute(NS_STYLE, QLatin1String("text-transform"), QLatin1String("capitalize"));
        break;
    default:
        break;
    }
    w.writeEndElement(); // style:text-properties
}

static void writeAutomaticStyles(QXmlStreamWriter& w,
    const OdtStyleRegistry& reg,
    const QMarginsF& margins,
    const QSizeF& pageSize)
{
    // Font face declarations for every family we reference by style:font-name.
    if (!reg.fontFamilies.isEmpty())
    {
        w.writeStartElement(NS_OFFICE, QLatin1String("font-face-decls"));
        for (const QString& fam : reg.fontFamilies)
        {
            w.writeStartElement(NS_STYLE, QLatin1String("font-face"));
            w.writeAttribute(NS_STYLE, QLatin1String("name"), fam);
            w.writeAttribute(NS_SVG, QLatin1String("font-family"), fam);
            w.writeEndElement();
        }
        w.writeEndElement();
    }

    w.writeStartElement(NS_OFFICE, QLatin1String("automatic-styles"));

    for (int i = 0; i < reg.textStyles.size(); ++i)
    {
        w.writeStartElement(NS_STYLE, QLatin1String("style"));
        w.writeAttribute(NS_STYLE, QLatin1String("name"), QStringLiteral("T%1").arg(i + 1));
        w.writeAttribute(NS_STYLE, QLatin1String("family"), QLatin1String("text"));
        writeTextProperties(w, reg.textStyles.at(i).fmt);
        w.writeEndElement();
    }

    for (int i = 0; i < reg.paraStyles.size(); ++i)
    {
        const QTextBlockFormat& bf = reg.paraStyles.at(i).fmt;
        w.writeStartElement(NS_STYLE, QLatin1String("style"));
        w.writeAttribute(NS_STYLE, QLatin1String("name"), QStringLiteral("P%1").arg(i + 1));
        w.writeAttribute(NS_STYLE, QLatin1String("family"), QLatin1String("paragraph"));
        if (!reg.paraStyles.at(i).masterName.isEmpty())
            w.writeAttribute(
                NS_STYLE, QLatin1String("master-page-name"), reg.paraStyles.at(i).masterName);
        w.writeStartElement(NS_STYLE, QLatin1String("paragraph-properties"));
        switch (bf.alignment())
        {
        case Qt::AlignCenter:
            w.writeAttribute(NS_FO, QLatin1String("text-align"), QLatin1String("center"));
            break;
        case Qt::AlignRight:
            w.writeAttribute(NS_FO, QLatin1String("text-align"), QLatin1String("right"));
            break;
        case Qt::AlignJustify:
            w.writeAttribute(NS_FO, QLatin1String("text-align"), QLatin1String("justify"));
            break;
        default:
            w.writeAttribute(NS_FO, QLatin1String("text-align"), QLatin1String("start"));
            break;
        }
        if (bf.leftMargin() > 0)
            w.writeAttribute(NS_FO, QLatin1String("margin-left"), pxToCm(bf.leftMargin()));
        if (bf.rightMargin() > 0)
            w.writeAttribute(NS_FO, QLatin1String("margin-right"), pxToCm(bf.rightMargin()));
        if (bf.topMargin() > 0)
            w.writeAttribute(NS_FO, QLatin1String("margin-top"), pxToCm(bf.topMargin()));
        if (bf.bottomMargin() > 0)
            w.writeAttribute(NS_FO, QLatin1String("margin-bottom"), pxToCm(bf.bottomMargin()));
        if (bf.textIndent() != 0)
            w.writeAttribute(NS_FO, QLatin1String("text-indent"), pxToCm(bf.textIndent()));
        if (bf.lineHeightType() == QTextBlockFormat::ProportionalHeight && bf.lineHeight() > 0 &&
            bf.lineHeight() != 100)
            w.writeAttribute(NS_FO,
                QLatin1String("line-height"),
                QString::number(bf.lineHeight(), 'f', 1) + QLatin1Char('%'));
        else if (bf.lineHeightType() == QTextBlockFormat::FixedHeight && bf.lineHeight() > 0)
            w.writeAttribute(NS_FO, QLatin1String("line-height"), pxToCm(bf.lineHeight()));
        if ((bf.pageBreakPolicy() & QTextFormat::PageBreak_AlwaysBefore) ||
            !reg.paraStyles.at(i).masterName.isEmpty())
            w.writeAttribute(NS_FO, QLatin1String("break-before"), QLatin1String("page"));
        if (!reg.paraStyles.at(i).masterName.isEmpty())
            w.writeAttribute(
                NS_STYLE, QLatin1String("master-page-name"), reg.paraStyles.at(i).masterName);
        const QColor bbg = bf.background().color();
        if (bbg.isValid())
            w.writeAttribute(NS_FO, QLatin1String("background-color"), bbg.name());
        w.writeEndElement(); // paragraph-properties
        // Empty text-properties keeps the style well-formed for strict readers.
        w.writeStartElement(NS_STYLE, QLatin1String("text-properties"));
        w.writeEndElement();
        w.writeEndElement(); // style
    }

    for (int i = 0; i < reg.listStyles.size(); ++i)
    {
        const auto& ls = reg.listStyles.at(i);
        w.writeStartElement(NS_STYLE, QLatin1String("style"));
        w.writeAttribute(NS_STYLE, QLatin1String("name"), QStringLiteral("L%1").arg(i + 1));
        w.writeAttribute(NS_STYLE, QLatin1String("family"), QLatin1String("list"));
        w.writeStartElement(NS_STYLE, QLatin1String("list-style"));
        const int levels = qBound(1, ls.indent, 9);
        for (int lvl = 1; lvl <= levels; ++lvl)
        {
            const bool ordered = ls.style == QTextListFormat::ListDecimal ||
                ls.style == QTextListFormat::ListLowerAlpha ||
                ls.style == QTextListFormat::ListUpperAlpha ||
                ls.style == QTextListFormat::ListLowerRoman ||
                ls.style == QTextListFormat::ListUpperRoman;
            if (ordered)
            {
                w.writeStartElement(NS_TEXT, QLatin1String("list-level-style-number"));
                w.writeAttribute(NS_TEXT, QLatin1String("level"), QString::number(lvl));
                QString fmt = QLatin1String("1");
                if (ls.style == QTextListFormat::ListLowerAlpha)
                    fmt = QLatin1String("a");
                else if (ls.style == QTextListFormat::ListUpperAlpha)
                    fmt = QLatin1String("A");
                else if (ls.style == QTextListFormat::ListLowerRoman)
                    fmt = QLatin1String("i");
                else if (ls.style == QTextListFormat::ListUpperRoman)
                    fmt = QLatin1String("I");
                w.writeAttribute(NS_TEXT, QLatin1String("num-format"), fmt);
                w.writeAttribute(NS_TEXT, QLatin1String("start-value"), QLatin1String("1"));
            }
            else
            {
                w.writeStartElement(NS_TEXT, QLatin1String("list-level-style-bullet"));
                w.writeAttribute(NS_TEXT, QLatin1String("level"), QString::number(lvl));
                QString bullet = QStringLiteral("\u2022");
                if (ls.style == QTextListFormat::ListSquare)
                    bullet = QStringLiteral("\u25aa");
                else if (ls.style == QTextListFormat::ListCircle)
                    bullet = QStringLiteral("\u25e6");
                w.writeAttribute(NS_TEXT, QLatin1String("bullet-char"), bullet);
            }
            w.writeStartElement(NS_STYLE, QLatin1String("list-level-properties"));
            w.writeAttribute(NS_TEXT, QLatin1String("space-before"), pxToCm(lvl * 24));
            w.writeAttribute(NS_TEXT, QLatin1String("min-label-width"), pxToCm(18));
            w.writeEndElement();
            w.writeEndElement(); // level style
        }
        w.writeEndElement(); // list-style
        w.writeEndElement(); // style
    }

    for (int i = 0; i < reg.cellStyles.size(); ++i)
    {
        w.writeStartElement(NS_STYLE, QLatin1String("style"));
        w.writeAttribute(NS_STYLE, QLatin1String("name"), QStringLiteral("C%1").arg(i + 1));
        w.writeAttribute(NS_STYLE, QLatin1String("family"), QLatin1String("table-cell"));
        w.writeStartElement(NS_STYLE, QLatin1String("table-cell-properties"));
        if (reg.cellStyles.at(i).background.isValid())
            w.writeAttribute(
                NS_FO, QLatin1String("background-color"), reg.cellStyles.at(i).background.name());
        w.writeEndElement();
        w.writeEndElement();
    }

    if (reg.maxTableCols > 0)
    {
        // Table + column styles.
        const qreal usableCmQ =
            qMax<qreal>(1.0, (pageSize.width() - margins.left() - margins.right()) / PX_PER_CM);
        w.writeStartElement(NS_STYLE, QLatin1String("style"));
        w.writeAttribute(NS_STYLE, QLatin1String("name"), QLatin1String("Tbl1"));
        w.writeAttribute(NS_STYLE, QLatin1String("family"), QLatin1String("table"));
        w.writeStartElement(NS_STYLE, QLatin1String("table-properties"));
        w.writeAttribute(NS_TABLE,
            QLatin1String("width"),
            QString::number(usableCmQ, 'f', 3) + QLatin1String("cm"));
        w.writeEndElement();
        w.writeEndElement();

        const qreal colCm = usableCmQ / reg.maxTableCols;
        for (int c = 1; c <= reg.maxTableCols; ++c)
        {
            w.writeStartElement(NS_STYLE, QLatin1String("style"));
            w.writeAttribute(NS_STYLE, QLatin1String("name"), QStringLiteral("Col%1").arg(c));
            w.writeAttribute(NS_STYLE, QLatin1String("family"), QLatin1String("table-column"));
            w.writeStartElement(NS_STYLE, QLatin1String("table-column-properties"));
            w.writeAttribute(NS_STYLE,
                QLatin1String("column-width"),
                QString::number(colCm, 'f', 3) + QLatin1String("cm"));
            w.writeEndElement();
            w.writeEndElement();
        }
    }

    w.writeEndElement(); // office:automatic-styles
}

QByteArray OdtConverter::saveToOdt(const QTextDocument* doc,
    const QMarginsF& margins,
    const QColor& pageBackground,
    const QVector<PageSection>* sections)
{
    // Effective sections and their master-page/layout names.
    QVector<PageSection> effSections;
    if (sections && !sections->isEmpty())
        effSections = *sections;
    else
    {
        PageSection single;
        single.pageSize = doc->pageSize();
        single.margins = margins;
        effSections.append(single);
    }
    QStringList masterNames;
    QMap<int, QString> masterByStartBlock;
    QMap<int, QString> bgImageBySection;
    QMap<QString, QByteArray> bgImages; // zip path -> bytes
    {
        QSet<QString> used;
        for (int i = 0; i < effSections.size(); ++i)
        {
            QString name = effSections.at(i).masterName;
            name.remove(QLatin1Char(' '));
            if (name.isEmpty() || used.contains(name))
                name = QStringLiteral("Master%1").arg(i + 1);
            used.insert(name);
            masterNames.append(name);
            if (i > 0)
                masterByStartBlock.insert(effSections.at(i).startBlock, name);
            if (!effSections.at(i).backgroundImage.isEmpty())
            {
                const QString bgName = QStringLiteral("Pictures/pagebg%1.png")
                                           .arg(bgImages.size() + 1, 4, 10, QLatin1Char('0'));
                bgImageBySection.insert(i, bgName);
                bgImages.insert(bgName, effSections.at(i).backgroundImage);
            }
        }
    }
    // Seekable heap writer: local headers carry real sizes/CRC (no data
    // descriptors). LibreOffice's ODF type detection rejects a mimetype
    // entry written with a data descriptor by the streaming writer.
    mz_zip_archive zip;
    mz_zip_zero_struct(&zip);
    if (!mz_zip_writer_init_heap(&zip, 0, 1 << 20))
        return {};

    // 1. mimetype MUST be the first entry and MUST be stored uncompressed.
    const QByteArray mimeValue = MIMETYPE_VALUE.toUtf8();
    if (!addZipEntry(&zip, MIMETYPE, mimeValue, 0))
    {
        mz_zip_writer_end(&zip);
        return {};
    }

    // Pre-scan: register every distinct char/block/list/cell format so the
    // automatic styles can be emitted before the body.
    OdtStyleRegistry reg;
    {
        QTextBlock block = doc->begin();
        while (block.isValid())
        {
            reg.paraStyleName(block.blockFormat());
            {
                const QString mn = masterByStartBlock.value(block.blockNumber());
                if (!mn.isEmpty())
                    reg.paraStyleName(block.blockFormat(), mn);
            }
            if (QTextList* list = block.textList())
                reg.listStyleName(list);
            for (QTextBlock::iterator it = block.begin(); !it.atEnd(); ++it)
            {
                const QTextCharFormat cf = it.fragment().charFormat();
                if (!cf.isImageFormat())
                    reg.textStyleName(cf);
            }
            // Frame walk for tables (cell backgrounds + column count).
            QTextFrame* frame = doc->frameAt(block.position());
            while (frame)
            {
                if (auto* table = qobject_cast<QTextTable*>(frame))
                {
                    const quintptr tp = reinterpret_cast<quintptr>(table);
                    if (!reg.seenTables.contains(tp))
                    {
                        reg.seenTables.insert(tp);
                        reg.maxTableCols = qMax(reg.maxTableCols, table->columns());
                        for (int r = 0; r < table->rows(); ++r)
                            for (int c = 0; c < table->columns(); ++c)
                            {
                                const QColor bg = table->cellAt(r, c)
                                                      .format()
                                                      .toTableCellFormat()
                                                      .background()
                                                      .color();
                                if (bg.isValid())
                                    reg.cellStyleName(bg);
                            }
                    }
                    break;
                }
                frame = frame->parentFrame();
            }
            block = block.next();
        }
    }

    // Register header/footer styles upfront (they are emitted into
    // styles.xml, but their P/T styles live in content.xml automatic styles).
    for (const PageSection& sec : effSections)
    {
        const std::shared_ptr<QTextDocument> hfs[] = {sec.header,
            sec.footer,
            sec.firstHeader,
            sec.firstFooter,
            sec.evenHeader,
            sec.evenFooter};
        for (const auto& hf : hfs)
        {
            if (!hf)
                continue;
            for (QTextBlock b = hf->begin(); b.isValid(); b = b.next())
            {
                reg.paraStyleName(b.blockFormat());
                for (QTextBlock::iterator it = b.begin(); !it.atEnd(); ++it)
                {
                    const QTextCharFormat cf = it.fragment().charFormat();
                    if (!cf.isImageFormat())
                        reg.textStyleName(cf);
                }
            }
        }
    }

    OdtWriteCtx ctx;
    ctx.masterByStartBlock = masterByStartBlock;
    ctx.doc = doc;
    ctx.reg = &reg;

    // 2. content.xml
    {
        QString xml;
        QXmlStreamWriter w(&xml);
        w.setAutoFormatting(false);
        w.writeStartDocument();
        // No office:version here: LibreOffice >= 26 rejects files declaring
        // 1.2/1.3 in its type detection (absent is accepted, as LO itself
        // omits it in content.xml).
        w.writeStartElement(NS_OFFICE, QLatin1String("document-content"));
        w.writeNamespace(NS_TEXT, QLatin1String("text"));
        w.writeNamespace(NS_TABLE, QLatin1String("table"));
        w.writeNamespace(NS_DRAW, QLatin1String("draw"));
        w.writeNamespace(NS_STYLE, QLatin1String("style"));
        w.writeNamespace(NS_FO, QLatin1String("fo"));
        w.writeNamespace(NS_SVG, QLatin1String("svg"));
        w.writeNamespace(NS_XLINK, QLatin1String("xlink"));

        writeAutomaticStyles(w, reg, margins, doc->pageSize());

        w.writeStartElement(NS_OFFICE, QLatin1String("body"));
        w.writeStartElement(NS_OFFICE, QLatin1String("text"));

        const qreal usableCm = qMax<qreal>(
            1.0, (doc->pageSize().width() - margins.left() - margins.right()) / PX_PER_CM);
        QSet<quintptr> writtenTables;
        QTextBlock block = doc->begin();
        while (block.isValid())
        {
            // Table? Walk frames like the DOCX writer.
            QTextFrame* frame = doc->frameAt(block.position());
            QTextTable* table = nullptr;
            while (frame)
            {
                table = qobject_cast<QTextTable*>(frame);
                if (table)
                    break;
                frame = frame->parentFrame();
            }
            if (table)
            {
                const quintptr tp = reinterpret_cast<quintptr>(table);
                if (!writtenTables.contains(tp))
                {
                    writeTable(w, table, ctx, usableCm);
                    writtenTables.insert(tp);
                }
                const int tableEnd = table->lastPosition();
                while (block.isValid() && block.position() <= tableEnd)
                    block = block.next();
                if (!block.isValid())
                {
                    // ODF requires a paragraph after a trailing table.
                    w.writeStartElement(NS_TEXT, QLatin1String("p"));
                    w.writeEndElement();
                }
                continue;
            }

            // List? Group consecutive blocks of the same list.
            if (QTextList* list = block.textList())
            {
                w.writeStartElement(NS_TEXT, QLatin1String("list"));
                w.writeAttribute(NS_TEXT, QLatin1String("style-name"), reg.listStyleName(list));
                while (block.isValid() && block.textList() == list)
                {
                    w.writeStartElement(NS_TEXT, QLatin1String("list-item"));
                    writeParagraph(w, block, ctx);
                    w.writeEndElement(); // list-item
                    block = block.next();
                }
                w.writeEndElement(); // list
                continue;
            }

            writeParagraph(w, block, ctx);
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

    // 3. styles.xml (page geometry + master page referencing the layout).
    {
        QString xml;
        QXmlStreamWriter w(&xml);
        w.setAutoFormatting(false);
        w.writeStartDocument();
        w.writeStartElement(NS_OFFICE, QLatin1String("document-styles"));
        w.writeNamespace(NS_STYLE, QLatin1String("style"));
        w.writeNamespace(NS_FO, QLatin1String("fo"));
        w.writeNamespace(NS_TEXT, QLatin1String("text"));
        w.writeNamespace(NS_DRAW, QLatin1String("draw"));
        w.writeNamespace(NS_XLINK, QLatin1String("xlink"));

        w.writeStartElement(NS_OFFICE, QLatin1String("styles"));
        w.writeStartElement(NS_STYLE, QLatin1String("default-style"));
        w.writeStartElement(NS_STYLE, QLatin1String("text-properties"));
        w.writeAttribute(NS_FO, QLatin1String("font-family"), QLatin1String("Liberation Serif"));
        w.writeAttribute(NS_FO, QLatin1String("font-size"), QLatin1String("12pt"));
        w.writeEndElement();
        w.writeEndElement();
        w.writeEndElement(); // office:styles

        w.writeStartElement(NS_OFFICE, QLatin1String("automatic-styles"));
        for (int i = 0; i < effSections.size(); ++i)
        {
            const PageSection& sec = effSections.at(i);
            w.writeStartElement(NS_STYLE, QLatin1String("page-layout"));
            w.writeAttribute(
                NS_STYLE, QLatin1String("name"), QStringLiteral("Layout%1").arg(i + 1));
            w.writeStartElement(NS_STYLE, QLatin1String("page-layout-properties"));
            w.writeAttribute(NS_FO, QLatin1String("page-width"), pxToCm(sec.pageSize.width()));
            w.writeAttribute(NS_FO, QLatin1String("page-height"), pxToCm(sec.pageSize.height()));
            w.writeAttribute(NS_FO, QLatin1String("margin-top"), pxToCm(sec.margins.top()));
            w.writeAttribute(NS_FO, QLatin1String("margin-bottom"), pxToCm(sec.margins.bottom()));
            w.writeAttribute(NS_FO, QLatin1String("margin-left"), pxToCm(sec.margins.left()));
            w.writeAttribute(NS_FO, QLatin1String("margin-right"), pxToCm(sec.margins.right()));
            const QColor secBg = sec.background.isValid()
                ? sec.background
                : ((pageBackground.isValid() && i == effSections.size() - 1) ? pageBackground
                                                                             : QColor());
            if (secBg.isValid() && secBg != QColor(Qt::white))
                w.writeAttribute(NS_FO, QLatin1String("background-color"), secBg.name());
            if (bgImageBySection.contains(i))
            {
                w.writeAttribute(NS_DRAW, QLatin1String("fill"), QLatin1String("bitmap"));
                if (secBg.isValid())
                    w.writeAttribute(NS_DRAW, QLatin1String("fill-color"), secBg.name());
            }
            w.writeEndElement();
            if (bgImageBySection.contains(i))
            {
                w.writeStartElement(NS_STYLE, QLatin1String("background-image"));
                w.writeAttribute(NS_XLINK, QLatin1String("href"), bgImageBySection.value(i));
                w.writeAttribute(NS_XLINK, QLatin1String("type"), QLatin1String("simple"));
                w.writeAttribute(NS_STYLE, QLatin1String("repeat"), QLatin1String("stretch"));
                w.writeEndElement();
            }
            w.writeEndElement();
        }
        w.writeEndElement(); // automatic-styles

        w.writeStartElement(NS_OFFICE, QLatin1String("master-styles"));
        for (int i = 0; i < effSections.size(); ++i)
        {
            const PageSection& sec = effSections.at(i);
            w.writeStartElement(NS_STYLE, QLatin1String("master-page"));
            w.writeAttribute(NS_STYLE, QLatin1String("name"), masterNames.at(i));
            w.writeAttribute(
                NS_STYLE, QLatin1String("page-layout-name"), QStringLiteral("Layout%1").arg(i + 1));
            auto writeHf = [&](const std::shared_ptr<QTextDocument>& hfDoc, const char* elem) {
                if (!hfDoc)
                    return;
                w.writeStartElement(NS_STYLE, QLatin1String(elem));
                if (hfDoc->blockCount() == 0)
                {
                    w.writeStartElement(NS_TEXT, QLatin1String("p"));
                    w.writeEndElement();
                }
                for (QTextBlock b = hfDoc->begin(); b.isValid(); b = b.next())
                    writeParagraph(w, b, ctx);
                w.writeEndElement();
            };
            writeHf(sec.header, "header");
            writeHf(sec.footer, "footer");
            writeHf(sec.evenHeader, "header-left");
            writeHf(sec.evenFooter, "footer-left");
            w.writeEndElement(); // master-page
        }
        w.writeEndElement(); // master-styles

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
        w.writeEndElement();
        w.writeEndElement();
        w.writeEndElement();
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
        w.writeEndElement();
        w.writeEndElement();
        w.writeEndDocument();
        if (!addZipFile(&zip, SETTINGS_XML, xml.toUtf8()))
        {
            mz_zip_writer_end(&zip);
            return {};
        }
    }

    // 6. META-INF/manifest.xml (including the root "/" entry ODF requires).
    {
        QString xml;
        QXmlStreamWriter w(&xml);
        w.setAutoFormatting(false);
        w.writeStartDocument();
        // No manifest:version either: LO >= 26's type detection rejects
        // 1.2 there (absent is accepted).
        w.writeStartElement(NS_MANIFEST, QLatin1String("manifest"));
        auto entry = [&](const QString& path, const QString& mediaType) {
            w.writeStartElement(NS_MANIFEST, QLatin1String("file-entry"));
            w.writeAttribute(NS_MANIFEST, QLatin1String("full-path"), path);
            w.writeAttribute(NS_MANIFEST, QLatin1String("media-type"), mediaType);
            w.writeEndElement();
        };
        // The "/" entry carries the document mime type; the mimetype
        // file itself is not listed (matching LibreOffice output).
        entry(QStringLiteral("/"), MIMETYPE_VALUE);
        entry(QStringLiteral("/") + CONTENT_XML, QLatin1String("text/xml"));
        entry(QStringLiteral("/") + STYLES_XML, QLatin1String("text/xml"));
        entry(QStringLiteral("/") + META_XML, QLatin1String("text/xml"));
        entry(QStringLiteral("/") + SETTINGS_XML, QLatin1String("text/xml"));
        for (auto it = ctx.embeddedImages.constBegin(); it != ctx.embeddedImages.constEnd(); ++it)
            entry(QStringLiteral("/") + it.key(), QLatin1String("image/png"));
        for (auto it = bgImages.constBegin(); it != bgImages.constEnd(); ++it)
            entry(QStringLiteral("/") + it.key(), QLatin1String("image/png"));
        w.writeEndElement();
        w.writeEndDocument();
        if (!addZipFile(&zip, MANIFEST_XML, xml.toUtf8()))
        {
            mz_zip_writer_end(&zip);
            return {};
        }
    }

    for (auto it = ctx.embeddedImages.constBegin(); it != ctx.embeddedImages.constEnd(); ++it)
    {
        if (!addZipFile(&zip, it.key(), it.value()))
        {
            mz_zip_writer_end(&zip);
            return {};
        }
    }
    for (auto it = bgImages.constBegin(); it != bgImages.constEnd(); ++it)
    {
        if (!addZipFile(&zip, it.key(), it.value()))
        {
            mz_zip_writer_end(&zip);
            return {};
        }
    }

    void* heapBuf = nullptr;
    size_t heapSize = 0;
    if (!mz_zip_writer_finalize_heap_archive(&zip, &heapBuf, &heapSize))
    {
        mz_zip_writer_end(&zip);
        return {};
    }
    QByteArray result(static_cast<const char*>(heapBuf), static_cast<qsizetype>(heapSize));
    free(heapBuf);
    mz_zip_writer_end(&zip);
    return result;
}
