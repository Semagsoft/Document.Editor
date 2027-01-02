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
#include "DocxParagraphParser.h"

#include "DocxXmlUtils.h"

#include <QBuffer>
#include <QCryptographicHash>
#include <QFileInfo>
#include <QFont>
#include <QImage>
#include <QImageReader>
#include <QSet>
#include <QTextFormat>
#include <QTextImageFormat>
#include <QUrl>
#include <QXmlStreamReader>

#include <QtGlobal>

// collectTextboxParagraphs is forward-declared here because collectRuns() calls it
// for <w:txbxContent>, and collectTextboxParagraphs() calls parseParagraph() (below).
static QVector<RunFragment> collectTextboxParagraphs(QXmlStreamReader& r,
    const QMap<QString, ImageRel>& imagesByRelId,
    const QMap<QString, QString>& hyperlinkTargets,
    const DocxStyles& styles);

static QColor parseColor(const QString& val, const QColor& fallback = QColor())
{
    if (val.isEmpty() || val == QLatin1String("auto"))
        return fallback;
    if (val.size() == 6)
    {
        bool ok;
        int rgb = val.toInt(&ok, 16);
        if (ok)
            return QColor((rgb >> 16) & 0xFF, (rgb >> 8) & 0xFF, rgb & 0xFF);
    }
    return fallback;
}

// Reads the current element's w:val attribute; falls back to its text content
// for OOXML written without it (older versions of this app emitted
// e.g. <w:sz>24</w:sz> / <w:jc>center</w:jc>). For an empty element (<w:b/>)
// readElementText() yields an empty string, which callers treat as "absent".
static QString readValAttrOrText(QXmlStreamReader& r)
{
    QString v = r.attributes().value(QLatin1String("w:val")).toString();
    if (v.isEmpty() && r.tokenType() == QXmlStreamReader::StartElement)
        v = r.readElementText();
    return v;
}

static void readRPr(QXmlStreamReader& r, QTextCharFormat& fmt, QString* rStyleOut = nullptr)
{
    while (r.readNext() != QXmlStreamReader::Invalid)
    {
        if (r.isEndElement() && r.namespaceUri() == NS_W &&
            r.name().toString() == QLatin1String("rPr"))
            return;
        if (!r.isStartElement() || r.namespaceUri() != NS_W)
            continue;
        QString n = r.name().toString();

        if (n == QLatin1String("rStyle"))
        {
            if (rStyleOut)
                *rStyleOut = readValAttrOrText(r);
            else
                r.readElementText();
        }
        else if (n == QLatin1String("b") || n == QLatin1String("bCs"))
        {
            QString v = readValAttrOrText(r);
            if (v.isEmpty() || v == QLatin1String("true") || v == QLatin1String("1"))
                fmt.setFontWeight(QFont::Bold);
            else if (n == QLatin1String("b"))
                fmt.setFontWeight(QFont::Normal);
        }
        else if (n == QLatin1String("i") || n == QLatin1String("iCs"))
        {
            QString v = readValAttrOrText(r);
            if (v.isEmpty() || v == QLatin1String("true") || v == QLatin1String("1"))
                fmt.setFontItalic(true);
            else if (n == QLatin1String("i"))
                fmt.setFontItalic(false);
        }
        else if (n == QLatin1String("u"))
        {
            QString v = readValAttrOrText(r);
            fmt.setFontUnderline(v != QLatin1String("none"));
        }
        else if (n == QLatin1String("caps"))
        {
            QString v = readValAttrOrText(r);
            fmt.setFontCapitalization(
                (v.isEmpty() || v == QLatin1String("true") || v == QLatin1String("1"))
                    ? QFont::AllUppercase
                    : QFont::MixedCase);
        }
        else if (n == QLatin1String("highlight"))
        {
            QString v = readValAttrOrText(r).toLower();
            static const QMap<QString, QColor> kHighlights = {
                {QStringLiteral("yellow"), QColor(Qt::yellow)},
                {QStringLiteral("green"), QColor(Qt::green)},
                {QStringLiteral("cyan"), QColor(Qt::cyan)},
                {QStringLiteral("magenta"), QColor(Qt::magenta)},
                {QStringLiteral("blue"), QColor(Qt::blue)},
                {QStringLiteral("red"), QColor(Qt::red)},
                {QStringLiteral("darkblue"), QColor(Qt::darkBlue)},
                {QStringLiteral("darkcyan"), QColor(Qt::darkCyan)},
                {QStringLiteral("darkgray"), QColor(Qt::darkGray)},
                {QStringLiteral("darkgreen"), QColor(Qt::darkGreen)},
                {QStringLiteral("darkmagenta"), QColor(Qt::darkMagenta)},
                {QStringLiteral("darkred"), QColor(Qt::darkRed)},
                {QStringLiteral("darkyellow"), QColor(Qt::darkYellow)},
                {QStringLiteral("lightgray"), QColor(Qt::lightGray)},
                {QStringLiteral("black"), QColor(Qt::black)},
                {QStringLiteral("white"), QColor(Qt::white)},
            };
            if (kHighlights.contains(v))
                fmt.setBackground(kHighlights.value(v));
        }
        else if (n == QLatin1String("strike"))
        {
            QString v = readValAttrOrText(r);
            if (v.isEmpty() || v == QLatin1String("true") || v == QLatin1String("1"))
                fmt.setFontStrikeOut(true);
            else
                fmt.setFontStrikeOut(false);
        }
        else if (n == QLatin1String("vertAlign"))
        {
            QString v = readValAttrOrText(r);
            if (v == QLatin1String("subscript"))
                fmt.setVerticalAlignment(QTextCharFormat::AlignSubScript);
            else if (v == QLatin1String("superscript"))
                fmt.setVerticalAlignment(QTextCharFormat::AlignSuperScript);
        }
        else if (n == QLatin1String("sz") || n == QLatin1String("szCs"))
        {
            QString v = readValAttrOrText(r);
            int half = v.toInt();
            if (half > 0 && (fmt.fontPointSize() <= 0 || n == QLatin1String("sz")))
                fmt.setFontPointSize(halfPtToPt(half));
        }
        else if (n == QLatin1String("rFonts"))
        {
            QStringList families;
            QString ascii = r.attributes().value(QLatin1String("w:ascii")).toString();
            QString hAnsi = r.attributes().value(QLatin1String("w:hAnsi")).toString();
            QString eastAsia = r.attributes().value(QLatin1String("w:eastAsia")).toString();
            QString cs = r.attributes().value(QLatin1String("w:cs")).toString();
            if (!ascii.isEmpty())
                families.append(ascii);
            if (!hAnsi.isEmpty() && hAnsi != ascii)
                families.append(hAnsi);
            if (!eastAsia.isEmpty())
                families.append(eastAsia);
            if (!cs.isEmpty() && cs != ascii && cs != hAnsi)
                families.append(cs);
            if (!families.isEmpty())
                fmt.setFontFamilies(families);
        }
        else if (n == QLatin1String("color"))
        {
            QColor c = parseColor(r.attributes().value(QLatin1String("w:val")).toString());
            if (c.isValid())
                fmt.setForeground(c);
        }
        else if (n == QLatin1String("shd"))
        {
            QColor c = parseColor(r.attributes().value(QLatin1String("w:fill")).toString());
            if (c.isValid())
                fmt.setBackground(c);
        }
        else
        {
            skipElement(r);
        }
    }
}

static PPrResult readPPr(QXmlStreamReader& r)
{
    PPrResult res;
    while (r.readNext() != QXmlStreamReader::Invalid)
    {
        if (r.isEndElement() && r.namespaceUri() == NS_W &&
            r.name().toString() == QLatin1String("pPr"))
            return res;
        if (!r.isStartElement() || r.namespaceUri() != NS_W)
            continue;
        QString n = r.name().toString();

        if (n == QLatin1String("pStyle"))
        {
            res.pStyle = r.attributes().value(QLatin1String("w:val")).toString();
        }
        else if (n == QLatin1String("pageBreakBefore"))
        {
            QString v = r.attributes().value(QLatin1String("w:val")).toString();
            if (v != QLatin1String("false") && v != QLatin1String("0"))
                res.blockFmt.setPageBreakPolicy(QTextFormat::PageBreak_AlwaysBefore);
        }
        else if (n == QLatin1String("jc"))
        {
            QString v = readValAttrOrText(r);
            if (v == QLatin1String("center"))
                res.align = Qt::AlignCenter;
            else if (v == QLatin1String("right"))
                res.align = Qt::AlignRight;
            else if (v == QLatin1String("both"))
                res.align = Qt::AlignJustify;
            else
                res.align = Qt::AlignLeft;
            res.hasAlign = true;
        }
        else if (n == QLatin1String("spacing"))
        {
            auto sa = r.attributes();
            QString line = sa.value(QLatin1String("w:line")).toString();
            if (!line.isEmpty())
            {
                const QString rule = sa.value(QLatin1String("w:lineRule")).toString();
                if (rule == QLatin1String("exact") || rule == QLatin1String("atLeast"))
                    res.blockFmt.setLineHeight(
                        twipToPx(line.toInt()), QTextBlockFormat::FixedHeight);
                else
                    res.blockFmt.setLineHeight(
                        docxLineToProportional(line.toInt()), QTextBlockFormat::ProportionalHeight);
            }
            if (auto before = sa.value(QLatin1String("w:before")); !before.isEmpty())
                res.blockFmt.setTopMargin(twipToPx(before.toInt()));
            if (auto after = sa.value(QLatin1String("w:after")); !after.isEmpty())
                res.blockFmt.setBottomMargin(twipToPx(after.toInt()));
        }
        else if (n == QLatin1String("ind"))
        {
            auto a = r.attributes();
            QString left = a.value(QLatin1String("w:left")).toString();
            QString firstLine = a.value(QLatin1String("w:firstLine")).toString();
            QString hanging = a.value(QLatin1String("w:hanging")).toString();
            if (!left.isEmpty())
                res.blockFmt.setLeftMargin(twipToPx(left.toInt()));
            if (!firstLine.isEmpty())
                res.blockFmt.setTextIndent(twipToPx(firstLine.toInt()));
            else if (!hanging.isEmpty())
                res.blockFmt.setTextIndent(-twipToPx(hanging.toInt()));
        }
        else if (n == QLatin1String("sectPr"))
        {
            res.sectionPrXml = serializeElementXml(r);
        }
        else if (n == QLatin1String("numPr"))
        {
            while (r.readNext() != QXmlStreamReader::Invalid)
            {
                if (r.isEndElement() && r.namespaceUri() == NS_W &&
                    r.name().toString() == QLatin1String("numPr"))
                    break;
                if (!r.isStartElement())
                    continue;
                QString sn = r.name().toString();
                // Standard OOXML writes empty elements with w:val
                // (<w:numId w:val="1"/>); our writer historically wrote
                // text content. Accept both.
                auto numVal = [&]() {
                    QString v = r.attributes().value(QLatin1String("w:val")).toString();
                    return v.isEmpty() ? r.readElementText() : v;
                };
                if (sn == QLatin1String("numId"))
                {
                    res.numId = numVal().toInt();
                    res.hasNumPr = true;
                }
                else if (sn == QLatin1String("ilvl"))
                    res.ilvl = numVal().toInt();
            }
        }
        else
        {
            skipElement(r);
        }
    }
    return res;
}

// ---- styles.xml resolution helpers -------------------------------------

static void overlayCharFormat(QTextCharFormat& target, const QTextCharFormat& over)
{
    const QMap<int, QVariant> props = over.properties();
    for (auto it = props.constBegin(); it != props.constEnd(); ++it)
        target.setProperty(it.key(), it.value());
}

static void overlayPPr(PPrResult& target, const PPrResult& over)
{
    const QMap<int, QVariant> props = over.blockFmt.properties();
    for (auto it = props.constBegin(); it != props.constEnd(); ++it)
        target.blockFmt.setProperty(it.key(), it.value());
    if (over.hasAlign)
    {
        target.align = over.align;
        target.hasAlign = true;
    }
    if (over.hasNumPr)
    {
        target.numId = over.numId;
        target.ilvl = over.ilvl;
        target.hasNumPr = true;
    }
    if (!over.pStyle.isEmpty())
        target.pStyle = over.pStyle;
}

static void applyRPrXml(QTextCharFormat& fmt, const QString& xml)
{
    if (xml.isEmpty())
        return;
    QXmlStreamReader r(xml);
    while (!r.atEnd())
    {
        r.readNext();
        if (r.isStartElement() && r.name().toString() == QLatin1String("rPr"))
        {
            readRPr(r, fmt);
            return;
        }
    }
}

static void applyPPrXml(PPrResult& target, const QString& xml)
{
    if (xml.isEmpty())
        return;
    QXmlStreamReader r(xml);
    while (!r.atEnd())
    {
        r.readNext();
        if (r.isStartElement() && r.name().toString() == QLatin1String("pPr"))
        {
            overlayPPr(target, readPPr(r));
            return;
        }
    }
}

// Style chain root->leaf for styleId, following w:basedOn (cycle-guarded).
static QList<DocxStyle> styleChain(const DocxStyles& styles, const QString& styleId)
{
    QList<DocxStyle> chain;
    QSet<QString> seen;
    QString cur = styleId;
    while (!cur.isEmpty() && !seen.contains(cur) && styles.byId.contains(cur) && chain.size() < 20)
    {
        seen.insert(cur);
        const DocxStyle& s = styles.byId.value(cur);
        chain.prepend(s);
        cur = s.basedOn;
    }
    return chain;
}

static QTextCharFormat baseCharFormatForStyle(const DocxStyles& styles, const QString& styleId)
{
    QTextCharFormat fmt;
    applyRPrXml(fmt, styles.defaultRPrXml);
    for (const DocxStyle& s : styleChain(styles, styleId))
        applyRPrXml(fmt, s.rPrXml);
    return fmt;
}

DocxStyles parseDocxStyles(const QByteArray& xml)
{
    DocxStyles out;
    if (xml.isEmpty())
        return out;
    QXmlStreamReader r(xml);
    while (!r.atEnd())
    {
        r.readNext();
        if (!r.isStartElement() || r.namespaceUri() != NS_W)
            continue;
        const QString n = r.name().toString();
        if (n == QLatin1String("rPrDefault") || n == QLatin1String("pPrDefault"))
        {
            const bool isR = (n == QLatin1String("rPrDefault"));
            while (!r.atEnd())
            {
                r.readNext();
                if (r.isEndElement() && r.name().toString() == n)
                    break;
                if (r.isStartElement() && r.namespaceUri() == NS_W &&
                    ((isR && r.name().toString() == QLatin1String("rPr")) ||
                        (!isR && r.name().toString() == QLatin1String("pPr"))))
                {
                    QString frag = serializeElementXml(r);
                    if (isR)
                        out.defaultRPrXml = frag;
                    else
                        out.defaultPPrXml = frag;
                }
            }
        }
        else if (n == QLatin1String("style"))
        {
            auto a = r.attributes();
            DocxStyle s;
            s.styleId = a.value(QLatin1String("w:styleId")).toString();
            s.type = a.value(QLatin1String("w:type")).toString();
            while (!r.atEnd())
            {
                r.readNext();
                if (r.isEndElement() && r.name().toString() == QLatin1String("style"))
                    break;
                if (!r.isStartElement() || r.namespaceUri() != NS_W)
                    continue;
                const QString cn = r.name().toString();
                if (cn == QLatin1String("name"))
                    s.name = r.attributes().value(QLatin1String("w:val")).toString();
                else if (cn == QLatin1String("basedOn"))
                    s.basedOn = r.attributes().value(QLatin1String("w:val")).toString();
                else if (cn == QLatin1String("rPr"))
                    s.rPrXml = serializeElementXml(r);
                else if (cn == QLatin1String("pPr"))
                    s.pPrXml = serializeElementXml(r);
                else
                    skipElement(r);
            }
            if (!s.styleId.isEmpty())
                out.byId.insert(s.styleId, s);
        }
    }
    return out;
}

QVector<RunFragment> collectRuns(QXmlStreamReader& r,
    const QMap<QString, ImageRel>& imagesByRelId,
    const QMap<QString, QString>& hyperlinkTargets,
    const QString& initialHref,
    const DocxStyles& styles,
    const QTextCharFormat& baseCharFmt)
{
    QVector<RunFragment> fragments;
    QTextCharFormat currentFmt = baseCharFmt;
    QString currentHref = initialHref;
    // Field state: between fldChar begin/separate the instruction is
    // captured; result runs until fldChar end are tagged as PAGE/NUMPAGES.
    QString fieldKind; // "PAGE", "NUMPAGES", or empty
    bool inFieldResult = false;
    auto fieldKindForInstr = [](const QString& instr) {
        const QString up = instr.toUpper();
        if (up.contains(QStringLiteral("NUMPAGES")))
            return QStringLiteral("NUMPAGES");
        if (up.contains(QStringLiteral("PAGE")))
            return QStringLiteral("PAGE");
        return QString {};
    };

    while (r.readNext() != QXmlStreamReader::Invalid)
    {
        if (r.isEndElement() && r.namespaceUri() == NS_W &&
            r.name().toString() == QLatin1String("r"))
        {
            currentFmt = baseCharFmt;
            continue;
        }
        if (r.isEndElement() && r.namespaceUri() == NS_W &&
            r.name().toString() == QLatin1String("p"))
            break;
        if (r.isEndElement() && r.namespaceUri() == NS_W &&
            r.name().toString() == QLatin1String("hyperlink"))
        {
            currentHref.clear();
            continue;
        }
        if (r.isEndElement() && r.namespaceUri() == NS_W &&
            r.name().toString() == QLatin1String("fldSimple"))
        {
            fieldKind.clear();
            inFieldResult = false;
            continue;
        }
        if (!r.isStartElement())
            continue;
        QString ns = r.namespaceUri().toString();
        QString n = r.name().toString();

        if (ns == NS_W && n == QLatin1String("fldChar"))
        {
            const QString ft = r.attributes().value(QLatin1String("w:fldCharType")).toString();
            if (ft == QLatin1String("begin"))
            {
                fieldKind.clear();
                inFieldResult = false;
            }
            else if (ft == QLatin1String("separate"))
            {
                inFieldResult = true;
            }
            else if (ft == QLatin1String("end"))
            {
                fieldKind.clear();
                inFieldResult = false;
            }
        }
        else if (ns == NS_W && n == QLatin1String("instrText"))
        {
            fieldKind = fieldKindForInstr(r.readElementText());
        }
        else if (ns == NS_W && n == QLatin1String("fldSimple"))
        {
            fieldKind =
                fieldKindForInstr(r.attributes().value(QLatin1String("w:instr")).toString());
            inFieldResult = true;
        }
        else if (ns == NS_W && n == QLatin1String("hyperlink"))
        {
            QString relId = r.attributes().value(QLatin1String("r:id")).toString();
            currentHref = hyperlinkTargets.value(relId);
            if (currentHref.isEmpty())
            {
                const QString anchor = r.attributes().value(QLatin1String("w:anchor")).toString();
                if (!anchor.isEmpty())
                    currentHref = QLatin1Char('#') + anchor;
            }
        }
        else if (ns == NS_W && n == QLatin1String("rPr"))
        {
            // Layering: paragraph base -> character style chain -> direct rPr.
            QTextCharFormat direct;
            QString rStyle;
            readRPr(r, direct, &rStyle);
            // baseCharFmt already holds docDefaults + paragraph style chain;
            // layer the character-style chain (without re-applying defaults)
            // above it, then the direct rPr properties on top.
            currentFmt = baseCharFmt;
            for (const DocxStyle& s : styleChain(styles, rStyle))
                applyRPrXml(currentFmt, s.rPrXml);
            overlayCharFormat(currentFmt, direct);
        }
        else if (ns == NS_W && n == QLatin1String("t"))
        {
            RunFragment f;
            f.text = r.readElementText();
            f.charFmt = currentFmt;
            if (inFieldResult && !fieldKind.isEmpty())
                f.charFmt.setProperty(kPageFieldProperty, fieldKind);
            if (!currentHref.isEmpty())
            {
                f.charFmt.setAnchor(true);
                f.charFmt.setAnchorHref(currentHref);
            }
            fragments.append(f);
        }
        else if (ns == NS_W && n == QLatin1String("r"))
        {
            currentFmt = baseCharFmt;
        }
        else if (ns == NS_W &&
            (n == QLatin1String("sdt") || n == QLatin1String("sdtContent") ||
                n == QLatin1String("smartTag") || n == QLatin1String("ins") ||
                n == QLatin1String("fldSimple") || n == QLatin1String("customXml") ||
                n == QLatin1String("customXmlInsRangeStart") ||
                n == QLatin1String("customXmlInsRangeEnd")))
        {
            // Transparent wrappers: contained runs are processed normally by
            // continuing the token loop instead of skipping the subtree.
        }
        else if (ns == NS_W &&
            (n == QLatin1String("sdtPr") || n == QLatin1String("instrText") ||
                n == QLatin1String("del") || n == QLatin1String("moveFrom")))
        {
            skipElement(r);
        }
        else if (ns == NS_W && n == QLatin1String("br"))
        {
            RunFragment f;
            if (r.attributes().value(QLatin1String("w:type")).toString() == QLatin1String("page"))
                f.isPageBreak = true;
            else
                f.isLineBreak = true;
            fragments.append(f);
        }
        else if (ns == NS_W && n == QLatin1String("lastRenderedPageBreak"))
        {
            // Cached layout hint from Word, not content: skip it.
        }
        else if (ns == NS_W && n == QLatin1String("tab"))
        {
            RunFragment f;
            f.isTab = true;
            fragments.append(f);
        }
        else if (ns == NS_W && n == QLatin1String("drawing"))
        {
            RunFragment f;
            f.isImage = true;
            bool done = false;
            while (!done && r.readNext() != QXmlStreamReader::Invalid)
            {
                if (r.isEndElement() && r.namespaceUri().toString() == NS_W &&
                    r.name().toString() == QLatin1String("drawing"))
                    done = true;
                if (!r.isStartElement())
                    continue;
                QString rns = r.namespaceUri().toString();
                QString rn = r.name().toString();
                if (rns == NS_WP && rn == QLatin1String("extent"))
                {
                    QString cx = r.attributes().value(QLatin1String("cx")).toString();
                    QString cy = r.attributes().value(QLatin1String("cy")).toString();
                    if (!cx.isEmpty())
                        f.imageWidth = emuToPx(cx.toLongLong());
                    if (!cy.isEmpty())
                        f.imageHeight = emuToPx(cy.toLongLong());
                }
                if (rns == NS_A && rn == QLatin1String("blip"))
                {
                    QString embed = r.attributes().value(QLatin1String("r:embed")).toString();
                    if (!embed.isEmpty() && imagesByRelId.contains(embed))
                    {
                        f.imageData = imagesByRelId[embed].data;
                        f.imageFileName = imagesByRelId[embed].target;
                    }
                }
                if (rns == NS_W && rn == QLatin1String("txbxContent"))
                {
                    QVector<RunFragment> txbx =
                        collectTextboxParagraphs(r, imagesByRelId, hyperlinkTargets, styles);
                    fragments.append(txbx);
                }
            }
            if (f.imageData.size() >= 4)
            {
                fragments.append(f);
            }
        }
        else
        {
            skipElement(r);
        }
    }
    return fragments;
}

void insertRunsIntoCursor(QTextCursor& cursor, const QVector<RunFragment>& runs, QTextDocument* doc)
{
    for (const RunFragment& rf : runs)
    {
        if (rf.isPageBreak)
        {
            // A page break ends the current paragraph; following runs start
            // a new block flagged to begin on the next page.
            QTextBlockFormat bf = cursor.blockFormat();
            bf.setPageBreakPolicy(QTextFormat::PageBreak_AlwaysBefore);
            cursor.insertBlock(bf);
        }
        else if (rf.isLineBreak)
        {
            // U+2028 is a within-block line separator; "\n" would split the
            // paragraph and corrupt lists.
            cursor.insertText(QString(QChar::LineSeparator), rf.charFmt);
        }
        else if (rf.isTab)
        {
            cursor.insertText(QStringLiteral("\t"), rf.charFmt);
        }
        else if (rf.isImage)
        {
            // Validate cheaply from the header only, register the raw bytes
            // (Qt decodes lazily at paint/layout), and dedup by content hash
            // so repeated references share one resource instead of storing
            // and decoding identical images per occurrence.
            QByteArray probeData = rf.imageData; // COW share, no deep copy
            QBuffer probe(&probeData);
            QImageReader reader(&probe);
            if (probe.open(QIODevice::ReadOnly) && reader.canRead())
            {
                QString ext = QFileInfo(rf.imageFileName).suffix().toLower();
                const QString hash = QString::fromLatin1(
                    QCryptographicHash::hash(rf.imageData, QCryptographicHash::Sha1)
                        .toHex()
                        .left(16));
                QString name = QStringLiteral("docx_embed_%1.%2")
                                   .arg(hash)
                                   .arg(ext.isEmpty() ? QStringLiteral("png") : ext);
                if (!doc->resource(QTextDocument::ImageResource, QUrl(name)).isValid())
                    doc->addResource(QTextDocument::ImageResource, QUrl(name), rf.imageData);
                QTextImageFormat imgFmt;
                imgFmt.setName(name);
                if (rf.imageWidth > 0)
                    imgFmt.setWidth(rf.imageWidth);
                if (rf.imageHeight > 0)
                    imgFmt.setHeight(rf.imageHeight);
                cursor.insertImage(imgFmt);
            }
        }
        else
        {
            cursor.insertText(rf.text, rf.charFmt);
        }
    }
}

ParaBuffer parseParagraph(QXmlStreamReader& r,
    const QMap<QString, ImageRel>& imagesByRelId,
    const QMap<QString, QString>& hyperlinkTargets,
    const DocxStyles& styles)
{
    ParaBuffer pb;
    const QString xml = serializeElementXml(r);

    // Pass 1: direct pPr, then layer style pPr (docDefaults -> basedOn chain)
    // underneath it so style-derived alignment/spacing/numbering apply.
    PPrResult direct;
    bool haveDirect = false;
    {
        QXmlStreamReader px(xml);
        while (!px.atEnd())
        {
            px.readNext();
            if (px.isStartElement() && px.name().toString() == QLatin1String("pPr") &&
                px.namespaceUri().toString() == NS_W)
            {
                direct = readPPr(px);
                haveDirect = true;
                break;
            }
            if (px.isEndElement() && px.name().toString() == QLatin1String("p"))
                break;
        }
    }
    PPrResult merged;
    applyPPrXml(merged, styles.defaultPPrXml);
    for (const DocxStyle& s : styleChain(styles, direct.pStyle))
        applyPPrXml(merged, s.pPrXml);
    if (haveDirect)
        overlayPPr(merged, direct);
    pb.sectionPrXml = direct.sectionPrXml;
    pb.numId = merged.numId;
    pb.ilvl = merged.ilvl;
    pb.blockFmt = merged.blockFmt;
    pb.align = merged.align;
    if (!direct.pStyle.isEmpty())
        pb.blockFmt.setProperty(QTextFormat::UserProperty, direct.pStyle);
    // Alignment lives both in pb.align and in blockFmt (insertion code fixes
    // it up from pb.align); keep blockFmt consistent for table cells.
    pb.blockFmt.setAlignment(merged.align);

    const QTextCharFormat baseFmt = baseCharFormatForStyle(styles, direct.pStyle);

    // Pass 2: collect runs with the resolved base format.
    QXmlStreamReader px(xml);
    while (!px.atEnd())
    {
        px.readNext();
        if (px.isStartElement() && px.namespaceUri().toString() == NS_W &&
            px.name().toString() == QLatin1String("p"))
            break;
    }
    pb.runs = collectRuns(px, imagesByRelId, hyperlinkTargets, {}, styles, baseFmt);
    if (px.hasError())
        qWarning() << "Failed to re-parse paragraph XML:" << px.errorString();
    return pb;
}

static QVector<RunFragment> collectTextboxParagraphs(QXmlStreamReader& r,
    const QMap<QString, ImageRel>& imagesByRelId,
    const QMap<QString, QString>& hyperlinkTargets,
    const DocxStyles& styles)
{
    QVector<RunFragment> fragments;
    while (r.readNext() != QXmlStreamReader::Invalid)
    {
        if (r.isEndElement() && r.namespaceUri().toString() == NS_W &&
            r.name().toString() == QLatin1String("txbxContent"))
            break;
        if (!r.isStartElement())
            continue;
        if (r.namespaceUri().toString() == NS_W && r.name().toString() == QLatin1String("p"))
        {
            RunFragment br;
            br.isLineBreak = true;
            fragments.append(br);
            ParaBuffer pb = parseParagraph(r, imagesByRelId, hyperlinkTargets, styles);
            for (const RunFragment& rf : pb.runs)
                fragments.append(rf);
        }
        else
        {
            skipElement(r);
        }
    }
    return fragments;
}
