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

#include <QFileInfo>
#include <QFont>
#include <QImage>
#include <QTextFormat>
#include <QTextImageFormat>
#include <QUrl>
#include <QXmlStreamReader>

#include <QtGlobal>

// collectTextboxParagraphs is forward-declared here because collectRuns() calls it
// for <w:txbxContent>, and collectTextboxParagraphs() calls parseParagraph() (below).
static QVector<RunFragment> collectTextboxParagraphs(QXmlStreamReader& r,
    const QMap<QString, ImageRel>& imagesByRelId,
    const QMap<QString, QString>& hyperlinkTargets);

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

static void readRPr(QXmlStreamReader& r, QTextCharFormat& fmt)
{
    while (r.readNext() != QXmlStreamReader::Invalid)
    {
        if (r.isEndElement() && r.namespaceUri() == NS_W &&
            r.name().toString() == QLatin1String("rPr"))
            return;
        if (!r.isStartElement() || r.namespaceUri() != NS_W)
            continue;
        QString n = r.name().toString();

        if (n == QLatin1String("b") || n == QLatin1String("bCs"))
        {
            QString v = readValAttrOrText(r);
            if (v.isEmpty() || v == QLatin1String("true") || v == QLatin1String("1"))
                fmt.setFontWeight(QFont::Bold);
        }
        else if (n == QLatin1String("i") || n == QLatin1String("iCs"))
        {
            QString v = readValAttrOrText(r);
            if (v.isEmpty() || v == QLatin1String("true") || v == QLatin1String("1"))
                fmt.setFontItalic(true);
        }
        else if (n == QLatin1String("u"))
        {
            QString v = readValAttrOrText(r);
            if (!v.isEmpty() && v != QLatin1String("none"))
                fmt.setFontUnderline(true);
        }
        else if (n == QLatin1String("strike"))
        {
            QString v = readValAttrOrText(r);
            if (v.isEmpty() || v == QLatin1String("true") || v == QLatin1String("1"))
                fmt.setFontStrikeOut(true);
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
        }
        else if (n == QLatin1String("spacing"))
        {
            QString line = r.attributes().value(QLatin1String("w:line")).toString();
            if (!line.isEmpty())
                res.blockFmt.setLineHeight(
                    docxLineToProportional(line.toInt()), QTextBlockFormat::ProportionalHeight);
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
                if (sn == QLatin1String("numId"))
                    res.numId = r.readElementText().toInt();
                else if (sn == QLatin1String("ilvl"))
                    res.ilvl = r.readElementText().toInt();
            }
        }
        else
        {
            skipElement(r);
        }
    }
    return res;
}

QVector<RunFragment> collectRuns(QXmlStreamReader& r,
    const QMap<QString, ImageRel>& imagesByRelId,
    const QMap<QString, QString>& hyperlinkTargets,
    const QString& initialHref)
{
    QVector<RunFragment> fragments;
    QTextCharFormat currentFmt;
    QString currentHref = initialHref;

    while (r.readNext() != QXmlStreamReader::Invalid)
    {
        if (r.isEndElement() && r.namespaceUri() == NS_W &&
            r.name().toString() == QLatin1String("r"))
        {
            currentFmt = QTextCharFormat();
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
        if (!r.isStartElement())
            continue;
        QString ns = r.namespaceUri().toString();
        QString n = r.name().toString();

        if (ns == NS_W && n == QLatin1String("hyperlink"))
        {
            QString relId = r.attributes().value(QLatin1String("r:id")).toString();
            currentHref = hyperlinkTargets.value(relId);
        }
        else if (ns == NS_W && n == QLatin1String("rPr"))
        {
            readRPr(r, currentFmt);
        }
        else if (ns == NS_W && n == QLatin1String("t"))
        {
            RunFragment f;
            f.text = r.readElementText();
            f.charFmt = currentFmt;
            if (!currentHref.isEmpty())
            {
                f.charFmt.setAnchor(true);
                f.charFmt.setAnchorHref(currentHref);
            }
            fragments.append(f);
        }
        else if (ns == NS_W && n == QLatin1String("r"))
        {
            currentFmt = QTextCharFormat();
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
                        collectTextboxParagraphs(r, imagesByRelId, hyperlinkTargets);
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
    static quint64 s_embeddedImageSeq = 0;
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
            QImage img;
            if (img.loadFromData(rf.imageData))
            {
                QString ext = QFileInfo(rf.imageFileName).suffix().toLower();
                QString name = QStringLiteral("docx_embed_%1.%2")
                                   .arg(++s_embeddedImageSeq)
                                   .arg(ext.isEmpty() ? QStringLiteral("png") : ext);
                doc->addResource(QTextDocument::ImageResource, QUrl(name), img);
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
    const QMap<QString, QString>& hyperlinkTargets)
{
    ParaBuffer pb;
    const QString xml = serializeElementXml(r);

    QXmlStreamReader px(xml);
    while (!px.atEnd())
    {
        px.readNext();
        if (px.isStartElement() && px.name().toString() == QLatin1String("p"))
            break;
    }
    while (!px.atEnd())
    {
        px.readNext();
        if (px.isEndElement() && px.name().toString() == QLatin1String("p"))
            break;
        if (!px.isStartElement() || px.namespaceUri().toString() != NS_W)
            continue;
        QString pn = px.name().toString();
        if (pn == QLatin1String("pPr"))
        {
            PPrResult ppr = readPPr(px);
            pb.numId = ppr.numId;
            pb.ilvl = ppr.ilvl;
            pb.blockFmt = ppr.blockFmt;
            pb.align = ppr.align;
            if (!ppr.pStyle.isEmpty())
                pb.blockFmt.setProperty(QTextFormat::UserProperty, ppr.pStyle);
        }
        else if (pn == QLatin1String("r"))
        {
            pb.runs = collectRuns(px, imagesByRelId, hyperlinkTargets);
        }
        else if (pn == QLatin1String("hyperlink"))
        {
            QString relId = px.attributes().value(QLatin1String("r:id")).toString();
            pb.runs =
                collectRuns(px, imagesByRelId, hyperlinkTargets, hyperlinkTargets.value(relId));
        }
    }
    if (px.hasError())
        qWarning() << "Failed to re-parse paragraph XML:" << px.errorString();
    return pb;
}

static QVector<RunFragment> collectTextboxParagraphs(QXmlStreamReader& r,
    const QMap<QString, ImageRel>& imagesByRelId,
    const QMap<QString, QString>& hyperlinkTargets)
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
            ParaBuffer pb = parseParagraph(r, imagesByRelId, hyperlinkTargets);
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
