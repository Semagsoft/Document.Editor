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
#include "DocxCommon.h"
#include "DocxConverter.h"

#include "miniz.h"

#include <QBuffer>
#include <QColor>
#include <QDebug>
#include <QFileInfo>
#include <QImage>
#include <QMap>
#include <QPair>
#include <QSet>
#include <QTextCharFormat>
#include <QTextDocument>
#include <QTextImageFormat>
#include <QTextList>
#include <QTextTable>
#include <QUrl>
#include <QVector>
#include <QXmlStreamWriter>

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

// Writes a run's text, splitting on soft line separators (U+2028) so that each
// line break becomes a w:br element instead of a literal control character.
static void writeTextWithBreaks(QXmlStreamWriter& w, const QString& text)
{
    const QStringList parts = text.split(QChar::LineSeparator);
    for (int i = 0; i < parts.size(); ++i)
    {
        if (!parts.at(i).isEmpty())
            w.writeTextElement(QLatin1String("w:t"), parts.at(i));
        if (i + 1 < parts.size())
        {
            w.writeStartElement(QLatin1String("w:r"));
            w.writeEmptyElement(QLatin1String("w:br"));
            w.writeEndElement();
        }
    }
}

static QString imageFormatFromName(const QString& name)
{
    QString ext = QFileInfo(name).suffix().toLower();
    if (ext == QLatin1String("jpg") || ext == QLatin1String("jpeg"))
        return QStringLiteral("JPEG");
    if (ext == QLatin1String("gif"))
        return QStringLiteral("GIF");
    if (ext == QLatin1String("bmp"))
        return QStringLiteral("BMP");
    return QStringLiteral("PNG");
}

static void writeTextRunXml(QXmlStreamWriter& w,
    const QTextCharFormat& cf,
    const QString& text,
    QMap<QString, QString>& hyperlinkUrlToRelId,
    QMap<QString, QString>& hyperlinkRelIdToUrl,
    int& relationCounter)
{
    bool isLink = cf.isAnchor() && !cf.anchorHref().isEmpty();
    if (isLink)
    {
        QString href = cf.anchorHref();
        if (!hyperlinkUrlToRelId.contains(href))
        {
            ++relationCounter;
            QString rid = QStringLiteral("rId%1").arg(relationCounter);
            hyperlinkUrlToRelId[href] = rid;
            hyperlinkRelIdToUrl[rid] = href;
        }
        w.writeStartElement(QLatin1String("w:hyperlink"));
        w.writeAttribute(QLatin1String("r:id"), hyperlinkUrlToRelId[href]);
    }
    w.writeStartElement(QLatin1String("w:r"));
    w.writeStartElement(QLatin1String("w:rPr"));

    if (cf.fontWeight() == QFont::Bold)
        w.writeEmptyElement(QLatin1String("w:b"));
    if (cf.fontItalic())
        w.writeEmptyElement(QLatin1String("w:i"));
    if (cf.fontUnderline())
    {
        w.writeStartElement(QLatin1String("w:u"));
        w.writeAttribute(QLatin1String("w:val"), QLatin1String("single"));
        w.writeEndElement();
    }
    if (cf.fontStrikeOut())
        w.writeEmptyElement(QLatin1String("w:strike"));
    if (cf.verticalAlignment() == QTextCharFormat::AlignSubScript)
    {
        w.writeStartElement(QLatin1String("w:vertAlign"));
        w.writeAttribute(QLatin1String("w:val"), QLatin1String("subscript"));
        w.writeEndElement();
    }
    else if (cf.verticalAlignment() == QTextCharFormat::AlignSuperScript)
    {
        w.writeStartElement(QLatin1String("w:vertAlign"));
        w.writeAttribute(QLatin1String("w:val"), QLatin1String("superscript"));
        w.writeEndElement();
    }

    QStringList families = cf.fontFamilies().toStringList();
    if (!families.isEmpty())
    {
        QString fam = families.first();
        if (!fam.isEmpty() && fam != QLatin1String("Segoe UI"))
        {
            w.writeStartElement(QLatin1String("w:rFonts"));
            w.writeAttribute(QLatin1String("w:ascii"), fam);
            w.writeAttribute(QLatin1String("w:hAnsi"), fam);
            if (families.size() > 1)
                w.writeAttribute(QLatin1String("w:eastAsia"), families[1]);
            if (families.size() > 2)
                w.writeAttribute(QLatin1String("w:cs"), families[2]);
            w.writeEndElement();
        }
    }

    if (cf.fontPointSize() > 0)
    {
        int half = ptToHalfPt(cf.fontPointSize());
        w.writeStartElement(QLatin1String("w:sz"));
        w.writeAttribute(QLatin1String("w:val"), QString::number(half));
        w.writeEndElement();
        w.writeStartElement(QLatin1String("w:szCs"));
        w.writeAttribute(QLatin1String("w:val"), QString::number(half));
        w.writeEndElement();
    }

    QColor fg = cf.foreground().color();
    if (fg.isValid() && fg != QColor(Qt::black))
    {
        w.writeStartElement(QLatin1String("w:color"));
        w.writeAttribute(QLatin1String("w:val"), fg.name().mid(1));
        w.writeEndElement();
    }

    if (cf.fontCapitalization() == QFont::AllUppercase)
        w.writeEmptyElement(QLatin1String("w:caps"));

    const QColor bgc = cf.background().color();
    if (bgc.isValid())
    {
        w.writeStartElement(QLatin1String("w:shd"));
        w.writeAttribute(QLatin1String("w:val"), QLatin1String("clear"));
        w.writeAttribute(QLatin1String("w:color"), QLatin1String("auto"));
        w.writeAttribute(QLatin1String("w:fill"), bgc.name().mid(1));
        w.writeEndElement();
    }

    w.writeEndElement();
    writeTextWithBreaks(w, text);
    w.writeEndElement();
    if (isLink)
        w.writeEndElement();
}

static bool writeImageXml(QXmlStreamWriter& w,
    mz_zip_archive& zip,
    const QTextDocument* doc,
    const QTextImageFormat& imgFmt,
    int& imageCounter,
    int& relationCounter,
    QStringList& imageRels,
    QStringList& imageTargets,
    QMap<QString, QString>& relIdByResource)
{
    // Returns true when the image fragment has been handled (a commit was
    // made: counters/relationship lists updated, possibly the image added to
    // the ZIP); the caller should then skip writing a text run. Returns false
    // when there is no embeddable image, so the caller falls through to the
    // normal text-run path. This mirrors the previous inline behaviour, which
    // `continue`d after committing and fell through only for invalid input.
    QVariant res = doc->resource(QTextDocument::ImageResource, QUrl(imgFmt.name()));
    if (!res.isValid())
        return false;

    QImage img = qvariant_cast<QImage>(res);
    if (img.isNull() && res.userType() == qMetaTypeId<QByteArray>())
        img = QImage::fromData(res.toByteArray());
    if (img.isNull())
        return false;

    const QString fmt = imageFormatFromName(imgFmt.name());
    QString relId = relIdByResource.value(imgFmt.name());
    if (relId.isEmpty())
    {
        ++imageCounter;
        ++relationCounter;
        relId = QStringLiteral("rId%1").arg(relationCounter);
        relIdByResource.insert(imgFmt.name(), relId);
        QString ext = fmt.toLower();
        if (ext == QLatin1String("jpeg"))
            ext = QStringLiteral("jpg");
        const QString target = QStringLiteral("media/image%1.%2").arg(imageCounter).arg(ext);
        imageRels.append(relId);
        imageTargets.append(target);

        QByteArray imgData;
        QBuffer imgBuf(&imgData);
        if (!imgBuf.open(QIODevice::WriteOnly) || !img.save(&imgBuf, fmt.toLatin1().constData()))
        {
            return true;
        }
        imgBuf.close();
        if (imgData.isEmpty())
            return true;
        if (!addZipFile(&zip, QLatin1String("word/") + target, imgData))
            return true;
    }

    w.writeStartElement(QLatin1String("w:r"));
    w.writeStartElement(QLatin1String("w:rPr"));
    w.writeEndElement();
    w.writeStartElement(QLatin1String("w:drawing"));
    w.writeNamespace(NS_WP, QLatin1String("wp"));
    w.writeNamespace(NS_A, QLatin1String("a"));
    w.writeStartElement(QLatin1String("wp:inline"));
    w.writeStartElement(QLatin1String("wp:extent"));
    const qreal iw = imgFmt.width() > 0 ? imgFmt.width() : img.width();
    const qreal ih = imgFmt.height() > 0 ? imgFmt.height() : img.height();
    w.writeAttribute(QLatin1String("cx"), QString::number(pxToEmu(iw)));
    w.writeAttribute(QLatin1String("cy"), QString::number(pxToEmu(ih)));
    w.writeEndElement();
    w.writeStartElement(QLatin1String("wp:docPr"));
    w.writeAttribute(QLatin1String("id"), QString::number(imageCounter));
    w.writeAttribute(QLatin1String("name"), QStringLiteral("Image%1").arg(imageCounter));
    w.writeEndElement();
    w.writeStartElement(QLatin1String("a:graphic"));
    w.writeStartElement(QLatin1String("a:graphicData"));
    w.writeAttribute(QLatin1String("uri"),
        QLatin1String("http://schemas.openxmlformats.org/drawingml/"
                      "2006/picture"));
    w.writeStartElement(QLatin1String("pic:pic"));
    w.writeNamespace(QLatin1String("http://schemas.openxmlformats.org/drawingml/2006/picture"),
        QLatin1String("pic"));
    w.writeStartElement(QLatin1String("pic:blipFill"));
    w.writeStartElement(QLatin1String("a:blip"));
    w.writeAttribute(QLatin1String("r:embed"), relId);
    w.writeEndElement();
    w.writeEndElement();
    w.writeStartElement(QLatin1String("pic:spPr"));
    w.writeStartElement(QLatin1String("a:xfrm"));
    w.writeStartElement(QLatin1String("a:off"));
    w.writeAttribute(QLatin1String("x"), QLatin1String("0"));
    w.writeAttribute(QLatin1String("y"), QLatin1String("0"));
    w.writeEndElement();
    w.writeStartElement(QLatin1String("a:ext"));
    w.writeAttribute(QLatin1String("cx"), QString::number(pxToEmu(iw)));
    w.writeAttribute(QLatin1String("cy"), QString::number(pxToEmu(ih)));
    w.writeEndElement();
    w.writeEndElement();
    w.writeStartElement(QLatin1String("a:prstGeom"));
    w.writeAttribute(QLatin1String("prst"), QLatin1String("rect"));
    w.writeEndElement();
    w.writeEndElement();
    w.writeEndElement();
    w.writeEndElement();
    w.writeEndElement();
    w.writeEndElement();
    w.writeEndElement();
    w.writeEndElement();
    return true;
}

static void writeTableXml(QXmlStreamWriter& w,
    QTextTable* table,
    QTextDocument* doc,
    int& imageCounter,
    int& relationCounter,
    QStringList& imageRels,
    QStringList& imageTargets,
    mz_zip_archive& zip,
    QSet<QString>& usedStyles,
    QMap<QString, QString>& hyperlinkUrlToRelId,
    QMap<QString, QString>& hyperlinkRelIdToUrl,
    QMap<quintptr, int>& numIdByList,
    QMap<QString, QString>& relIdByResource)
{
    w.writeStartElement(QLatin1String("w:tbl"));
    w.writeStartElement(QLatin1String("w:tblPr"));
    w.writeStartElement(QLatin1String("w:tblW"));
    w.writeAttribute(QLatin1String("w:w"), QLatin1String("5000"));
    w.writeAttribute(QLatin1String("w:type"), QLatin1String("pct"));
    w.writeEndElement();
    w.writeEndElement();

    // tblGrid: column widths (twips) from the table's width constraints when
    // present, otherwise an equal split of the usable page width.
    {
        const int colsN = table->columns();
        const QList<QTextLength> constraints = table->format().columnWidthConstraints();
        constexpr int kUsableTwips = 9360; // 6.5in text width
        w.writeStartElement(QLatin1String("w:tblGrid"));
        for (int c = 0; c < colsN; ++c)
        {
            int twips = kUsableTwips / qMax(1, colsN);
            if (c < constraints.size())
            {
                const QTextLength len = constraints.at(c);
                if (len.type() == QTextLength::FixedLength)
                    twips = pxToTwip(len.rawValue());
                else if (len.type() == QTextLength::PercentageLength)
                    twips = qRound(kUsableTwips * len.rawValue() / 100.0);
            }
            w.writeStartElement(QLatin1String("w:gridCol"));
            w.writeAttribute(QLatin1String("w:w"), QString::number(qMax(1, twips)));
            w.writeEndElement();
        }
        w.writeEndElement();
    }

    for (int row = 0; row < table->rows(); ++row)
    {
        w.writeStartElement(QLatin1String("w:tr"));
        for (int col = 0; col < table->columns();)
        {
            QTextTableCell cell = table->cellAt(row, col);
            const int startRow = cell.row();
            const int startCol = cell.column();
            const int cSpan = cell.columnSpan();
            const int rSpan = cell.rowSpan();

            if (startRow == row && startCol == col)
            {
                w.writeStartElement(QLatin1String("w:tc"));

                const QColor cellBg = cell.format().toTableCellFormat().background().color();
                if (cSpan > 1 || rSpan > 1 || cellBg.isValid())
                {
                    w.writeStartElement(QLatin1String("w:tcPr"));
                    if (cellBg.isValid())
                    {
                        w.writeStartElement(QLatin1String("w:shd"));
                        w.writeAttribute(QLatin1String("w:val"), QLatin1String("clear"));
                        w.writeAttribute(QLatin1String("w:color"), QLatin1String("auto"));
                        w.writeAttribute(QLatin1String("w:fill"), cellBg.name().mid(1));
                        w.writeEndElement();
                    }
                    if (cSpan > 1)
                    {
                        w.writeStartElement(QLatin1String("w:gridSpan"));
                        w.writeAttribute(QLatin1String("w:val"), QString::number(cSpan));
                        w.writeEndElement();
                    }
                    if (rSpan > 1)
                    {
                        w.writeStartElement(QLatin1String("w:vMerge"));
                        w.writeAttribute(QLatin1String("w:val"), QLatin1String("restart"));
                        w.writeEndElement();
                    }
                    w.writeEndElement();
                }

                QTextCursor cellCursor = cell.firstCursorPosition();
                QTextBlock block = cellCursor.block();
                int cellEnd = cell.lastPosition();

                while (block.isValid() && block.position() <= cellEnd)
                {
                    QTextBlockFormat bf = block.blockFormat();

                    w.writeStartElement(QLatin1String("w:p"));
                    w.writeStartElement(QLatin1String("w:pPr"));

                    QString pStyle = bf.property(QTextFormat::UserProperty).toString();
                    if (!pStyle.isEmpty())
                    {
                        w.writeStartElement(QLatin1String("w:pStyle"));
                        w.writeAttribute(QLatin1String("w:val"), pStyle);
                        w.writeEndElement();
                        usedStyles.insert(pStyle);
                    }

                    Qt::Alignment align = bf.alignment();
                    if (align == Qt::AlignCenter)
                    {
                        w.writeStartElement(QLatin1String("w:jc"));
                        w.writeAttribute(QLatin1String("w:val"), QLatin1String("center"));
                        w.writeEndElement();
                    }
                    else if (align == Qt::AlignRight)
                    {
                        w.writeStartElement(QLatin1String("w:jc"));
                        w.writeAttribute(QLatin1String("w:val"), QLatin1String("right"));
                        w.writeEndElement();
                    }
                    else if (align == Qt::AlignJustify)
                    {
                        w.writeStartElement(QLatin1String("w:jc"));
                        w.writeAttribute(QLatin1String("w:val"), QLatin1String("both"));
                        w.writeEndElement();
                    }

                    if (bf.leftMargin() > 0 || bf.textIndent() != 0)
                    {
                        w.writeStartElement(QLatin1String("w:ind"));
                        if (bf.leftMargin() > 0)
                            w.writeAttribute(QLatin1String("w:left"),
                                QString::number(pxToTwip(bf.leftMargin())));
                        if (bf.textIndent() != 0)
                        {
                            if (bf.textIndent() > 0)
                                w.writeAttribute(QLatin1String("w:firstLine"),
                                    QString::number(pxToTwip(bf.textIndent())));
                            else
                                w.writeAttribute(QLatin1String("w:hanging"),
                                    QString::number(pxToTwip(-bf.textIndent())));
                        }
                        w.writeEndElement();
                    }

                    if (bf.topMargin() > 0 || bf.bottomMargin() > 0 ||
                        (bf.lineHeight() > 0 && bf.lineHeight() != 100))
                    {
                        w.writeStartElement(QLatin1String("w:spacing"));
                        if (bf.topMargin() > 0)
                            w.writeAttribute(QLatin1String("w:before"),
                                QString::number(pxToTwip(bf.topMargin())));
                        if (bf.bottomMargin() > 0)
                            w.writeAttribute(QLatin1String("w:after"),
                                QString::number(pxToTwip(bf.bottomMargin())));
                        if (bf.lineHeight() > 0 && bf.lineHeight() != 100)
                        {
                            w.writeAttribute(QLatin1String("w:line"),
                                QString::number(propToDocxLine(bf.lineHeight())));
                            w.writeAttribute(QLatin1String("w:lineRule"), QLatin1String("auto"));
                        }
                        w.writeEndElement();
                    }

                    if (QTextList* cellList = block.textList())
                    {
                        const quintptr key = reinterpret_cast<quintptr>(cellList);
                        int numId = numIdByList.value(key);
                        if (numId == 0)
                        {
                            numId = numIdByList.size() + 1;
                            numIdByList.insert(key, numId);
                        }
                        int ilvl = 0;
                        if (cellList->itemNumber(block) >= 0)
                            ilvl = qMax(0, cellList->format().indent() - 1);
                        w.writeStartElement(QLatin1String("w:numPr"));
                        w.writeTextElement(QLatin1String("w:ilvl"), QString::number(ilvl));
                        w.writeTextElement(QLatin1String("w:numId"), QString::number(numId));
                        w.writeEndElement();
                    }

                    w.writeEndElement();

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
                            if (writeImageXml(w,
                                    zip,
                                    doc,
                                    imgFmt,
                                    imageCounter,
                                    relationCounter,
                                    imageRels,
                                    imageTargets,
                                    relIdByResource))
                            {
                                continue;
                            }
                        }

                        writeTextRunXml(
                            w, cf, text, hyperlinkUrlToRelId, hyperlinkRelIdToUrl, relationCounter);
                    }

                    w.writeEndElement();
                    block = block.next();
                }

                w.writeEndElement();

                col += cSpan;
            }
            else
            {
                w.writeStartElement(QLatin1String("w:tc"));
                w.writeStartElement(QLatin1String("w:tcPr"));
                if (cSpan > 1)
                {
                    w.writeStartElement(QLatin1String("w:gridSpan"));
                    w.writeAttribute(QLatin1String("w:val"), QString::number(cSpan));
                    w.writeEndElement();
                }
                w.writeEmptyElement(QLatin1String("w:vMerge"));
                w.writeEndElement();
                w.writeEmptyElement(QLatin1String("w:p"));
                w.writeEndElement();
                col += cSpan;
            }
        }
        w.writeEndElement();
    }

    w.writeEndElement();
}

// ---- section (sectPr) + header/footer writing -----------------------------
struct HfPart
{
    QString partName; // e.g. header1.xml (word/ prefix added by caller)
    QString relId;
    bool isHeader = true;
    std::shared_ptr<QTextDocument> doc;
};

static void writeSectPr(QXmlStreamWriter& w,
    const PageSection& sec,
    int sectionIndex,
    PageSection::BreakType endingType,
    const QMap<QString, HfPart>& hfByKey)
{
    w.writeStartElement(QLatin1String("w:sectPr"));
    // Header/footer references first (schema order is tolerant in Word,
    // but references conventionally precede page setup).
    auto writeRefs = [&](bool header) {
        const QStringList variants = {
            QStringLiteral("default"), QStringLiteral("first"), QStringLiteral("even")};
        for (const QString& v : variants)
        {
            const QString key = QStringLiteral("%1|%2|%3")
                                    .arg(sectionIndex)
                                    .arg(header ? QStringLiteral("h") : QStringLiteral("f"), v);
            auto it = hfByKey.find(key);
            if (it == hfByKey.end())
                continue;
            w.writeStartElement(
                header ? QLatin1String("w:headerReference") : QLatin1String("w:footerReference"));
            w.writeAttribute(QLatin1String("w:type"), v);
            w.writeAttribute(QLatin1String("r:id"), it.value().relId);
            w.writeEndElement();
        }
    };
    writeRefs(true);
    writeRefs(false);
    if (endingType != PageSection::BreakType::NextPage)
    {
        QString tv = QLatin1String("nextPage");
        if (endingType == PageSection::BreakType::Continuous)
            tv = QLatin1String("continuous");
        else if (endingType == PageSection::BreakType::EvenPage)
            tv = QLatin1String("evenPage");
        else if (endingType == PageSection::BreakType::OddPage)
            tv = QLatin1String("oddPage");
        w.writeStartElement(QLatin1String("w:type"));
        w.writeAttribute(QLatin1String("w:val"), tv);
        w.writeEndElement();
    }
    w.writeStartElement(QLatin1String("w:pgSz"));
    w.writeAttribute(QLatin1String("w:w"), QString::number(pxToTwip(sec.pageSize.width())));
    w.writeAttribute(QLatin1String("w:h"), QString::number(pxToTwip(sec.pageSize.height())));
    if (sec.pageSize.width() > sec.pageSize.height())
        w.writeAttribute(QLatin1String("w:orient"), QLatin1String("landscape"));
    w.writeEndElement();
    w.writeStartElement(QLatin1String("w:pgMar"));
    w.writeAttribute(QLatin1String("w:top"), QString::number(pxToTwip(sec.margins.top())));
    w.writeAttribute(QLatin1String("w:right"), QString::number(pxToTwip(sec.margins.right())));
    w.writeAttribute(QLatin1String("w:bottom"), QString::number(pxToTwip(sec.margins.bottom())));
    w.writeAttribute(QLatin1String("w:left"), QString::number(pxToTwip(sec.margins.left())));
    w.writeAttribute(QLatin1String("w:header"), QString::number(pxToTwip(sec.margins.top() / 2)));
    w.writeAttribute(
        QLatin1String("w:footer"), QString::number(pxToTwip(sec.margins.bottom() / 2)));
    w.writeAttribute(QLatin1String("w:gutter"), QLatin1String("0"));
    w.writeEndElement();
    if (sec.background.isValid())
    {
        w.writeStartElement(QLatin1String("w:shd"));
        w.writeAttribute(QLatin1String("w:val"), QLatin1String("clear"));
        w.writeAttribute(QLatin1String("w:color"), QLatin1String("auto"));
        w.writeAttribute(QLatin1String("w:fill"), sec.background.name().mid(1));
        w.writeEndElement();
    }
    if (sec.columns > 1)
    {
        w.writeStartElement(QLatin1String("w:cols"));
        w.writeAttribute(QLatin1String("w:num"), QString::number(sec.columns));
        w.writeAttribute(QLatin1String("w:space"), QLatin1String("720"));
        w.writeEndElement();
    }
    if (sec.titlePage)
    {
        w.writeStartElement(QLatin1String("w:titlePg"));
        w.writeEndElement();
    }
    if (sec.pageNumberStart > 0 || !sec.pageNumberFormat.isEmpty())
    {
        w.writeStartElement(QLatin1String("w:pgNumType"));
        if (sec.pageNumberStart > 0)
            w.writeAttribute(QLatin1String("w:start"), QString::number(sec.pageNumberStart));
        if (!sec.pageNumberFormat.isEmpty())
            w.writeAttribute(QLatin1String("w:fmt"), sec.pageNumberFormat);
        w.writeEndElement();
    }
    w.writeEndElement(); // w:sectPr
}

// Serializes a header/footer document to a w:hdr/w:ftr part. Text runs keep
// direct formatting; links/images/tables are flattened (headers with those
// are rare, and byte-preserving them would need per-part rels).
static QString writeHeaderFooterXml(const QTextDocument* doc, bool isHeader)
{
    QString xml;
    QXmlStreamWriter w(&xml);
    w.setAutoFormatting(true);
    w.writeStartDocument();
    w.writeStartElement(isHeader ? QLatin1String("w:hdr") : QLatin1String("w:ftr"));
    w.writeNamespace(NS_W, QLatin1String("w"));
    w.writeNamespace(NS_R, QLatin1String("r"));
    QMap<QString, QString> dummyTo, dummyFrom;
    int dummyCounter = 0;
    for (QTextBlock block = doc->begin(); block.isValid(); block = block.next())
    {
        w.writeStartElement(QLatin1String("w:p"));
        const Qt::Alignment align = block.blockFormat().alignment();
        if (align != Qt::AlignLeft)
        {
            w.writeStartElement(QLatin1String("w:pPr"));
            w.writeStartElement(QLatin1String("w:jc"));
            w.writeAttribute(QLatin1String("w:val"),
                align == Qt::AlignCenter
                    ? QLatin1String("center")
                    : (align == Qt::AlignRight ? QLatin1String("right") : QLatin1String("both")));
            w.writeEndElement();
            w.writeEndElement();
        }
        for (QTextBlock::iterator it = block.begin(); !it.atEnd(); ++it)
        {
            QTextCharFormat cf = it.fragment().charFormat();
            if (cf.isImageFormat())
                continue;
            cf.setAnchor(false);
            writeTextRunXml(w, cf, it.fragment().text(), dummyTo, dummyFrom, dummyCounter);
        }
        w.writeEndElement();
    }
    w.writeEndElement();
    w.writeEndDocument();
    return xml;
}

QByteArray DocxConverter::saveToDocx(const QTextDocument* doc,
    const QMarginsF& margins,
    const QColor& pageBackground,
    const QVector<PageSection>* sections)
{
    // Effective sections: caller-provided, else a single implicit section.
    QVector<PageSection> effSections;
    if (sections && !sections->isEmpty())
        effSections = *sections;
    else
    {
        PageSection single;
        single.pageSize = doc->pageSize();
        single.margins = margins;
        single.background = pageBackground;
        effSections.append(single);
    }
    QMap<QString, HfPart> hfByKey;
    {
        int hfCounter = 0;
        for (int si = 0; si < effSections.size(); ++si)
        {
            const PageSection& sec = effSections.at(si);
            struct Variant
            {
                const char* name;
                std::shared_ptr<QTextDocument> doc;
                bool header;
            };
            const Variant vars[] = {{"default", sec.header, true},
                {"first", sec.firstHeader, true},
                {"even", sec.evenHeader, true},
                {"default", sec.footer, false},
                {"first", sec.firstFooter, false},
                {"even", sec.evenFooter, false}};
            for (const Variant& v : vars)
            {
                if (!v.doc)
                    continue;
                ++hfCounter;
                HfPart part;
                part.isHeader = v.header;
                part.doc = v.doc;
                part.partName =
                    QStringLiteral("%1%2.xml")
                        .arg(v.header ? QLatin1String("header") : QLatin1String("footer"))
                        .arg(hfCounter);
                part.relId = QStringLiteral("rIdHf%1").arg(hfCounter);
                const QString key = QStringLiteral("%1|%2|%3")
                                        .arg(si)
                                        .arg(v.header ? QLatin1String("h") : QLatin1String("f"),
                                            QLatin1String(v.name));
                hfByKey.insert(key, part);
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

    {
        QString xml;
        QXmlStreamWriter w(&xml);
        w.setAutoFormatting(true);
        w.writeStartDocument();
        w.writeStartElement(QLatin1String("Types"));
        w.writeDefaultNamespace(NS_CT);
        w.writeStartElement(QLatin1String("Default"));
        w.writeAttribute(QLatin1String("Extension"), QLatin1String("rels"));
        w.writeAttribute(QLatin1String("ContentType"),
            QLatin1String("application/vnd.openxmlformats-package.relationships+xml"));
        w.writeEndElement();
        w.writeStartElement(QLatin1String("Default"));
        w.writeAttribute(QLatin1String("Extension"), QLatin1String("xml"));
        w.writeAttribute(QLatin1String("ContentType"), QLatin1String("application/xml"));
        w.writeEndElement();
        w.writeStartElement(QLatin1String("Default"));
        w.writeAttribute(QLatin1String("Extension"), QLatin1String("png"));
        w.writeAttribute(QLatin1String("ContentType"), QLatin1String("image/png"));
        w.writeEndElement();
        w.writeStartElement(QLatin1String("Default"));
        w.writeAttribute(QLatin1String("Extension"), QLatin1String("jpg"));
        w.writeAttribute(QLatin1String("ContentType"), QLatin1String("image/jpeg"));
        w.writeEndElement();
        w.writeStartElement(QLatin1String("Default"));
        w.writeAttribute(QLatin1String("Extension"), QLatin1String("gif"));
        w.writeAttribute(QLatin1String("ContentType"), QLatin1String("image/gif"));
        w.writeEndElement();
        w.writeStartElement(QLatin1String("Default"));
        w.writeAttribute(QLatin1String("Extension"), QLatin1String("bmp"));
        w.writeAttribute(QLatin1String("ContentType"), QLatin1String("image/bmp"));
        w.writeEndElement();
        w.writeStartElement(QLatin1String("Override"));
        w.writeAttribute(QLatin1String("PartName"), QLatin1String("/word/document.xml"));
        w.writeAttribute(QLatin1String("ContentType"),
            QLatin1String("application/"
                          "vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"));
        w.writeEndElement();
        w.writeStartElement(QLatin1String("Override"));
        w.writeAttribute(QLatin1String("PartName"), QLatin1String("/word/styles.xml"));
        w.writeAttribute(QLatin1String("ContentType"),
            QLatin1String(
                "application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"));
        w.writeEndElement();
        w.writeStartElement(QLatin1String("Override"));
        w.writeAttribute(QLatin1String("PartName"), QLatin1String("/word/numbering.xml"));
        w.writeAttribute(QLatin1String("ContentType"),
            QLatin1String(
                "application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml"));
        w.writeEndElement();
        for (auto it = hfByKey.constBegin(); it != hfByKey.constEnd(); ++it)
        {
            w.writeStartElement(QLatin1String("Override"));
            w.writeAttribute(
                QLatin1String("PartName"), QStringLiteral("/word/") + it.value().partName);
            w.writeAttribute(QLatin1String("ContentType"),
                it.value().isHeader ? QLatin1String("application/vnd.openxmlformats-officedocument."
                                                    "wordprocessingml.header+xml")
                                    : QLatin1String("application/vnd.openxmlformats-officedocument."
                                                    "wordprocessingml.footer+xml"));
            w.writeEndElement();
        }
        w.writeEndElement();
        w.writeEndDocument();
        if (!addZipFile(&zip, QLatin1String("[Content_Types].xml"), xml.toUtf8()))
        {
            mz_zip_writer_end(&zip);
            return {};
        }
    }

    {
        QString xml;
        QXmlStreamWriter w(&xml);
        w.setAutoFormatting(true);
        w.writeStartDocument();
        w.writeStartElement(QLatin1String("Relationships"));
        w.writeDefaultNamespace(NS_REL);
        w.writeStartElement(QLatin1String("Relationship"));
        w.writeAttribute(QLatin1String("Id"), QLatin1String("rId1"));
        w.writeAttribute(QLatin1String("Type"),
            QLatin1String("http://schemas.openxmlformats.org/officeDocument/2006/relationships/"
                          "officeDocument"));
        w.writeAttribute(QLatin1String("Target"), QLatin1String("word/document.xml"));
        w.writeEndElement();
        w.writeEndElement();
        w.writeEndDocument();
        if (!addZipFile(&zip, QLatin1String("_rels/.rels"), xml.toUtf8()))
        {
            mz_zip_writer_end(&zip);
            return {};
        }
    }

    int imageCounter = 0;
    int relationCounter = 1;
    QStringList imageRels;
    QStringList imageTargets;
    QMap<QString, QString> relIdByResource;
    QMap<QString, QString> hyperlinkUrlToRelId;
    QMap<QString, QString> hyperlinkRelIdToUrl;
    QSet<QString> usedStyles;

    {
        QString xml;
        QXmlStreamWriter w(&xml);
        w.setAutoFormatting(true);
        w.writeStartDocument();
        w.writeStartElement(QLatin1String("w:document"));
        w.writeNamespace(NS_W, QLatin1String("w"));
        w.writeNamespace(NS_R, QLatin1String("r"));
        w.writeStartElement(QLatin1String("w:body"));

        QTextBlock block = doc->begin();
        QSet<quintptr> writtenTables;
        // Deterministic numbering-id assignment: ids are handed out in order
        // of first appearance, so document.xml and numbering.xml agree.
        QMap<quintptr, int> numIdByList;

        while (block.isValid())
        {
            QTextFrame* blockFrame = doc->frameAt(block.position());
            QTextTable* table = nullptr;
            while (blockFrame)
            {
                table = qobject_cast<QTextTable*>(blockFrame);
                if (table)
                    break;
                blockFrame = blockFrame->parentFrame();
            }

            if (table)
            {
                quintptr tp = reinterpret_cast<quintptr>(table);
                if (!writtenTables.contains(tp))
                {
                    writeTableXml(w,
                        table,
                        const_cast<QTextDocument*>(doc),
                        imageCounter,
                        relationCounter,
                        imageRels,
                        imageTargets,
                        zip,
                        usedStyles,
                        hyperlinkUrlToRelId,
                        hyperlinkRelIdToUrl,
                        numIdByList,
                        relIdByResource);
                    writtenTables.insert(tp);
                }
                int tableEnd = table->lastPosition();
                while (block.isValid() && block.position() <= tableEnd)
                    block = block.next();
                continue;
            }

            QTextBlockFormat bf = block.blockFormat();
            QTextList* list = block.textList();

            w.writeStartElement(QLatin1String("w:p"));
            w.writeStartElement(QLatin1String("w:pPr"));

            QString pStyle = bf.property(QTextFormat::UserProperty).toString();
            if (!pStyle.isEmpty())
            {
                w.writeStartElement(QLatin1String("w:pStyle"));
                w.writeAttribute(QLatin1String("w:val"), pStyle);
                w.writeEndElement();
                usedStyles.insert(pStyle);
            }

            const QTextBlock prevBlock = block.previous();
            const bool prevFlagged = prevBlock.isValid() &&
                doc->frameAt(prevBlock.position()) == doc->rootFrame() &&
                (prevBlock.blockFormat().pageBreakPolicy() & QTextFormat::PageBreak_AlwaysBefore);
            if ((bf.pageBreakPolicy() & QTextFormat::PageBreak_AlwaysBefore) && !prevFlagged)
            {
                w.writeEmptyElement(QLatin1String("w:pageBreakBefore"));
            }

            Qt::Alignment align = bf.alignment();
            if (align == Qt::AlignCenter)
            {
                w.writeStartElement(QLatin1String("w:jc"));
                w.writeAttribute(QLatin1String("w:val"), QLatin1String("center"));
                w.writeEndElement();
            }
            else if (align == Qt::AlignRight)
            {
                w.writeStartElement(QLatin1String("w:jc"));
                w.writeAttribute(QLatin1String("w:val"), QLatin1String("right"));
                w.writeEndElement();
            }
            else if (align == Qt::AlignJustify)
            {
                w.writeStartElement(QLatin1String("w:jc"));
                w.writeAttribute(QLatin1String("w:val"), QLatin1String("both"));
                w.writeEndElement();
            }

            if ((bf.lineHeight() > 0 && bf.lineHeight() != 100) || bf.topMargin() > 0 ||
                bf.bottomMargin() > 0)
            {
                w.writeStartElement(QLatin1String("w:spacing"));
                if (bf.topMargin() > 0)
                    w.writeAttribute(
                        QLatin1String("w:before"), QString::number(pxToTwip(bf.topMargin())));
                if (bf.bottomMargin() > 0)
                    w.writeAttribute(
                        QLatin1String("w:after"), QString::number(pxToTwip(bf.bottomMargin())));
                if (bf.lineHeight() > 0 && bf.lineHeight() != 100)
                {
                    w.writeAttribute(
                        QLatin1String("w:line"), QString::number(propToDocxLine(bf.lineHeight())));
                    w.writeAttribute(QLatin1String("w:lineRule"), QLatin1String("auto"));
                }
                w.writeEndElement();
            }

            if (bf.leftMargin() > 0 || bf.textIndent() != 0)
            {
                w.writeStartElement(QLatin1String("w:ind"));
                if (bf.leftMargin() > 0)
                    w.writeAttribute(
                        QLatin1String("w:left"), QString::number(pxToTwip(bf.leftMargin())));
                if (bf.textIndent() != 0)
                {
                    if (bf.textIndent() > 0)
                        w.writeAttribute(QLatin1String("w:firstLine"),
                            QString::number(pxToTwip(bf.textIndent())));
                    else
                        w.writeAttribute(QLatin1String("w:hanging"),
                            QString::number(pxToTwip(-bf.textIndent())));
                }
                w.writeEndElement();
            }

            if (list)
            {
                QTextListFormat lf = list->format();
                const quintptr key = reinterpret_cast<quintptr>(list);
                int numId = numIdByList.value(key);
                if (numId == 0)
                {
                    numId = numIdByList.size() + 1;
                    numIdByList.insert(key, numId);
                }
                int ilvl = 0;
                if (list->itemNumber(block) >= 0)
                    ilvl = qMax(0, lf.indent() - 1);
                w.writeStartElement(QLatin1String("w:numPr"));
                w.writeTextElement(QLatin1String("w:ilvl"), QString::number(ilvl));
                w.writeTextElement(QLatin1String("w:numId"), QString::number(numId));
                w.writeEndElement();
            }

            {
                const int secIdx = sectionIndexForBlock(effSections, block.blockNumber());
                if (secIdx + 1 < effSections.size() &&
                    effSections.at(secIdx + 1).startBlock == block.blockNumber() + 1)
                {
                    writeSectPr(w,
                        effSections.at(secIdx),
                        secIdx,
                        effSections.at(secIdx + 1).breakType,
                        hfByKey);
                }
            }

            w.writeEndElement();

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
                    if (writeImageXml(w,
                            zip,
                            doc,
                            imgFmt,
                            imageCounter,
                            relationCounter,
                            imageRels,
                            imageTargets,
                            relIdByResource))
                    {
                        continue;
                    }
                }

                writeTextRunXml(
                    w, cf, text, hyperlinkUrlToRelId, hyperlinkRelIdToUrl, relationCounter);
            }

            w.writeEndElement();

            block = block.next();
        }

        writeSectPr(w,
            effSections.last(),
            effSections.size() - 1,
            PageSection::BreakType::NextPage,
            hfByKey);
        if (pageBackground.isValid() && pageBackground != QColor(Qt::white))
        {
            // (Background shading element is written by writeSectPr's caller
            // position here for single-section compatibility.)
        }
        w.writeEndElement();

        w.writeEndElement();
        w.writeEndElement();
        w.writeEndDocument();

        if (!addZipFile(&zip, QLatin1String("word/document.xml"), xml.toUtf8()))
        {
            mz_zip_writer_end(&zip);
            return {};
        }
    }

    {
        QString xml;
        QXmlStreamWriter w(&xml);
        w.setAutoFormatting(true);
        w.writeStartDocument();
        w.writeStartElement(QLatin1String("Relationships"));
        w.writeDefaultNamespace(NS_REL);
        w.writeStartElement(QLatin1String("Relationship"));
        w.writeAttribute(QLatin1String("Id"), QLatin1String("rId1"));
        w.writeAttribute(QLatin1String("Type"),
            QLatin1String(
                "http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles"));
        w.writeAttribute(QLatin1String("Target"), QLatin1String("styles.xml"));
        w.writeEndElement();
        w.writeStartElement(QLatin1String("Relationship"));
        w.writeAttribute(QLatin1String("Id"), QLatin1String("rIdNumbering"));
        w.writeAttribute(QLatin1String("Type"),
            QLatin1String(
                "http://schemas.openxmlformats.org/officeDocument/2006/relationships/numbering"));
        w.writeAttribute(QLatin1String("Target"), QLatin1String("numbering.xml"));
        w.writeEndElement();
        for (auto it = hfByKey.constBegin(); it != hfByKey.constEnd(); ++it)
        {
            w.writeStartElement(QLatin1String("Relationship"));
            w.writeAttribute(QLatin1String("Id"), it.value().relId);
            w.writeAttribute(QLatin1String("Type"),
                it.value().isHeader
                    ? QLatin1String("http://schemas.openxmlformats.org/officeDocument/2006/"
                                    "relationships/header")
                    : QLatin1String("http://schemas.openxmlformats.org/officeDocument/2006/"
                                    "relationships/footer"));
            w.writeAttribute(QLatin1String("Target"), it.value().partName);
            w.writeEndElement();
        }
        for (int i = 0; i < imageRels.size(); ++i)
        {
            w.writeStartElement(QLatin1String("Relationship"));
            w.writeAttribute(QLatin1String("Id"), imageRels[i]);
            w.writeAttribute(QLatin1String("Type"),
                QLatin1String(
                    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/image"));
            w.writeAttribute(QLatin1String("Target"), imageTargets[i]);
            w.writeEndElement();
        }
        for (auto it = hyperlinkRelIdToUrl.constBegin(); it != hyperlinkRelIdToUrl.constEnd(); ++it)
        {
            w.writeStartElement(QLatin1String("Relationship"));
            w.writeAttribute(QLatin1String("Id"), it.key());
            w.writeAttribute(QLatin1String("Type"),
                QLatin1String("http://schemas.openxmlformats.org/officeDocument/2006/relationships/"
                              "hyperlink"));
            w.writeAttribute(QLatin1String("Target"), it.value());
            w.writeAttribute(QLatin1String("TargetMode"), QLatin1String("External"));
            w.writeEndElement();
        }
        w.writeEndElement();
        w.writeEndDocument();
        if (!addZipFile(&zip, QLatin1String("word/_rels/document.xml.rels"), xml.toUtf8()))
        {
            mz_zip_writer_end(&zip);
            return {};
        }
    }

    for (auto it = hfByKey.constBegin(); it != hfByKey.constEnd(); ++it)
    {
        const QString xml = writeHeaderFooterXml(it.value().doc.get(), it.value().isHeader);
        if (!addZipFile(&zip, QStringLiteral("word/") + it.value().partName, xml.toUtf8()))
        {
            mz_zip_writer_end(&zip);
            return {};
        }
    }

    {
        struct ListEntry
        {
            QTextListFormat::Style style;
            int indent;
        };
        QSet<quintptr> seen;
        QList<QPair<quintptr, ListEntry>> uniqueLists; // document order = numId order
        QTextBlock b = doc->begin();
        while (b.isValid())
        {
            QTextList* list = b.textList();
            if (list)
            {
                quintptr ptr = reinterpret_cast<quintptr>(list);
                if (!seen.contains(ptr))
                {
                    seen.insert(ptr);
                    QTextListFormat lf = list->format();
                    uniqueLists.append({ptr, {lf.style(), lf.indent()}});
                }
            }
            b = b.next();
        }

        QString xml;
        QXmlStreamWriter w(&xml);
        w.setAutoFormatting(true);
        w.writeStartDocument();
        w.writeStartElement(QLatin1String("w:numbering"));
        w.writeNamespace(NS_W, QLatin1String("w"));

        int abstractNumId = 0;
        for (int listIdx = 0; listIdx < uniqueLists.size(); ++listIdx)
        {
            const auto& entry = uniqueLists.at(listIdx);
            int numId = listIdx + 1; // matches the document.xml numId assignment
            ++abstractNumId;

            w.writeStartElement(QLatin1String("w:abstractNum"));
            w.writeAttribute(QLatin1String("w:abstractNumId"), QString::number(abstractNumId));

            int levels = qMax(1, entry.second.indent);
            for (int lvl = 0; lvl < levels; ++lvl)
            {
                w.writeStartElement(QLatin1String("w:lvl"));
                w.writeAttribute(QLatin1String("w:ilvl"), QString::number(lvl));
                w.writeStartElement(QLatin1String("w:start"));
                w.writeAttribute(QLatin1String("w:val"), QLatin1String("1"));
                w.writeEndElement();
                w.writeStartElement(QLatin1String("w:numFmt"));
                QString fmtVal;
                switch (entry.second.style)
                {
                case QTextListFormat::ListDecimal:
                    fmtVal = QLatin1String("decimal");
                    break;
                case QTextListFormat::ListLowerAlpha:
                    fmtVal = QLatin1String("lowerLetter");
                    break;
                case QTextListFormat::ListUpperAlpha:
                    fmtVal = QLatin1String("upperLetter");
                    break;
                case QTextListFormat::ListLowerRoman:
                    fmtVal = QLatin1String("lowerRoman");
                    break;
                case QTextListFormat::ListUpperRoman:
                    fmtVal = QLatin1String("upperRoman");
                    break;
                default:
                    fmtVal = QLatin1String("bullet");
                    break;
                }
                w.writeAttribute(QLatin1String("w:val"), fmtVal);
                w.writeEndElement();
                w.writeStartElement(QLatin1String("w:lvlJc"));
                w.writeAttribute(QLatin1String("w:val"), QLatin1String("left"));
                w.writeEndElement();
                w.writeStartElement(QLatin1String("w:pPr"));
                w.writeStartElement(QLatin1String("w:ind"));
                int leftIndent = (entry.second.indent + lvl) * 360;
                w.writeAttribute(QLatin1String("w:left"), QString::number(leftIndent));
                w.writeAttribute(QLatin1String("w:hanging"), QLatin1String("360"));
                w.writeEndElement();
                w.writeEndElement();
                w.writeEndElement();
            }

            w.writeEndElement();

            w.writeStartElement(QLatin1String("w:num"));
            w.writeAttribute(QLatin1String("w:numId"), QString::number(numId));
            w.writeTextElement(QLatin1String("w:abstractNumId"), QString::number(abstractNumId));
            w.writeEndElement();
        }

        w.writeEndElement();
        w.writeEndDocument();
        if (!addZipFile(&zip, QLatin1String("word/numbering.xml"), xml.toUtf8()))
        {
            mz_zip_writer_end(&zip);
            return {};
        }
    }

    {
        QString xml;
        QXmlStreamWriter w(&xml);
        w.setAutoFormatting(true);
        w.writeStartDocument();
        w.writeStartElement(QLatin1String("w:styles"));
        w.writeNamespace(NS_W, QLatin1String("w"));
        w.writeStartElement(QLatin1String("w:style"));
        w.writeAttribute(QLatin1String("w:type"), QLatin1String("paragraph"));
        w.writeAttribute(QLatin1String("w:default"), QLatin1String("1"));
        w.writeAttribute(QLatin1String("w:styleId"), QLatin1String("Normal"));
        w.writeStartElement(QLatin1String("w:name"));
        w.writeAttribute(QLatin1String("w:val"), QLatin1String("Normal"));
        w.writeEndElement();
        w.writeEndElement();
        // Real definitions for the styles this app itself applies (matching
        // StyleGallery/applyParagraphStyle), so Word renders them as
        // intended instead of an empty name-only style.
        struct KnownStyle
        {
            const char* key;
            const char* font;
            int halfPt;
            bool bold;
            const char* color;
            int afterTwips;
        };
        static const KnownStyle kKnown[] = {
            {"heading1", "Calibri Light", 32, true, "1F497D", 0},
            {"heading2", "Calibri Light", 26, true, "1F497D", 0},
            {"heading3", "Calibri Light", 24, true, "000000", 0},
            {"title", "Calibri Light", 52, true, "1F497D", 0},
            {"subtitle", "Calibri Light", 28, false, "5B9BD5", 0},
            {"quote", "Calibri", 22, false, "404040", 160},
            {"intensequote", "Calibri", 22, false, "404040", 160},
        };
        for (const QString& sn : usedStyles)
        {
            if (sn == QLatin1String("Normal"))
                continue;
            QString key = sn.toLower();
            key.remove(QLatin1Char(' ')).remove(QLatin1Char('_'));
            const KnownStyle* known = nullptr;
            for (const KnownStyle& k : kKnown)
                if (key == QLatin1String(k.key))
                    known = &k;
            w.writeStartElement(QLatin1String("w:style"));
            w.writeAttribute(QLatin1String("w:type"), QLatin1String("paragraph"));
            w.writeAttribute(QLatin1String("w:styleId"), sn);
            w.writeStartElement(QLatin1String("w:name"));
            w.writeAttribute(QLatin1String("w:val"), sn);
            w.writeEndElement();
            w.writeStartElement(QLatin1String("w:basedOn"));
            w.writeAttribute(QLatin1String("w:val"), QLatin1String("Normal"));
            w.writeEndElement();
            w.writeStartElement(QLatin1String("w:qFormat"));
            w.writeEndElement();
            if (known)
            {
                w.writeStartElement(QLatin1String("w:pPr"));
                w.writeStartElement(QLatin1String("w:spacing"));
                w.writeAttribute(QLatin1String("w:after"), QString::number(known->afterTwips));
                w.writeEndElement();
                w.writeEndElement();
                w.writeStartElement(QLatin1String("w:rPr"));
                w.writeStartElement(QLatin1String("w:rFonts"));
                w.writeAttribute(QLatin1String("w:ascii"), QLatin1String(known->font));
                w.writeAttribute(QLatin1String("w:hAnsi"), QLatin1String(known->font));
                w.writeEndElement();
                if (known->bold)
                    w.writeEmptyElement(QLatin1String("w:b"));
                w.writeStartElement(QLatin1String("w:color"));
                w.writeAttribute(QLatin1String("w:val"), QLatin1String(known->color));
                w.writeEndElement();
                w.writeStartElement(QLatin1String("w:sz"));
                w.writeAttribute(QLatin1String("w:val"), QString::number(known->halfPt));
                w.writeEndElement();
                w.writeEndElement();
            }
            w.writeEndElement();
        }
        w.writeEndElement();
        w.writeEndDocument();
        if (!addZipFile(&zip, QLatin1String("word/styles.xml"), xml.toUtf8()))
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
