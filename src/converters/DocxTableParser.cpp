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
#include "DocxTableParser.h"

#include "DocxXmlUtils.h"

#include <QDebug>
#include <QtGlobal>

void parseTable(QXmlStreamReader& xml,
    QTextCursor& cursor,
    const QMap<QString, ImageRel>& imagesByRelId,
    const QMap<QString, QString>& hyperlinkTargets,
    QTextDocument* doc,
    QMap<QPair<int, int>, QTextList*>& activeLists,
    const QMap<int, NumDef>& numbering,
    const DocxStyles& styles)
{
    QString tblXml;
    {
        QXmlStreamWriter pw(&tblXml);
        pw.setAutoFormatting(false);
        NsTracker ns;
        pw.writeStartElement(QLatin1String("w:tbl"));
        declareElementNamespaces(pw, xml, ns);
        ns.declare(pw, QStringLiteral("w"), NS_W);
        ns.declare(pw, QStringLiteral("wp"), NS_WP);
        ns.declare(pw, QStringLiteral("a"), NS_A);
        ns.declare(pw, QStringLiteral("r"), NS_R);
        for (const auto& attr : xml.attributes())
            pw.writeAttribute(attr.qualifiedName().toString(), attr.value().toString());

        int depth = 1;
        while (depth > 0 && xml.readNext() != QXmlStreamReader::Invalid)
        {
            if (xml.isStartElement())
            {
                ns.pushScope();
                copyStartElement(pw, xml, ns);
                ++depth;
            }
            else if (xml.isEndElement())
            {
                pw.writeEndElement();
                ns.popScope();
                --depth;
            }
            else if (xml.isCharacters())
            {
                pw.writeCharacters(xml.text().toString());
            }
            else if (xml.isCDATA())
            {
                pw.writeCDATA(xml.text().toString());
            }
            else if (xml.isComment())
            {
                pw.writeComment(xml.text().toString());
            }
        }
        pw.writeEndDocument();
    }

    struct CellContent
    {
        QVector<ParaBuffer> paragraphs;
        int colSpan = 1;
        int gridCol = 0;
        bool vMergeRestart = false;
        bool vMergeContinue = false;
        QColor shading;
    };
    QVector<qreal> gridColsPx;
    QVector<QVector<CellContent>> grid;
    int currentRow = -1;
    int rowColCursor = 0;

    QXmlStreamReader tx(tblXml);
    while (!tx.atEnd())
    {
        tx.readNext();
        if (!tx.isStartElement())
            continue;
        if (tx.name().toString() == QLatin1String("gridCol"))
        {
            const QString wv = tx.attributes().value(QLatin1String("w:w")).toString();
            if (!wv.isEmpty())
                gridColsPx.append(twipToPx(wv.toInt()));
        }
        else if (tx.name().toString() == QLatin1String("tr"))
        {
            grid.append(QVector<CellContent>());
            ++currentRow;
            rowColCursor = 0;
        }
        else if (tx.name().toString() == QLatin1String("tc") && currentRow >= 0)
        {
            CellContent cell;
            while (!tx.atEnd())
            {
                tx.readNext();
                if (tx.isEndElement() && tx.name().toString() == QLatin1String("tc"))
                    break;
                if (!tx.isStartElement())
                    continue;
                if (tx.name().toString() == QLatin1String("tcPr"))
                {
                    while (tx.readNext() != QXmlStreamReader::Invalid)
                    {
                        if (tx.isEndElement() && tx.name().toString() == QLatin1String("tcPr"))
                            break;
                        if (!tx.isStartElement())
                            continue;
                        if (tx.name().toString() == QLatin1String("gridSpan"))
                        {
                            QString v = tx.attributes().value(QLatin1String("w:val")).toString();
                            if (!v.isEmpty())
                                cell.colSpan = qMax(1, v.toInt());
                        }
                        else if (tx.name().toString() == QLatin1String("vMerge"))
                        {
                            QString v = tx.attributes().value(QLatin1String("w:val")).toString();
                            if (v == QLatin1String("continue") || v.isEmpty())
                                cell.vMergeContinue = true;
                            else
                                cell.vMergeRestart = true;
                        }
                        else if (tx.name().toString() == QLatin1String("shd"))
                        {
                            const QString fill =
                                tx.attributes().value(QLatin1String("w:fill")).toString();
                            if (fill.size() == 6)
                            {
                                bool ok = false;
                                const int rgb = fill.toInt(&ok, 16);
                                if (ok)
                                    cell.shading =
                                        QColor((rgb >> 16) & 0xFF, (rgb >> 8) & 0xFF, rgb & 0xFF);
                            }
                        }
                        else
                        {
                            skipElement(tx);
                        }
                    }
                }
                else if (tx.name().toString() == QLatin1String("p"))
                {
                    cell.paragraphs.append(
                        parseParagraph(tx, imagesByRelId, hyperlinkTargets, styles));
                }
            }
            if (currentRow >= 0 && currentRow < grid.size())
            {
                cell.gridCol = rowColCursor;
                rowColCursor += cell.colSpan;
                grid[currentRow].append(cell);
            }
        }
    }

    if (tx.hasError())
        qWarning() << "Failed to re-parse table XML:" << tx.errorString();

    if (grid.isEmpty())
        return;

    int rows = grid.size();
    int cols = 0;
    for (const auto& row : grid)
        cols = qMax(cols, row.size());
    if (cols == 0)
        return;

    // Cap table dimensions so a crafted document can't force a huge
    // allocation (mirrors XamlConverter's clamping).
    constexpr int kMaxTableRows = 500;
    constexpr int kMaxTableCols = 100;
    rows = qBound(1, rows, kMaxTableRows);
    cols = qBound(1, cols, kMaxTableCols);

    QTextTable* table = cursor.insertTable(rows, cols);

    if (gridColsPx.size() >= cols && cols > 0)
    {
        QList<QTextLength> constraints;
        for (int c = 0; c < cols; ++c)
            constraints.append(QTextLength(QTextLength::FixedLength, gridColsPx.at(c)));
        QTextTableFormat tf = table->format();
        tf.setColumnWidthConstraints(constraints);
        table->setFormat(tf);
    }

    // Collect vertical-merge ranges (per column) first, then apply each merge
    // exactly once. Merging incrementally as rows are scanned would re-merge
    // ranges that QTextTable has already folded together.
    QVector<QVector<QPair<int, int>>> mergeRanges(cols);
    QVector<int> mergeStartRow(cols, -1);
    for (int r = 0; r < rows; ++r)
    {
        for (int c = 0; c < grid[r].size(); ++c)
        {
            const CellContent& cc = grid[r][c];
            const int gc = cc.gridCol;
            if (gc >= cols)
                continue; // cell lies beyond the clamped column count
            if (cc.vMergeContinue)
            {
                if (mergeStartRow[gc] < 0)
                    mergeStartRow[gc] = r;
            }
            else if (cc.vMergeRestart)
            {
                if (mergeStartRow[gc] >= 0 && mergeStartRow[gc] < r)
                    mergeRanges[gc].append(qMakePair(mergeStartRow[gc], r - 1));
                mergeStartRow[gc] = r;
            }
            else
            {
                if (mergeStartRow[gc] >= 0 && mergeStartRow[gc] < r)
                    mergeRanges[gc].append(qMakePair(mergeStartRow[gc], r - 1));
                mergeStartRow[gc] = -1;
            }
        }
    }
    for (int c = 0; c < cols; ++c)
    {
        if (mergeStartRow[c] >= 0 && mergeStartRow[c] < rows)
            mergeRanges[c].append(qMakePair(mergeStartRow[c], rows - 1));
    }
    // Fill every cell (including vMerge continuation cells) BEFORE applying
    // merges: QTextTable::mergeCells moves the content of the merged cells
    // into the target cell, so text in continuation cells is preserved.
    for (int r = 0; r < rows; ++r)
    {
        for (int i = 0; i < grid[r].size(); ++i)
        {
            const CellContent& cc = grid[r][i];
            if (cc.gridCol >= cols)
                continue; // cell lies beyond the clamped column count
            QTextTableCell cell = table->cellAt(r, cc.gridCol);
            if (cc.shading.isValid())
            {
                QTextTableCellFormat cf = cell.format().toTableCellFormat();
                cf.setBackground(cc.shading);
                cell.setFormat(cf);
            }
            QTextCursor cellCursor = cell.firstCursorPosition();
            cellCursor.movePosition(QTextCursor::NextBlock, QTextCursor::KeepAnchor);
            cellCursor.removeSelectedText();

            bool firstPara = true;
            for (const ParaBuffer& pb : cc.paragraphs)
            {
                if (firstPara)
                {
                    cellCursor.setBlockFormat(pb.blockFmt);
                    firstPara = false;
                }
                else
                {
                    cellCursor.insertBlock(pb.blockFmt);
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
                        QTextList* list = cellCursor.createList(lf);
                        activeLists[listKey] = list;
                    }
                    activeLists[listKey]->add(cellCursor.block());
                }

                insertRunsIntoCursor(cellCursor, pb.runs, doc);
            }
        }
    }

    for (int c = 0; c < cols; ++c)
    {
        for (const QPair<int, int>& range : mergeRanges[c])
        {
            if (range.second > range.first)
                table->mergeCells(range.first, c, range.second - range.first + 1, 1);
        }
    }

    for (int r = 0; r < rows; ++r)
    {
        for (int i = 0; i < grid[r].size(); ++i)
        {
            const CellContent& cc = grid[r][i];
            if (cc.gridCol >= cols)
                continue; // cell lies beyond the clamped column count
            if (cc.colSpan > 1)
            {
                int span = qMin(cc.colSpan, cols - cc.gridCol);
                if (span > 1)
                    table->mergeCells(r, cc.gridCol, 1, span);
            }
        }
    }
}
