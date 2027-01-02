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
#pragma once

#include <QByteArray>
#include <QColor>
#include <QMarginsF>
#include <QSizeF>
#include <QString>
#include <QTextDocument>
#include <QTextFormat>
#include <QVector>

#include <memory>

// Char-format property used to tag page-number field fragments ("PAGE" /
// "NUMPAGES") so paint/print can substitute the current numbers.
static constexpr int kPageFieldProperty = QTextFormat::UserProperty + 100;

// One page-format section of a document: a run of blocks sharing a page
// size/margins and header/footer content. Sections are recorded by DOCX
// (w:sectPr) and ODT (master pages) loaders and consumed by the editor's
// pagination/paint/print and by the writers.
struct PageSection
{
    enum class BreakType
    {
        NextPage,
        Continuous,
        EvenPage,
        OddPage
    };

    int startBlock = 0; // first block number belonging to this section
    QSizeF pageSize {816, 1056};
    QMarginsF margins {96, 96, 96, 96};
    BreakType breakType = BreakType::NextPage;
    QString masterName; // ODT master page this section uses (if any)
    bool titlePage = false; // DOCX: different first-page header/footer
    int pageNumberStart = 0; // 0 = continue numbering
    QColor background; // solid page color (invalid = use document default)
    QByteArray backgroundImage; // optional bitmap page background (stretched)
    QString backgroundImageName;
    QString pageNumberFormat; // "decimal", "lowerRoman", ... (empty = decimal)
    int columns = 1;
    std::shared_ptr<QTextDocument> header;
    std::shared_ptr<QTextDocument> footer;
    std::shared_ptr<QTextDocument> firstHeader;
    std::shared_ptr<QTextDocument> firstFooter;
    std::shared_ptr<QTextDocument> evenHeader;
    std::shared_ptr<QTextDocument> evenFooter;
};

// Computed geometry of one physical page (editor pagination output).
// size/margins are logical (96-DPI px, zoom-independent); top is the
// page's Y offset in display coordinates (zoom-scaled, pages stacked).
struct PageGeometry
{
    QSizeF size;
    QMarginsF margins;
    qreal top = 0;
    int startBlock = 0;
    int sectionIndex = 0;
    int pageNumber = 1; // logical number (honors pageNumberStart)
    bool blank = false; // inserted for even/odd parity, has no content
};

inline int sectionIndexForBlock(const QVector<PageSection>& sections, int blockNumber)
{
    int idx = 0;
    for (int i = 0; i < sections.size(); ++i)
    {
        if (sections.at(i).startBlock <= blockNumber)
            idx = i;
        else
            break;
    }
    return idx;
}

inline QString formatPageNumber(int number, const QString& format)
{
    if (number <= 0)
        number = 1;
    const QString f = format.toLower();
    if (f.contains(QStringLiteral("roman")))
    {
        static const char* roman[][2] = {{"M", "m"},
            {"CM", "cm"},
            {"D", "d"},
            {"CD", "cd"},
            {"C", "c"},
            {"XC", "xc"},
            {"L", "l"},
            {"XL", "xl"},
            {"X", "x"},
            {"IX", "ix"},
            {"V", "v"},
            {"IV", "iv"},
            {"I", "i"}};
        static const int values[] = {1000, 900, 500, 400, 100, 90, 50, 40, 10, 9, 5, 4, 1};
        QString out;
        int n = number;
        for (int i = 0; i < 13; ++i)
        {
            while (n >= values[i])
            {
                out += QLatin1String(roman[i][f.startsWith(QLatin1Char('l')) ? 1 : 0]);
                n -= values[i];
            }
        }
        return out;
    }
    if (f.contains(QStringLiteral("letter")))
    {
        QString out;
        int n = number;
        while (n > 0)
        {
            --n;
            out.prepend(QChar((f.startsWith(QLatin1Char('l')) ? 'a' : 'A') + (n % 26)));
            n /= 26;
        }
        return out;
    }
    return QString::number(number);
}
