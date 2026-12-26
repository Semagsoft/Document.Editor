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
#pragma once

#include <QString>
#include <QtNumeric>

// Namespace URIs for OOXML (OpenXML wordprocessingml)
#define NS_W QStringLiteral("http://schemas.openxmlformats.org/wordprocessingml/2006/main")
#define NS_REL QStringLiteral("http://schemas.openxmlformats.org/package/2006/relationships")
#define NS_A QStringLiteral("http://schemas.openxmlformats.org/drawingml/2006/main")
#define NS_WP                                                                                      \
    QStringLiteral("http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing")
#define NS_CT QStringLiteral("http://schemas.openxmlformats.org/package/2006/content-types")
#define NS_R QStringLiteral("http://schemas.openxmlformats.org/officeDocument/2006/relationships")

// Unit conversion constants shared by the DOCX reader and writer.
static constexpr qreal EMU_PER_PX = 9525.0; // 914400 EMU per inch / 96 px per inch
static constexpr qreal TWIP_PER_PX = 15.0; // 1440 twips per inch / 96 px per inch
static constexpr qreal HALFPT_PER_PT = 2.0;

static inline qreal emuToPx(qlonglong emu)
{
    return static_cast<qreal>(emu) / EMU_PER_PX;
}
static inline qlonglong pxToEmu(qreal px)
{
    return qRound64(px * EMU_PER_PX);
}
static inline qreal twipToPx(int twip)
{
    return static_cast<qreal>(twip) / TWIP_PER_PX;
}
static inline int pxToTwip(qreal px)
{
    return qRound(px * TWIP_PER_PX);
}
static inline qreal halfPtToPt(int half)
{
    return static_cast<qreal>(half) / HALFPT_PER_PT;
}
static inline int ptToHalfPt(qreal pt)
{
    return qRound(pt * HALFPT_PER_PT);
}
static inline int propToDocxLine(int pct)
{
    return qRound(pct * 240.0 / 100.0);
}
static inline int docxLineToProportional(int line)
{
    if (line <= 0)
        return 100;
    return qRound(line * 100.0 / 240.0);
}
