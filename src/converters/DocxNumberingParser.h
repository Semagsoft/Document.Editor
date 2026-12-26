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

#include <QMap>
#include <QTextListFormat>
#include <QVector>

// Describes one numbering level (a w:lvl in numbering.xml), mapping an ilvl to
// a list style and an indent.
struct NumLevel
{
    QTextListFormat::Style style = QTextListFormat::ListDisc;
    int indent = 1;
};

// A numbering definition: up to nine levels, indexed by ilvl.
struct NumDef
{
    QVector<NumLevel> levels;
};

// Parses the contents of word/numbering.xml and returns a map of numId -> NumDef.
// Returns an empty map when the document has no numbering part.
QMap<int, NumDef> parseNumbering(const QByteArray& xml);
