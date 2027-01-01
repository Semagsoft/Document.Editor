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
#include <QPair>
#include <QString>
#include <QTextCursor>
#include <QTextDocument>
#include <QTextList>
#include <QTextTable>
#include <QVector>
#include <QXmlStreamReader>

#include "DocxCommon.h"
#include "DocxNumberingParser.h"
#include "DocxParagraphParser.h"

// Parses a <w:tbl> element (positioned at its start tag) and inserts the table
// into the document at the cursor. numbering maps numId -> NumDef for list
// rendering; activeLists tracks running lists across cells (keyed by numId+ilvl).
// Table dimensions are clamped so a crafted document can't force a huge
// allocation (mirrors XamlConverter's clamping).
void parseTable(QXmlStreamReader& xml,
    QTextCursor& cursor,
    const QMap<QString, ImageRel>& imagesByRelId,
    const QMap<QString, QString>& hyperlinkTargets,
    QTextDocument* doc,
    QMap<QPair<int, int>, QTextList*>& activeLists,
    const QMap<int, NumDef>& numbering,
    const DocxStyles& styles = {});
