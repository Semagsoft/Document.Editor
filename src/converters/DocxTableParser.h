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
    const QMap<int, NumDef>& numbering);
