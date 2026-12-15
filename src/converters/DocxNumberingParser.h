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
