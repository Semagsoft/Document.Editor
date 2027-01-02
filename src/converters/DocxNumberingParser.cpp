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
#include "DocxNumberingParser.h"

#include "DocxCommon.h"
#include "DocxXmlUtils.h"

#include <QXmlStreamReader>

#include <QtGlobal>

// Parses the contents of word/numbering.xml and returns a map of numId -> NumDef.
// Returns an empty map when the document has no numbering part.
QMap<int, NumDef> parseNumbering(const QByteArray& xml)
{
    QMap<int, NumDef> result;
    QMap<int, NumDef> abstractDefs;

    QXmlStreamReader r(xml);
    while (!r.atEnd())
    {
        r.readNext();
        if (!r.isStartElement() || r.namespaceUri() != NS_W)
            continue;
        QString n = r.name().toString();

        if (n == QLatin1String("abstractNum"))
        {
            int absId = r.attributes().value(QLatin1String("w:abstractNumId")).toInt();
            NumDef def;
            def.levels.resize(9);
            while (r.readNext() != QXmlStreamReader::Invalid)
            {
                if (r.isEndElement() && r.name().toString() == QLatin1String("abstractNum"))
                    break;
                if (!r.isStartElement() || r.name().toString() != QLatin1String("lvl"))
                    continue;
                QString ilvlStr = r.attributes().value(QLatin1String("w:ilvl")).toString();
                int ilvl = ilvlStr.isEmpty() ? 0 : ilvlStr.toInt();
                if (ilvl < 0 || ilvl >= 9)
                {
                    skipElement(r);
                    continue;
                }

                NumLevel& lv = def.levels[ilvl];
                while (r.readNext() != QXmlStreamReader::Invalid)
                {
                    if (r.isEndElement() && r.name().toString() == QLatin1String("lvl"))
                        break;
                    if (!r.isStartElement())
                        continue;
                    QString ln = r.name().toString();
                    if (ln == QLatin1String("numFmt"))
                    {
                        QString fmt = r.attributes().value(QLatin1String("w:val")).toString();
                        if (fmt == QLatin1String("decimal"))
                            lv.style = QTextListFormat::ListDecimal;
                        else if (fmt == QLatin1String("bullet"))
                            lv.style = QTextListFormat::ListDisc;
                        else if (fmt == QLatin1String("lowerLetter"))
                            lv.style = QTextListFormat::ListLowerAlpha;
                        else if (fmt == QLatin1String("upperLetter"))
                            lv.style = QTextListFormat::ListUpperAlpha;
                        else if (fmt == QLatin1String("lowerRoman"))
                            lv.style = QTextListFormat::ListLowerRoman;
                        else if (fmt == QLatin1String("upperRoman"))
                            lv.style = QTextListFormat::ListUpperRoman;
                        else
                            lv.style = QTextListFormat::ListDisc;
                    }
                    else if (ln == QLatin1String("ind"))
                    {
                        // OOXML uses w:left; newer writers may use w:start.
                        QString left = r.attributes().value(QLatin1String("w:left")).toString();
                        if (left.isEmpty())
                            left = r.attributes().value(QLatin1String("w:start")).toString();
                        if (!left.isEmpty())
                            lv.indent = qMax(1, left.toInt() / 360);
                    }
                    else
                    {
                        skipElement(r);
                    }
                }
            }
            abstractDefs[absId] = def;
        }
        else if (n == QLatin1String("num"))
        {
            int numId = r.attributes().value(QLatin1String("w:numId")).toInt();
            int absId = 0;
            while (r.readNext() != QXmlStreamReader::Invalid)
            {
                if (r.isEndElement() && r.name().toString() == QLatin1String("num"))
                    break;
                if (r.isStartElement() && r.name().toString() == QLatin1String("abstractNumId"))
                {
                    QString v = r.attributes().value(QLatin1String("w:val")).toString();
                    absId = (v.isEmpty() ? r.readElementText() : v).toInt();
                }
            }
            if (abstractDefs.contains(absId))
                result[numId] = abstractDefs[absId];
        }
    }
    return result;
}
