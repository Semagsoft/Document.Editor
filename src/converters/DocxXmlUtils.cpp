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
#include "DocxXmlUtils.h"

// Skips the current element and all its descendants, leaving the reader
// positioned on the matching end element.
void skipElement(QXmlStreamReader& r)
{
    int depth = 1;
    while (depth > 0 && r.readNext() != QXmlStreamReader::Invalid)
    {
        if (r.isStartElement())
            ++depth;
        if (r.isEndElement())
            --depth;
    }
}

void declareElementNamespaces(QXmlStreamWriter& pw, const QXmlStreamReader& xml, NsTracker& ns)
{
    const auto nsDecls = xml.namespaceDeclarations();
    for (const auto& nsd : nsDecls)
        ns.declare(pw, nsd.prefix().toString(), nsd.namespaceUri().toString());
    if (!xml.prefix().isEmpty())
        ns.declare(pw, xml.prefix().toString(), xml.namespaceUri().toString());
    const auto attrs = xml.attributes();
    for (const auto& attr : attrs)
    {
        if (!attr.prefix().isEmpty())
            ns.declare(pw, attr.prefix().toString(), attr.namespaceUri().toString());
    }
}

void copyStartElement(QXmlStreamWriter& pw, const QXmlStreamReader& xml, NsTracker& ns)
{
    pw.writeStartElement(xml.qualifiedName().toString());
    declareElementNamespaces(pw, xml, ns);
    for (const auto& attr : xml.attributes())
        pw.writeAttribute(attr.qualifiedName().toString(), attr.value().toString());
}

QString serializeElementXml(QXmlStreamReader& r)
{
    QString out;
    QXmlStreamWriter pw(&out);
    pw.setAutoFormatting(false);
    NsTracker ns;
    pw.writeStartElement(r.qualifiedName().toString());
    declareElementNamespaces(pw, r, ns);
    ns.declare(pw, QStringLiteral("w"), NS_W);
    ns.declare(pw, QStringLiteral("wp"), NS_WP);
    ns.declare(pw, QStringLiteral("a"), NS_A);
    ns.declare(pw, QStringLiteral("r"), NS_R);
    for (const auto& attr : r.attributes())
        pw.writeAttribute(attr.qualifiedName().toString(), attr.value().toString());

    int depth = 1;
    while (depth > 0 && r.readNext() != QXmlStreamReader::Invalid)
    {
        if (r.isStartElement())
        {
            ns.pushScope();
            copyStartElement(pw, r, ns);
            ++depth;
        }
        else if (r.isEndElement())
        {
            pw.writeEndElement();
            ns.popScope();
            --depth;
        }
        else if (r.isCharacters())
        {
            pw.writeCharacters(r.text().toString());
        }
        else if (r.isCDATA())
        {
            pw.writeCDATA(r.text().toString());
        }
        else if (r.isComment())
        {
            pw.writeComment(r.text().toString());
        }
    }
    pw.writeEndDocument();
    return out;
}
