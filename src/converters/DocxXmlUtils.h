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

#include <QList>
#include <QPair>
#include <QSet>
#include <QString>
#include <QXmlStreamReader>
#include <QXmlStreamWriter>

#include "DocxCommon.h"

// Skips the current element and all its descendants, leaving the reader
// positioned on the matching end element (or Invalid at end of document).
void skipElement(QXmlStreamReader& r);

// Tracks which namespace (prefix, uri) pairs are in scope while re-serializing
// an XML fragment, so that prefixes inherited from ancestors of the source
// document (declared on the <w:document> root) stay valid when the fragment is
// parsed in isolation. Because QXmlStreamWriter scopes declarations per
// element, each element (including siblings) must re-declare the prefixes it
// uses; tracking only the current scope stack keeps the output well-formed
// without emitting duplicate xmlns attributes for namespaces already in scope
// on an ancestor.
struct NsTracker
{
    QList<QSet<QPair<QString, QString>>> scopes;

    NsTracker() { scopes.append(QSet<QPair<QString, QString>>()); }

    bool contains(const QString& prefix, const QString& uri) const
    {
        QPair<QString, QString> key(prefix, uri);
        for (const auto& scope : scopes)
        {
            if (scope.contains(key))
                return true;
        }
        return false;
    }

    void pushScope() { scopes.append(QSet<QPair<QString, QString>>()); }

    void popScope()
    {
        if (scopes.size() > 1)
            scopes.removeLast();
    }

    void declare(QXmlStreamWriter& pw, const QString& prefix, const QString& uri)
    {
        if (prefix.isEmpty() || contains(prefix, uri))
            return;
        pw.writeNamespace(uri, prefix);
        scopes.last().insert(QPair<QString, QString>(prefix, uri));
    }
};

// Declares all namespaces in scope on the current element (plus its prefix and
// any namespaced attributes) on the writer.
void declareElementNamespaces(QXmlStreamWriter& pw, const QXmlStreamReader& xml, NsTracker& ns);

// Copies the current start element (qualified name + namespaces + attributes)
// from the reader to the writer.
void copyStartElement(QXmlStreamWriter& pw, const QXmlStreamReader& xml, NsTracker& ns);

// Serializes the element the reader is currently positioned on (a start element)
// and all its descendants into a QString of XML.
QString serializeElementXml(QXmlStreamReader& r);
