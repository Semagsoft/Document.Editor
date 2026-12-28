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

#include <QObject>
#include <QString>
#include <QStringList>

class DocumentEditor;
class QWidget;

// InsertService holds all "insert something into the active document" operations.
// These are stateless utilities: they take a DocumentEditor (and an optional
// parent widget for dialogs) and perform the insertion. No document lifecycle,
// no import/export, no printing.
class InsertService : public QObject
{
    Q_OBJECT

public:
    explicit InsertService(QObject* parent = nullptr);

    static void insertTableInteractive(QWidget* parent, DocumentEditor* editor);
    static void insertImageInteractive(QWidget* parent, DocumentEditor* editor);
    static void insertShapeInteractive(QWidget* parent, DocumentEditor* editor);
    static void insertChartInteractive(QWidget* parent, DocumentEditor* editor);
    static void insertLinkInteractive(QWidget* parent, DocumentEditor* editor);
    static void insertSymbolInteractive(QWidget* parent, DocumentEditor* editor);
    static void insertHorizontalLineInteractive(DocumentEditor* editor);
    static void insertDateInteractive(QWidget* parent, DocumentEditor* editor);
    static void insertTimeInteractive(QWidget* parent, DocumentEditor* editor);
    static void insertVideoInteractive(QWidget* parent, DocumentEditor* editor);
    static void insertHeader(DocumentEditor* editor);
    static void insertFooter(DocumentEditor* editor);

    // Embed an image file into the editor's document as an image resource,
    // keyed by a hash of the path so same-basename files in different folders
    // do not collide.
    static void embedImageInDocument(
        DocumentEditor* editor, const QString& path, qreal width = 0, qreal height = 0);

    // Defense-in-depth for URLs that end up inside an href attribute: only
    // schemes the app supports may pass. A javascript:/data: href would
    // otherwise sail straight into exported HTML. An empty scheme is treated
    // as a relative/local link and allowed.
    static QString sanitizedHref(const QString& url, const QStringList& allowedSchemes);

private:
};
