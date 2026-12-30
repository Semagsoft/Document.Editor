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
#include <QString>
#include <QTextBlockFormat>
#include <QTextCharFormat>
#include <QTextCursor>
#include <QTextDocument>
#include <QVector>
#include <QXmlStreamReader>

#include "DocxCommon.h"

// Relates a relationship ID to the image data and target path for a DOCX image.
struct ImageRel
{
    QByteArray data;
    QString target;
};

// A single fragment of run content extracted from the OOXML.
struct RunFragment
{
    QString text;
    bool isLineBreak = false;
    bool isPageBreak = false;
    bool isTab = false;
    bool isImage = false;
    QByteArray imageData;
    QString imageFileName;
    qreal imageWidth = 0;
    qreal imageHeight = 0;
    QTextCharFormat charFmt;
};

// The result of reading paragraph properties (w:pPr).
struct PPrResult
{
    int numId = -1;
    int ilvl = 0;
    QString pStyle;
    QTextBlockFormat blockFmt;
    Qt::Alignment align = Qt::AlignLeft;
};

// A buffered paragraph: its block formatting plus the list of run fragments to
// insert at the cursor.
struct ParaBuffer
{
    int numId = -1;
    int ilvl = 0;
    QTextBlockFormat blockFmt;
    Qt::Alignment align = Qt::AlignLeft;
    QVector<RunFragment> runs;
};

// Collects run fragments from the current position up to the enclosing <r>,
// <p>, or <hyperlink> boundary. imagesByRelId resolves embedded images and
// hyperlinkTargets resolves links. initialHref seeds an inherited hyperlink href
// (used for runs nested inside a hyperlink).
QVector<RunFragment> collectRuns(QXmlStreamReader& r,
    const QMap<QString, ImageRel>& imagesByRelId,
    const QMap<QString, QString>& hyperlinkTargets = {},
    const QString& initialHref = {});

// Parses a <w:p> element (positioned at its start tag) into a ParaBuffer.
ParaBuffer parseParagraph(QXmlStreamReader& r,
    const QMap<QString, ImageRel>& imagesByRelId,
    const QMap<QString, QString>& hyperlinkTargets = {});

// Inserts collected run fragments into a text cursor, embedding images as
// document resources.
void insertRunsIntoCursor(
    QTextCursor& cursor, const QVector<RunFragment>& runs, QTextDocument* doc);
