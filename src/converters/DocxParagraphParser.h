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
