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
#include "InsertService.h"

#include "dialogs/InsertChartDialog.h"
#include "dialogs/InsertDateDialog.h"
#include "dialogs/InsertImageDialog.h"
#include "dialogs/InsertLinkDialog.h"
#include "dialogs/InsertShapeDialog.h"
#include "dialogs/InsertSymbolDialog.h"
#include "dialogs/InsertTableDialog.h"
#include "dialogs/InsertTimeDialog.h"
#include "dialogs/InsertVideoDialog.h"

#include "editor/DocumentEditor.h"

#include <QCryptographicHash>
#include <QDate>
#include <QImage>
#include <QMessageBox>
#include <QPixmap>
#include <QTextCursor>
#include <QTextDocument>
#include <QTextFrame>
#include <QTextImageFormat>
#include <QUrl>
#include <QUuid>

InsertService::InsertService(QObject* parent) : QObject(parent) { }

void InsertService::insertTableInteractive(QWidget* parent, DocumentEditor* editor)
{
    InsertTableDialog dlg(parent);
    if (dlg.exec() == QDialog::Accepted)
    {
        QTextCursor cursor = editor->textCursor();
        cursor.insertTable(dlg.rows(), dlg.columns());
        editor->setTextCursor(cursor);
    }
}

void InsertService::insertImageInteractive(QWidget* parent, DocumentEditor* editor)
{
    InsertImageDialog dlg(parent);
    if (dlg.exec() == QDialog::Accepted)
        embedImageInDocument(editor, dlg.imagePath(), dlg.width(), dlg.height());
}

void InsertService::insertShapeInteractive(QWidget* parent, DocumentEditor* editor)
{
    InsertShapeDialog dlg(parent);
    if (dlg.exec() == QDialog::Accepted)
    {
        QPixmap shape = dlg.generateShape(dlg.shapeName());
        if (!shape.isNull())
        {
            QTextImageFormat fmt;
            const QString resourceName =
                QStringLiteral("shape_%1").arg(QUuid::createUuid().toString(QUuid::WithoutBraces));
            editor->document()->addResource(
                QTextDocument::ImageResource, QUrl(resourceName), shape.toImage());
            fmt.setName(resourceName);
            fmt.setWidth(shape.width());
            fmt.setHeight(shape.height());
            fmt.setProperty(QTextFormat::ImageName, resourceName);
            fmt.setProperty(QTextFormat::UserProperty, QStringLiteral("shape"));
            QTextCursor cursor = editor->textCursor();
            cursor.insertImage(fmt);
            editor->setTextCursor(cursor);
        }
    }
}

void InsertService::insertChartInteractive(QWidget* parent, DocumentEditor* editor)
{
    InsertChartDialog dlg(parent);
    if (dlg.exec() == QDialog::Accepted)
    {
        ChartData data = dlg.chartData();
        QPixmap chart = dlg.generateChart(data.type);
        if (!chart.isNull())
        {
            // Embed the rendered chart as an image resource so it actually
            // displays. A JSON-as-ImageResource placeholder renders blank.
            const QImage image = chart.toImage();
            const QString resourceName =
                QStringLiteral("chart_%1").arg(QUuid::createUuid().toString(QUuid::WithoutBraces));
            editor->document()->addResource(
                QTextDocument::ImageResource, QUrl(resourceName), image);

            // Insert image referencing the resource; store type in image format name for editing
            QTextImageFormat fmt;
            fmt.setName(resourceName);
            fmt.setWidth(chart.width());
            fmt.setHeight(chart.height());
            fmt.setProperty(QTextFormat::ImageName, resourceName);
            fmt.setProperty(QTextFormat::UserProperty, data.type);
            QTextCursor cursor = editor->textCursor();
            cursor.insertImage(fmt);
            editor->setTextCursor(cursor);
        }
    }
}

void InsertService::insertLinkInteractive(QWidget* parent, DocumentEditor* editor)
{
    InsertLinkDialog dlg(parent);
    if (dlg.exec() == QDialog::Accepted)
    {
        const QString safe = sanitizedHref(dlg.url().trimmed(),
            {QStringLiteral("http"),
                QStringLiteral("https"),
                QStringLiteral("ftp"),
                QStringLiteral("mailto")});
        if (safe.isEmpty())
        {
            QMessageBox::warning(parent,
                tr("Invalid URL"),
                tr("Only http, https, ftp and mailto links are supported."));
            return;
        }
        // toHtmlEscaped() does not escape quotes, so do that explicitly to
        // keep the URL from breaking out of the href attribute.
        auto escapeQuotes = [](const QString& in) {
            return QString(in).replace(QLatin1Char('"'), QStringLiteral("&quot;"));
        };
        QTextCursor cursor = editor->textCursor();
        cursor.insertHtml(QStringLiteral("<a href=\"%1\">%2</a>")
                .arg(escapeQuotes(safe.toHtmlEscaped()),
                    escapeQuotes(dlg.displayText().trimmed().toHtmlEscaped())));
        editor->setTextCursor(cursor);
    }
}

void InsertService::insertSymbolInteractive(QWidget* parent, DocumentEditor* editor)
{
    InsertSymbolDialog dlg(parent);
    if (dlg.exec() == QDialog::Accepted)
    {
        QTextCursor cursor = editor->textCursor();
        cursor.insertText(QString(dlg.selectedSymbol()));
        editor->setTextCursor(cursor);
    }
}

void InsertService::insertHorizontalLineInteractive(DocumentEditor* editor)
{
    QTextCursor cursor = editor->textCursor();
    cursor.insertHtml(QStringLiteral("<hr>"));
    editor->setTextCursor(cursor);
}

void InsertService::insertDateInteractive(QWidget* parent, DocumentEditor* editor)
{
    InsertDateDialog dlg(parent);
    if (dlg.exec() == QDialog::Accepted)
    {
        QTextCursor cursor = editor->textCursor();
        cursor.insertText(QDate::currentDate().toString(dlg.dateFormat()));
        editor->setTextCursor(cursor);
    }
}

void InsertService::insertTimeInteractive(QWidget* parent, DocumentEditor* editor)
{
    InsertTimeDialog dlg(parent);
    if (dlg.exec() == QDialog::Accepted)
    {
        QTextCursor cursor = editor->textCursor();
        cursor.insertText(QTime::currentTime().toString(dlg.timeFormat()));
        editor->setTextCursor(cursor);
    }
}

void InsertService::insertVideoInteractive(QWidget* parent, DocumentEditor* editor)
{
    InsertVideoDialog dlg(parent);
    if (dlg.exec() == QDialog::Accepted)
    {
        const QString safe = sanitizedHref(dlg.videoPath().trimmed(),
            {QStringLiteral("http"),
                QStringLiteral("https"),
                QStringLiteral("ftp"),
                QStringLiteral("file")});
        if (safe.isEmpty())
        {
            QMessageBox::warning(parent,
                tr("Invalid URL"),
                tr("Only http, https, ftp and file URLs are supported."));
            return;
        }
        // toHtmlEscaped() does not escape quotes; the URL goes inside an href
        // attribute, so escape it explicitly.
        const QString url =
            QString(safe).toHtmlEscaped().replace(QLatin1Char('"'), QStringLiteral("&quot;"));
        QTextCursor cursor = editor->textCursor();
        cursor.insertHtml(QStringLiteral("<a href=\"%1\">%1</a>").arg(url));
        editor->setTextCursor(cursor);
    }
}

void InsertService::insertHeader(DocumentEditor* editor)
{
    QTextCursor cursor = editor->textCursor();
    cursor.movePosition(QTextCursor::Start);
    cursor.insertHtml(
        QStringLiteral("<div style=\"border-bottom: 2px solid #444; padding-bottom: 6px; "
                       "margin-bottom: 12px; font-size: 10pt; color: #666;\">Header</div>"));
}

void InsertService::insertFooter(DocumentEditor* editor)
{
    QTextCursor cursor = editor->textCursor();
    cursor.movePosition(QTextCursor::End);
    cursor.insertHtml(
        QStringLiteral("<div style=\"border-top: 2px solid #444; padding-top: 6px; "
                       "margin-top: 12px; font-size: 10pt; color: #666;\">Footer</div>"));
}

void InsertService::embedImageInDocument(
    DocumentEditor* editor, const QString& path, qreal width, qreal height)
{
    QImage image(path);
    if (image.isNull())
        return;
    // Key the resource by the full path so two images that share a basename
    // (e.g. different folders) do not overwrite each other's resource, while
    // embedding the same file twice reuses the already-stored image.
    const QString name =
        QStringLiteral("embed_%1")
            .arg(QString::fromLatin1(
                QCryptographicHash::hash(path.toUtf8(), QCryptographicHash::Sha1).toHex()));
    editor->document()->addResource(QTextDocument::ImageResource, QUrl(name), image);
    QTextImageFormat fmt;
    fmt.setName(name);
    if (width > 0)
        fmt.setWidth(width);
    if (height > 0)
        fmt.setHeight(height);
    if (width <= 0 && height <= 0)
    {
        fmt.setWidth(image.width());
        fmt.setHeight(image.height());
    }
    QTextCursor cursor = editor->textCursor();
    cursor.insertImage(fmt);
    editor->setTextCursor(cursor);
}

QString InsertService::sanitizedHref(const QString& url, const QStringList& allowedSchemes)
{
    const QString trimmed = url.trimmed();
    if (trimmed.isEmpty())
        return trimmed;
    const QString scheme = QUrl(trimmed).scheme().toLower();
    if (scheme.isEmpty())
        return trimmed;
    return allowedSchemes.contains(scheme) ? trimmed : QString();
}
