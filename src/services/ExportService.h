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
#include <QPixmap>
#include <QString>

class ArchiveService;
class DocumentEditor;
class DocumentManager;
class QWidget;
class QTemporaryDir;

// ExportService holds all "export the active document somewhere" operations:
// WordPress (HTML), email (.eml), FTP, PDF, archive (ZIP), image, and sound.
class ExportService : public QObject
{
    Q_OBJECT

public:
    explicit ExportService(DocumentManager* docManager,
        ArchiveService* archiveService,
        QWidget* parentWidget,
        QObject* parent = nullptr);
    ~ExportService() override;

    void exportHtml();
    void exportEmail();
    void exportFtp();
    void exportPdf();
    void exportArchive();
    void exportImage();
    void exportSound();

    // Renders every page of the editor's document stacked vertically into a
    // single pixmap. Returns a null pixmap if there is no editor or the
    // pixmap cannot be allocated. Static and dialog-free so tests can
    // exercise the real rendering path headlessly.
    static QPixmap renderDocumentImage(DocumentEditor* editor);

signals:
    void statusMessage(const QString& message, int timeout);

private:
    DocumentEditor* activeEditor() const;

    void runArchiveExportAsync(const QString& src, const QString& path, QTemporaryDir* tempDir);
    void runSoundExportAsync(const QString& path, const QString& text);

    DocumentManager* m_docManager;
    ArchiveService* m_archiveService;
    QWidget* m_parentWidget;
    // Temporary directories that back exported documents must outlive the
    // async archive job; deleted when the service is destroyed.
    QTemporaryDir* m_exportTempDir = nullptr;
};
