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

class ArchiveService;
class DocumentEditor;
class DocumentManager;
class ExportService;
class InsertService;
class PrintService;
class QWidget;
class QTemporaryDir;

// DocumentService is the document-lifecycle coordinator. It composes
// domain-specific sub-services (InsertService, ExportService, PrintService,
// ArchiveService) and exposes a single public surface for MainWindow and
// DocumentTab. The public API and signals are unchanged so existing consumers
// keep working.
class DocumentService : public QObject
{
    Q_OBJECT

public:
    explicit DocumentService(DocumentManager* docManager, QWidget* parentWidget);
    ~DocumentService() override;

    void newDocument();
    void openDocument(const QString& path = QString());
    void importFtp();
    void importArchive();
    void importImage();
    void revertDocument();

    // Export operations (delegated to ExportService)
    void exportHtml();
    void exportEmail();
    void exportFtp();
    void exportPdf();
    void exportArchive();
    void exportImage();
    void exportSound();

    // Print operations (delegated to PrintService)
    void printDocument();
    void pageSetup();

    // Sub-service accessors (for callers that need direct access, e.g. tests).
    ArchiveService* archiveService() const { return m_archiveService; }
    ExportService* exportService() const { return m_exportService; }
    PrintService* printService() const { return m_printService; }

signals:
    void documentOpened(const QString& path);
    void statusMessage(const QString& message, int timeout);
    // Emitted after a successful revert; receivers can drop per-editor state
    // such as the crash-recovery file for the reverted document.
    void documentReverted(DocumentEditor* editor);

private:
    void runArchiveImportAsync(const QString& path);

    DocumentManager* m_docManager;
    QWidget* m_parentWidget;
    ArchiveService* m_archiveService = nullptr;
    ExportService* m_exportService = nullptr;
    PrintService* m_printService = nullptr;
    // Temporary directories that back opened documents must outlive the
    // editor tabs; deleted when the service is destroyed (application exit).
    QList<QTemporaryDir*> m_archiveTempDirs;
};
