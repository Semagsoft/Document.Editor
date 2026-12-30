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
#include "services/DocumentService.h"

#include "ArchiveService.h"
#include "ExportService.h"
#include "InsertService.h"
#include "PrintService.h"
#include "converters/FtpClient.h"
#include "editor/DocumentEditor.h"
#include "editor/DocumentManager.h"

#include <QFileDialog>
#include <QFutureWatcher>
#include <QInputDialog>
#include <QLineEdit>
#include <QMessageBox>
#include <QStandardPaths>
#include <QTemporaryDir>

#include <QtConcurrent>

DocumentService::~DocumentService()
{
    qDeleteAll(m_archiveTempDirs);
}

DocumentService::DocumentService(DocumentManager* docManager, QWidget* parentWidget)
    : QObject(parentWidget), m_docManager(docManager), m_parentWidget(parentWidget)
{
    m_archiveService = new ArchiveService(this);
    m_exportService = new ExportService(docManager, m_archiveService, parentWidget, this);
    m_printService = new PrintService(this);

    // Forward status messages from the export service to our own signal.
    connect(m_exportService, &ExportService::statusMessage, this, &DocumentService::statusMessage);
}

void DocumentService::newDocument()
{
    m_docManager->createDocument();
    emit documentOpened(QString());
}

void DocumentService::openDocument(const QString& path)
{
    QString filePath = path;
    if (filePath.isEmpty())
    {
        filePath = QFileDialog::getOpenFileName(m_parentWidget,
            tr("Open Document"),
            QString(),
            tr("XAML Document (*.xaml *.dexml);;"
               "Word Document (*.docx);;"
               "OpenDocument Text (*.odt);;"
               "HTML Document (*.html *.htm);;"
               "Rich Text Format (*.rtf);;"
               "Text File (*.txt);;"
               "All Files (*)"));
    }
    if (filePath.isEmpty())
        return;

    if (m_docManager->openDocument(filePath))
    {
        if (DocumentEditor* e = m_docManager->activeEditor(); e && e->isReadOnlyFile())
            emit statusMessage(tr("Opened read-only — save with File > Save As"), 5000);
        emit documentOpened(filePath);
    }
}

void DocumentService::importFtp()
{
    bool ok = false;
    QString url = QInputDialog::getText(m_parentWidget,
        tr("FTP Import"),
        tr("Remote URL:"),
        QLineEdit::Normal,
        QStringLiteral("ftp://"),
        &ok);
    if (!ok || url.isEmpty())
        return;
    // ftps:// uses TLS; only plaintext ftp:// needs the encryption warning.
    const bool useSsl = url.startsWith(QLatin1String("ftps://"), Qt::CaseInsensitive);
    QString localPath = QFileDialog::getSaveFileName(m_parentWidget,
        tr("Save As"),
        QStandardPaths::writableLocation(QStandardPaths::DocumentsLocation),
        tr("All Files (*)"));
    if (localPath.isEmpty())
        return;
    if (!useSsl)
    {
        const auto btn = QMessageBox::question(m_parentWidget,
            tr("FTP Import"),
            tr("FTP transfers are not encrypted.\n"
               "Your credentials and the document will be sent in plain text.\n\n"
               "Continue?"),
            QMessageBox::Yes | QMessageBox::No,
            QMessageBox::No);
        if (btn != QMessageBox::Yes)
            return;
    }
    auto* ftp = new FtpClient(this);
    // FTPS is used with user-configured servers that may present self-signed
    // certificates; accept them so the feature works out of the box.
    ftp->setAllowSelfSignedCertificates(true);
    connect(ftp, &FtpClient::downloadCompleted, ftp, [this, ftp, localPath]() {
        openDocument(localPath);
        ftp->deleteLater();
    });
    connect(ftp, &FtpClient::transferFailed, ftp, [this, ftp](const QString& err) {
        QMessageBox::warning(m_parentWidget,
            tr("FTP Error"),
            err.toHtmlEscaped().replace(QLatin1Char('\n'), QStringLiteral("<br>")));
        ftp->deleteLater();
    });
    ftp->download(url, localPath);
}

void DocumentService::importArchive()
{
    QString path = QFileDialog::getOpenFileName(m_parentWidget,
        tr("Import Archive"),
        QString(),
        tr("Archives (*.zip *.tar.gz *.tar);;All Files (*)"));
    if (path.isEmpty())
        return;
    runArchiveImportAsync(path);
}

void DocumentService::runArchiveImportAsync(const QString& path)
{
    emit statusMessage(tr("Reading archive..."), 5000);
    auto* probeWatcher = new QFutureWatcher<ArchiveService::ImportProbe>(this);
    connect(probeWatcher,
        &QFutureWatcher<ArchiveService::ImportProbe>::finished,
        this,
        [this, probeWatcher, path]() {
            const ArchiveService::ImportProbe probe = probeWatcher->result();
            probeWatcher->deleteLater();
            if (probe.toolMissing)
            {
                QMessageBox::warning(m_parentWidget,
                    tr("Archive Import"),
                    tr("No archive tool found.\n\n"
                       "Install 7-Zip (7z) or unzip:\n"
                       "  sudo apt install 7zip unzip   (Debian/Ubuntu)\n"
                       "  sudo dnf install 7zip unzip   (Fedora)\n"
                       "  brew install 7zip unzip        (macOS)"));
                return;
            }
            if (probe.unsafe)
            {
                QMessageBox::warning(m_parentWidget,
                    tr("Archive Import"),
                    tr("Archive contains unsafe path entries and was not extracted:\n%1")
                        .arg(probe.unsafeEntry));
                return;
            }
            if (probe.listFailed)
            {
                QMessageBox::warning(m_parentWidget,
                    tr("Archive Import"),
                    tr("Could not read the archive contents."));
                return;
            }

            // Extract into a tracked temp dir. The dir must outlive the opened
            // documents (reversion re-reads the file), so ownership goes to
            // m_archiveTempDirs and is released at application exit.
            auto* tempDir = new QTemporaryDir();
            if (!tempDir->isValid())
            {
                delete tempDir;
                QMessageBox::warning(m_parentWidget,
                    tr("Archive Import"),
                    tr("Could not create a temporary directory."));
                return;
            }
            m_archiveTempDirs.append(tempDir);
            auto releaseTempDir = [this](QTemporaryDir* dir) {
                m_archiveTempDirs.removeAll(dir);
                delete dir;
            };
            emit statusMessage(tr("Extracting archive..."), 5000);
            auto* extractWatcher = new QFutureWatcher<ArchiveService::ImportOutcome>(this);
            connect(extractWatcher,
                &QFutureWatcher<ArchiveService::ImportOutcome>::finished,
                this,
                [this, extractWatcher, probe, tempDir, releaseTempDir]() {
                    const ArchiveService::ImportOutcome outcome = extractWatcher->result();
                    extractWatcher->deleteLater();
                    if (outcome.extractFailed || !tempDir)
                    {
                        releaseTempDir(tempDir);
                        QMessageBox::warning(
                            m_parentWidget, tr("Archive Import"), tr("Failed to extract archive."));
                        return;
                    }
                    // Post-extraction check: 7z/unzip listings can miss symlink or
                    // hardlink entries; nothing under this dir may be a link.
                    if (ArchiveService::treeContainsSymlinks(tempDir->path()))
                    {
                        releaseTempDir(tempDir);
                        QMessageBox::warning(m_parentWidget,
                            tr("Archive Import"),
                            tr("Archive contains symbolic links and was not imported."));
                        return;
                    }
                    QDir dir(tempDir->path());
                    const QStringList filters = {QStringLiteral("*.xaml"),
                        QStringLiteral("*.html"),
                        QStringLiteral("*.htm"),
                        QStringLiteral("*.rtf"),
                        QStringLiteral("*.txt"),
                        QStringLiteral("*.docx"),
                        QStringLiteral("*.odt")};
                    const QStringList files = dir.entryList(filters, QDir::Files, QDir::Name);
                    if (files.isEmpty())
                    {
                        releaseTempDir(tempDir);
                        QMessageBox::information(m_parentWidget,
                            tr("Archive Import"),
                            tr("No supported documents found in the archive."));
                        return;
                    }
                    for (const QString& f : files)
                        openDocument(dir.absoluteFilePath(f));
                    // Intentionally not released: the opened documents revert to this
                    // path. Freed in ~DocumentService().
                });
            extractWatcher->setFuture(QtConcurrent::run([probe, path, dest = tempDir->path()]() {
                return ArchiveService::runArchiveImport(probe.archiver, path, dest);
            }));
        });
    probeWatcher->setFuture(
        QtConcurrent::run([path]() { return ArchiveService::probeArchiveImport(path); }));
}

void DocumentService::importImage()
{
    DocumentEditor* editor = m_docManager->activeEditor();
    if (!editor)
        return;
    QString path = QFileDialog::getOpenFileName(m_parentWidget,
        tr("Insert Image"),
        QString(),
        tr("Images (*.png *.jpg *.jpeg *.gif *.bmp *.svg)"));
    if (!path.isEmpty())
        InsertService::embedImageInDocument(editor, path);
}

void DocumentService::revertDocument()
{
    DocumentEditor* e = m_docManager->activeEditor();
    if (!e || e->documentName().isEmpty())
        return;
    if (e->isModified())
    {
        auto btn = QMessageBox::question(m_parentWidget,
            tr("Revert"),
            tr("Revert to the last saved version?\nAll changes will be lost."),
            QMessageBox::Yes | QMessageBox::No);
        if (btn != QMessageBox::Yes)
            return;
    }
    QString errorDetail;
    if (!e->loadFromFile(e->documentName(), &errorDetail))
    {
        QString detail = errorDetail.isEmpty() ? tr("Unknown error.") : errorDetail;
        QMessageBox::warning(m_parentWidget,
            tr("Error"),
            tr("Could not revert file:\n%1\n\n%2").arg(e->documentName(), detail));
        return;
    }
    emit documentReverted(e);
}

// ---------------------------------------------------------------------------
// Export forwarding (delegated to ExportService)
// ---------------------------------------------------------------------------

void DocumentService::exportHtml()
{
    m_exportService->exportHtml();
}
void DocumentService::exportEmail()
{
    m_exportService->exportEmail();
}
void DocumentService::exportFtp()
{
    m_exportService->exportFtp();
}
void DocumentService::exportPdf()
{
    m_exportService->exportPdf();
}
void DocumentService::exportArchive()
{
    m_exportService->exportArchive();
}
void DocumentService::exportImage()
{
    m_exportService->exportImage();
}
void DocumentService::exportSound()
{
    m_exportService->exportSound();
}

// ---------------------------------------------------------------------------
// Print forwarding (delegated to PrintService)
// ---------------------------------------------------------------------------

void DocumentService::printDocument()
{
    m_printService->printDocument(m_docManager->activeEditor(), m_parentWidget);
}

void DocumentService::pageSetup()
{
    m_printService->pageSetup(m_docManager->activeEditor(), m_parentWidget);
}
