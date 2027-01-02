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
#include "ExportService.h"

#include "ArchiveService.h"
#include "converters/FtpClient.h"
#include "editor/DocumentEditor.h"
#include "editor/DocumentManager.h"

#include <QFile>
#include <QFileDialog>
#include <QFileInfo>
#include <QImage>
#include <QInputDialog>
#include <QLineEdit>
#include <QMessageBox>
#include <QPainter>
#include <QPrintDialog>
#include <QPrinter>
#include <QStandardPaths>
#include <QTemporaryDir>
#include <QTextFrame>
#include <QTextStream>
#include <QUrl>
#include <QUuid>

#include <QtConcurrent>

ExportService::ExportService(DocumentManager* docManager,
    ArchiveService* archiveService,
    QWidget* parentWidget,
    QObject* parent)
    : QObject(parent),
      m_docManager(docManager),
      m_archiveService(archiveService),
      m_parentWidget(parentWidget)
{ }

ExportService::~ExportService()
{
    delete m_exportTempDir;
}

DocumentEditor* ExportService::activeEditor() const
{
    return m_docManager ? m_docManager->activeEditor() : nullptr;
}

void ExportService::exportHtml()
{
    DocumentEditor* editor = activeEditor();
    if (!editor)
        return;
    QString path = QFileDialog::getSaveFileName(
        m_parentWidget, tr("Export as HTML"), QString(), tr("HTML (*.html)"));
    if (path.isEmpty())
        return;
    if (editor->saveToFile(path, false))
        emit statusMessage(tr("Exported as HTML"), 5000);
    else
        QMessageBox::warning(m_parentWidget, tr("Export Error"), tr("Could not save HTML file."));
}

void ExportService::exportEmail()
{
    DocumentEditor* editor = activeEditor();
    if (!editor)
        return;
    QString path = QFileDialog::getSaveFileName(
        m_parentWidget, tr("Export to Email"), QString(), tr("EML (*.eml)"));
    if (path.isEmpty())
        return;
    QFile file(path);
    if (!file.open(QIODevice::WriteOnly | QIODevice::Text))
    {
        QMessageBox::warning(m_parentWidget, tr("Export Error"), tr("Could not write file."));
        return;
    }
    bool ok = false;
    const QString from = QInputDialog::getText(
        m_parentWidget, tr("Export to Email"), tr("From:"), QLineEdit::Normal, QString(), &ok);
    if (!ok)
        return;
    const QString to = QInputDialog::getText(
        m_parentWidget, tr("Export to Email"), tr("To:"), QLineEdit::Normal, QString(), &ok);
    if (!ok)
        return;
    const QString subject = QInputDialog::getText(m_parentWidget,
        tr("Export to Email"),
        tr("Subject:"),
        QLineEdit::Normal,
        QStringLiteral("Document"),
        &ok);
    if (!ok)
        return;
    // Strip newlines from header values to prevent header injection.
    auto sanitizeHeader = [](const QString& value) {
        QString result = value;
        result.replace(QLatin1Char('\n'), QLatin1Char(' '));
        result.replace(QLatin1Char('\r'), QLatin1Char(' '));
        return result;
    };
    QTextStream out(&file);
    out << QStringLiteral("From: %1\n").arg(sanitizeHeader(from));
    out << QStringLiteral("To: %1\n").arg(sanitizeHeader(to));
    out << QStringLiteral("Subject: %1\n").arg(sanitizeHeader(subject));
    out << QStringLiteral("MIME-Version: 1.0\n");
    out << QStringLiteral("Content-Type: text/html; charset=utf-8\n\n");
    editor->stripPageBreakPadding();
    out << editor->toHtml();
    editor->applyPageBreakPadding();
    file.close();
    emit statusMessage(tr("Email exported as .eml"), 3000);
}

void ExportService::exportFtp()
{
    DocumentEditor* editor = activeEditor();
    if (!editor)
        return;
    QString localPath = editor->documentName();
    if (localPath.isEmpty())
    {
        QMessageBox::information(
            m_parentWidget, tr("FTP Export"), tr("Save the document locally first."));
        return;
    }
    bool ok = false;
    QString url = QInputDialog::getText(m_parentWidget,
        tr("FTP Export"),
        tr("Remote URL:"),
        QLineEdit::Normal,
        QStringLiteral("ftp://") + QFileInfo(localPath).fileName(),
        &ok);
    if (!ok || url.isEmpty())
        return;
    // ftps:// uses TLS; only plaintext ftp:// needs the encryption warning.
    const bool useSsl = url.startsWith(QLatin1String("ftps://"), Qt::CaseInsensitive);
    if (!useSsl)
    {
        const auto btn = QMessageBox::question(m_parentWidget,
            tr("FTP Export"),
            tr("FTP transfers are not encrypted.\n"
               "Your credentials and the document will be sent in plain text.\n\n"
               "Continue?"),
            QMessageBox::Yes | QMessageBox::No,
            QMessageBox::No);
        if (btn != QMessageBox::Yes)
            return;
    }
    // FTP client is parented to this so it is cleaned up with the service.
    auto* ftp = new FtpClient(this);
    // FTPS is used with user-configured servers that may present self-signed
    // certificates; accept them so the feature works out of the box.
    ftp->setAllowSelfSignedCertificates(true);
    connect(ftp, &FtpClient::uploadCompleted, ftp, [this, ftp]() {
        emit statusMessage(tr("FTP upload complete"), 3000);
        ftp->deleteLater();
    });
    connect(ftp, &FtpClient::transferFailed, ftp, [this, ftp](const QString& err) {
        QMessageBox::warning(m_parentWidget,
            tr("FTP Error"),
            err.toHtmlEscaped().replace(QLatin1Char('\n'), QStringLiteral("<br>")));
        ftp->deleteLater();
    });
    ftp->upload(localPath, url);
}

void ExportService::exportPdf()
{
    DocumentEditor* editor = activeEditor();
    if (!editor)
        return;
    QString path = QFileDialog::getSaveFileName(
        m_parentWidget, tr("Export as PDF"), QString(), tr("PDF (*.pdf)"));
    if (path.isEmpty())
        return;
    QPrinter printer(QPrinter::HighResolution);
    printer.setOutputFormat(QPrinter::PdfFormat);
    printer.setOutputFileName(path);

    // printDocument() sets the printer page layout per page (sections may
    // have differing sizes/orientations), matching the editor pagination.
    // Per-page printing keeps the PDF pagination identical to the editor's
    // (QTextDocument::print() repaginates in printer units and disagrees).
    editor->printDocument(&printer);
    emit statusMessage(tr("Saved as PDF"), 3000);
}

void ExportService::exportArchive()
{
    DocumentEditor* editor = activeEditor();
    if (!editor)
        return;
    QString path = QFileDialog::getSaveFileName(
        m_parentWidget, tr("Export to Archive"), QString(), tr("ZIP Archive (*.zip)"));
    if (path.isEmpty())
        return;
    if (!path.endsWith(QStringLiteral(".zip"), Qt::CaseInsensitive))
        path += QStringLiteral(".zip");
    QString src = editor->documentName();
    m_exportTempDir = nullptr;
    if (src.isEmpty())
    {
        // Materialize the unsaved document to a temp file owned by m_exportTempDir.
        m_exportTempDir = new QTemporaryDir();
        if (!m_exportTempDir->isValid())
        {
            delete m_exportTempDir;
            m_exportTempDir = nullptr;
            QMessageBox::warning(m_parentWidget,
                tr("Archive Export"),
                tr("Could not create a temporary directory."));
            return;
        }
        QString tmpFile = m_exportTempDir->path() + QStringLiteral("/document.xaml");
        if (!editor->saveToFile(tmpFile, false))
        {
            delete m_exportTempDir;
            m_exportTempDir = nullptr;
            QMessageBox::warning(m_parentWidget,
                tr("Archive Export"),
                tr("Could not write the temporary document."));
            return;
        }
        src = tmpFile;
    }
    runArchiveExportAsync(src, path, m_exportTempDir);
}

void ExportService::runArchiveExportAsync(
    const QString& src, const QString& path, QTemporaryDir* tempDir)
{
    emit statusMessage(tr("Creating archive..."), 5000);
    auto* watcher = new QFutureWatcher<ArchiveService::ExportResult>(this);
    connect(watcher,
        &QFutureWatcher<ArchiveService::ExportResult>::finished,
        this,
        [this, watcher, tempDir]() {
            const ArchiveService::ExportResult res = watcher->result();
            watcher->deleteLater();
            if (tempDir == m_exportTempDir && m_exportTempDir)
            {
                delete m_exportTempDir;
                m_exportTempDir = nullptr;
            }
            if (res.toolMissing)
            {
                QMessageBox::warning(m_parentWidget,
                    tr("Archive Export"),
                    tr("No archive tool found.\n\n"
                       "Install 7-Zip (7z) or zip:\n"
                       "  sudo apt install 7zip zip   (Debian/Ubuntu)\n"
                       "  sudo dnf install 7zip zip   (Fedora)\n"
                       "  brew install 7zip zip        (macOS)"));
                return;
            }
            if (res.success)
                emit statusMessage(tr("Archive saved"), 3000);
            else
                QMessageBox::warning(
                    m_parentWidget, tr("Archive Export"), tr("Failed to create archive."));
        });
    watcher->setFuture(
        QtConcurrent::run([src, path]() { return ArchiveService::runArchiveExport(src, path); }));
}

QPixmap ExportService::renderDocumentImage(DocumentEditor* editor)
{
    if (!editor)
        return QPixmap();

    QTextDocument* doc = editor->document();
    // Use the editor's tracked page size, not QTextDocument::pageSize():
    // QTextEdit rewrites the latter on layout (height becomes -1 in
    // WidgetWidth wrap mode), which would allocate a null pixmap.
    // Fall back to Letter (8.5"x11" at 96 DPI) per dimension if invalid.
    int pageW = qRound(editor->pageWidth());
    int pageH = qRound(editor->pageHeight());
    if (pageW <= 0)
        pageW = 816;
    if (pageH <= 0)
        pageH = 1056;

    // QTextEdit rewrites the document page size (height -1), so
    // QTextDocument::pageCount() is always 1 here; the editor's computed
    // pagination is authoritative.
    int pageCount = editor->pageCount();
    if (pageCount < 1)
        pageCount = 1;

    // Variable per-section page sizes: the pixmap spans the widest sheet
    // and the full stacked height from the computed page geometries.
    const auto geos = editor->pagesGeometry();
    const qreal zoom = editor->zoomLevel() > 0 ? editor->zoomLevel() : 1.0;
    int totalH = pageH * pageCount;
    if (!geos.isEmpty())
    {
        int maxW = 0;
        for (const PageGeometry& g : geos)
            maxW = qMax(maxW, qRound(g.size.width()));
        if (maxW > 0)
            pageW = maxW;
        // Layout positions include per-page padding/gaps, so the painted
        // height is last page top (logical) + its height.
        if (!geos.isEmpty())
            totalH = qRound(geos.last().top / zoom + geos.last().size.height());
    }

    // Render every page stacked vertically so multi-page documents export
    // completely (drawContents only paints page one when the pixmap is
    // single-page sized).
    QPixmap pixmap(pageW, totalH);
    if (pixmap.isNull())
        return pixmap;
    pixmap.fill(Qt::white);
    (void)zoom;

    QPainter painter(&pixmap);
    for (const PageGeometry& g : geos)
    {
        const auto eff = editor->sections();
        if (g.sectionIndex < 0 || g.sectionIndex >= eff.size())
            continue;
        const PageSection& sec = eff.at(g.sectionIndex);
        const QRectF sheetRect(0, g.top / zoom, g.size.width(), g.size.height());
        if (!sec.backgroundImage.isEmpty())
        {
            const QImage img = QImage::fromData(sec.backgroundImage);
            if (!img.isNull())
                painter.drawImage(sheetRect, img);
            else if (sec.background.isValid())
                painter.fillRect(sheetRect, sec.background);
        }
        else if (sec.background.isValid())
        {
            painter.fillRect(sheetRect, sec.background);
        }
    }
    const QMarginsF margins = editor->pageMargins();
    const QTextFrameFormat frameFmt = doc->rootFrame()->frameFormat();
    painter.translate(margins.left() - frameFmt.leftMargin(), margins.top() - frameFmt.topMargin());
    doc->drawContents(&painter);
    painter.end();

    return pixmap;
}

void ExportService::exportImage()
{
    DocumentEditor* editor = activeEditor();
    if (!editor)
        return;
    QString path = QFileDialog::getSaveFileName(
        m_parentWidget, tr("Export as Image"), QString(), tr("PNG (*.png)"));
    if (path.isEmpty())
        return;

    const int pageCount = qMax(1, editor->pageCount());
    const QPixmap pixmap = renderDocumentImage(editor);
    if (pixmap.isNull() || !pixmap.save(path))
        QMessageBox::warning(m_parentWidget, tr("Export Error"), tr("Could not save image."));
    else
        emit statusMessage(tr("Exported %1 page(s) as image").arg(pageCount), 3000);
}

void ExportService::exportSound()
{
    DocumentEditor* editor = activeEditor();
    if (!editor)
        return;
    QString path = QFileDialog::getSaveFileName(
        m_parentWidget, tr("Export to Sound"), QString(), tr("WAV (*.wav)"));
    if (path.isEmpty())
        return;
    QString text = editor->toPlainText().left(2000);
    if (text.isEmpty())
    {
        QMessageBox::information(
            m_parentWidget, tr("Export to Sound"), tr("No text content to export."));
        return;
    }
    runSoundExportAsync(path, text);
}

void ExportService::runSoundExportAsync(const QString& path, const QString& text)
{
    emit statusMessage(tr("Exporting to sound..."), 5000);
    auto* watcher = new QFutureWatcher<ArchiveService::SoundResult>(this);
    connect(
        watcher, &QFutureWatcher<ArchiveService::SoundResult>::finished, this, [this, watcher]() {
            const ArchiveService::SoundResult res = watcher->result();
            watcher->deleteLater();
            if (res.success)
            {
                emit statusMessage(tr("Sound exported as WAV"), 3000);
                return;
            }
            QMessageBox::warning(m_parentWidget,
                tr("Export to Sound"),
                tr("No speech synthesis engine found.\n\n"
                   "Install espeak or speech-dispatcher:\n"
                   "  sudo apt install espeak          (Debian/Ubuntu)\n"
                   "  sudo dnf install espeak          (Fedora)\n"
                   "  brew install espeak              (macOS)"));
        });
    watcher->setFuture(
        QtConcurrent::run([path, text]() { return ArchiveService::runSoundExport(path, text); }));
}
