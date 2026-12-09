#pragma once

#include <QObject>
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
    explicit ExportService(DocumentManager *docManager,
                           ArchiveService *archiveService,
                           QWidget *parentWidget,
                           QObject *parent = nullptr);
    ~ExportService() override;

    void exportWordpress();
    void exportEmail();
    void exportFtp();
    void exportPdf();
    void exportArchive();
    void exportImage();
    void exportSound();

signals:
    void statusMessage(const QString &message, int timeout);

private:
    DocumentEditor *activeEditor() const;

    void runArchiveExportAsync(const QString &src, const QString &path,
                               QTemporaryDir *tempDir);
    void runSoundExportAsync(const QString &path, const QString &text);

    DocumentManager *m_docManager;
    ArchiveService *m_archiveService;
    QWidget *m_parentWidget;
    // Temporary directories that back exported documents must outlive the
    // async archive job; deleted when the service is destroyed.
    QTemporaryDir *m_exportTempDir = nullptr;
};
