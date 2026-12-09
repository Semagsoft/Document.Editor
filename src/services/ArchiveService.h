#pragma once

#include <QObject>
#include <QString>
#include <QStringList>

// ArchiveService holds the archive/sound mechanics: detecting archiver/compressor
// tools, probing and extracting archives (with zip-slip / symlink hardening),
// creating archives, and exporting text to sound via espeak/spd-say.
//
// It is a pure logic layer: no UI dialogs. DocumentService owns the QFutureWatcher
// / QMessageBox orchestration and calls these synchronous helpers from worker
// threads.
class ArchiveService : public QObject
{
    Q_OBJECT

public:
    explicit ArchiveService(QObject *parent = nullptr);

    static QString detectArchiver();
    static QString detectCompressor();

    // Synchronous archive probe: returns the archiver tool, a listing of entries,
    // and flags for missing tool / unsafe entries / listing failure.
    struct ImportProbe {
        bool toolMissing = false;
        bool listFailed = false;
        bool unsafe = false;
        QString unsafeEntry;
        QString archiver;
        QStringList listing;
    };
    static ImportProbe probeArchiveImport(const QString &path);

    // Synchronous archive import: extracts into destDir. Returns extractFailed.
    struct ImportOutcome { bool extractFailed = false; };
    static ImportOutcome runArchiveImport(const QString &archiver,
                                          const QString &path,
                                          const QString &destDir);

    // Synchronous archive export: compresses src into path.
    struct ExportResult { bool toolMissing = false; bool success = false; };
    static ExportResult runArchiveExport(const QString &src, const QString &path);

    // Synchronous sound export: renders text to a WAV file via espeak/spd-say.
    struct SoundResult { bool success = false; };
    static SoundResult runSoundExport(const QString &path, const QString &text);

    // Recursively checks a directory tree for symbolic links (zip-slip defense).
    static bool treeContainsSymlinks(const QString &root);
};
