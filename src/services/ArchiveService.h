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
    explicit ArchiveService(QObject* parent = nullptr);

    static QString detectArchiver();
    static QString detectCompressor();

    // Synchronous archive probe: returns the archiver tool, a listing of entries,
    // and flags for missing tool / unsafe entries / listing failure.
    struct ImportProbe
    {
        bool toolMissing = false;
        bool listFailed = false;
        bool unsafe = false;
        QString unsafeEntry;
        QString archiver;
        QStringList listing;
    };
    static ImportProbe probeArchiveImport(const QString& path);

    // Synchronous archive import: extracts into destDir. Returns extractFailed.
    struct ImportOutcome
    {
        bool extractFailed = false;
    };
    static ImportOutcome runArchiveImport(
        const QString& archiver, const QString& path, const QString& destDir);

    // Synchronous archive export: compresses src into path.
    struct ExportResult
    {
        bool toolMissing = false;
        bool success = false;
    };
    static ExportResult runArchiveExport(const QString& src, const QString& path);

    // Synchronous sound export: renders text to a WAV file via espeak/spd-say.
    struct SoundResult
    {
        bool success = false;
    };
    static SoundResult runSoundExport(const QString& path, const QString& text);

    // Recursively checks a directory tree for symbolic links (zip-slip defense).
    static bool treeContainsSymlinks(const QString& root);
};
