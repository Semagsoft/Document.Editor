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
#include "ArchiveService.h"

#include <QCryptographicHash>
#include <QDir>
#include <QFileInfo>
#include <QProcess>
#include <QStandardPaths>

ArchiveService::ArchiveService(QObject* parent) : QObject(parent) { }

static void waitForProcess(QProcess& proc, int timeoutMs)
{
    if (proc.waitForFinished(timeoutMs))
        return;
    proc.kill();
    proc.waitForFinished(1000);
}

// Tool probing and subprocess execution run on a background thread so the GUI
// thread never blocks on the 2-60s waits.
static bool findTool(const QString& name, const QStringList& args = {})
{
    QProcess proc;
    proc.start(name, args.isEmpty() ? QStringList {QStringLiteral("--version")} : args);
    if (!proc.waitForStarted(2000))
        return false;
    waitForProcess(proc, 3000);
    return proc.exitStatus() == QProcess::NormalExit && proc.exitCode() == 0;
}

// 7-Zip and UnZip do not accept "--version": 7z exits 7 and unzip exits 10,
// so probe with their documented info flags instead.
static QString findArchiver()
{
    if (findTool(QStringLiteral("7z"), {QStringLiteral("i")}))
        return QStringLiteral("7z");
    if (findTool(QStringLiteral("unzip"), {QStringLiteral("-v")}))
        return QStringLiteral("unzip");
    return {};
}

static QString findCompressor()
{
    if (findTool(QStringLiteral("7z"), {QStringLiteral("i")}))
        return QStringLiteral("7z");
    if (findTool(QStringLiteral("zip"), {QStringLiteral("--version")}))
        return QStringLiteral("zip");
    return {};
}

QString ArchiveService::detectArchiver()
{
    return findArchiver();
}

QString ArchiveService::detectCompressor()
{
    return findCompressor();
}

// Recursively checks a directory tree for symbolic links. Archives that
// smuggle in symlinks pointing outside the extraction directory would let
// extracted "documents" escape to anything readable on the filesystem.
bool ArchiveService::treeContainsSymlinks(const QString& root)
{
    QDir dir(root);
    const QFileInfoList entries =
        dir.entryInfoList(QDir::Files | QDir::Dirs | QDir::NoDotAndDotDot | QDir::Hidden);
    for (const QFileInfo& fi : entries)
    {
        if (fi.isSymLink())
            return true;
        if (fi.isDir() && treeContainsSymlinks(fi.absoluteFilePath()))
            return true;
    }
    return false;
}

static QStringList listArchiveContents(
    const QString& archiver, const QString& path, bool* symlinkFound = nullptr)
{
    QStringList names;
    if (symlinkFound)
        *symlinkFound = false;
    QProcess proc;
    if (archiver == QStringLiteral("7z"))
        proc.start(QStringLiteral("7z"), {QStringLiteral("l"), QStringLiteral("-slt"), path});
    else
        proc.start(QStringLiteral("unzip"), {QStringLiteral("-Z1"), path});
    if (!proc.waitForStarted(2000))
        return names;
    waitForProcess(proc, 15000);
    if (proc.exitStatus() != QProcess::NormalExit || proc.exitCode() != 0)
        return names;
    const QStringList lines =
        QString::fromUtf8(proc.readAllStandardOutput()).split(QLatin1Char('\n'));
    if (archiver == QStringLiteral("7z"))
    {
        for (const QString& line : lines)
        {
            if (line.startsWith(QLatin1String("Path = ")))
                names << line.mid(7).trimmed();
            // 7z -slt marks symlink entries with an 'l' in the attributes
            // (e.g. "Attributes = l") or a "Symbolic Link = target" line.
            else if (line.startsWith(QLatin1String("Attributes = ")))
            {
                const QString attrs = line.mid(13).trimmed();
                if (symlinkFound && attrs.contains(QLatin1Char('l'), Qt::CaseInsensitive))
                    *symlinkFound = true;
            }
            else if (line.startsWith(QLatin1String("Symbolic Link")))
            {
                if (symlinkFound)
                    *symlinkFound = true;
            }
        }
    }
    else
    {
        names = lines;
    }
    names.removeAll(QString());
    return names;
}

ArchiveService::ImportProbe ArchiveService::probeArchiveImport(const QString& path)
{
    ImportProbe probe;
    const QString archiver = findArchiver();
    if (archiver.isEmpty())
    {
        probe.toolMissing = true;
        return probe;
    }
    probe.archiver = archiver;
    // Reject archives with entries that escape the extraction directory
    // (zip-slip) or that contain symbolic links. 7z does not sanitize either,
    // so validate before extracting; the post-extraction tree walk double-checks.
    bool symlinkFound = false;
    const QStringList listing = listArchiveContents(archiver, path, &symlinkFound);
    if (listing.isEmpty())
    {
        probe.listFailed = true;
        return probe;
    }
    if (symlinkFound)
    {
        probe.unsafe = true;
        probe.unsafeEntry = QStringLiteral("<symbolic link entry>");
        return probe;
    }
    for (const QString& entry : listing)
    {
        const QString clean = QDir::cleanPath(entry);
        if (QDir::isAbsolutePath(clean) || clean == QStringLiteral("..") ||
            clean.startsWith(QStringLiteral("../")))
        {
            probe.unsafe = true;
            probe.unsafeEntry = entry;
            return probe;
        }
    }
    probe.listing = listing;
    return probe;
}

ArchiveService::ImportOutcome ArchiveService::runArchiveImport(
    const QString& archiver, const QString& path, const QString& destDir)
{
    ImportOutcome outcome;
    QProcess proc;
    proc.setWorkingDirectory(destDir);
    if (archiver == QStringLiteral("7z"))
        proc.start(QStringLiteral("7z"), {QStringLiteral("x"), path, QStringLiteral("-y")});
    else
        proc.start(QStringLiteral("unzip"), {path});
    waitForProcess(proc, 30000);
    outcome.extractFailed = proc.exitStatus() != QProcess::NormalExit || proc.exitCode() != 0;
    return outcome;
}

ArchiveService::ExportResult ArchiveService::runArchiveExport(
    const QString& src, const QString& path)
{
    ExportResult res;
    const QString compressor = findCompressor();
    if (compressor.isEmpty())
    {
        res.toolMissing = true;
        return res;
    }
    QProcess proc;
    proc.setWorkingDirectory(QFileInfo(src).absolutePath());
    if (compressor == QStringLiteral("7z"))
        proc.start(QStringLiteral("7z"), {QStringLiteral("a"), path, QFileInfo(src).fileName()});
    else
        proc.start(QStringLiteral("zip"), {path, QFileInfo(src).fileName()});
    waitForProcess(proc, 30000);
    res.success = proc.exitStatus() == QProcess::NormalExit && proc.exitCode() == 0;
    return res;
}

ArchiveService::SoundResult ArchiveService::runSoundExport(const QString& path, const QString& text)
{
    if (findTool(QStringLiteral("espeak"), {QStringLiteral("--version")}))
    {
        QProcess proc;
        proc.start(QStringLiteral("espeak"), {QStringLiteral("-w"), path, text});
        waitForProcess(proc, 60000);
        if (proc.exitStatus() == QProcess::NormalExit && proc.exitCode() == 0)
            return {true};
    }
    if (findTool(QStringLiteral("spd-say"), {QStringLiteral("--version")}))
    {
        QProcess proc;
        proc.start(
            QStringLiteral("spd-say"), {QStringLiteral("-w"), path, QStringLiteral("-o"), text});
        waitForProcess(proc, 60000);
        if (proc.exitStatus() == QProcess::NormalExit && proc.exitCode() == 0)
            return {true};
    }
    return {false};
}
