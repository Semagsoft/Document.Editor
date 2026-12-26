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
#include <QSettings>
#include <QStringList>

class RecentFilesSettings : public QObject
{
    Q_OBJECT

public:
    explicit RecentFilesSettings(QSettings* settings, QObject* parent = nullptr);

    void load();
    void save() const;

    // Recent files
    static constexpr int kMaxRecentFiles = 10;

    QStringList recentFiles() const { return m_recentFiles; }
    void setRecentFiles(const QStringList& files);
    void addRecentFile(const QString& file);
    void clearRecentFiles();
    bool showRecentDocuments() const { return m_showRecentDocuments; }
    void setShowRecentDocuments(bool show);

signals:
    void settingsChanged();
    void recentFilesChanged();

private:
    void persist();

    QSettings* m_settings;
    QStringList m_recentFiles;
    bool m_showRecentDocuments = true;
};
