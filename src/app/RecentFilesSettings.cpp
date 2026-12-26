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
#include "RecentFilesSettings.h"

RecentFilesSettings::RecentFilesSettings(QSettings* settings, QObject* parent)
    : QObject(parent), m_settings(settings)
{ }

void RecentFilesSettings::load()
{
    m_settings->beginGroup(QStringLiteral("Options"));
    m_recentFiles = m_settings->value(QStringLiteral("RecentFiles"), QStringList()).toStringList();
    m_showRecentDocuments = m_settings->value(QStringLiteral("ShowRecentDocuments"), true).toBool();
    m_settings->endGroup();
}

void RecentFilesSettings::save() const
{
    m_settings->beginGroup(QStringLiteral("Options"));
    m_settings->setValue(QStringLiteral("RecentFiles"), m_recentFiles);
    m_settings->setValue(QStringLiteral("ShowRecentDocuments"), m_showRecentDocuments);
    m_settings->endGroup();
}

void RecentFilesSettings::persist()
{
    m_settings->beginGroup(QStringLiteral("Options"));
    m_settings->setValue(QStringLiteral("RecentFiles"), m_recentFiles);
    m_settings->sync();
    m_settings->endGroup();
}

void RecentFilesSettings::setRecentFiles(const QStringList& files)
{
    m_recentFiles = files;
    persist();
    emit recentFilesChanged();
}

void RecentFilesSettings::addRecentFile(const QString& file)
{
    m_recentFiles.removeAll(file);
    m_recentFiles.prepend(file);
    while (m_recentFiles.size() > kMaxRecentFiles)
        m_recentFiles.removeLast();
    persist();
    emit recentFilesChanged();
}

void RecentFilesSettings::clearRecentFiles()
{
    m_recentFiles.clear();
    persist();
    emit recentFilesChanged();
}

void RecentFilesSettings::setShowRecentDocuments(bool show)
{
    m_showRecentDocuments = show;
    emit settingsChanged();
}
