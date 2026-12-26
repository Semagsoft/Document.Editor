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

class GeneralSettings : public QObject
{
    Q_OBJECT

public:
    explicit GeneralSettings(QObject* parent = nullptr);

    void load(QSettings& settings);
    void save(QSettings& settings) const;

    // General options
    int startupMode() const { return m_startupMode; }
    void setStartupMode(int mode);
    bool showStartupDialog() const { return m_showStartupDialog; }
    void setShowStartupDialog(bool show);
    bool checkForUpdatesOnStartup() const { return m_checkForUpdatesOnStartup; }
    void setCheckForUpdatesOnStartup(bool check);

    // Autosave
    bool autosaveEnabled() const { return m_autosaveEnabled; }
    void setAutosaveEnabled(bool enabled);
    int autosaveIntervalMinutes() const { return m_autosaveIntervalMinutes; }
    void setAutosaveIntervalMinutes(int minutes);

signals:
    void settingsChanged();

private:
    static constexpr int kMinAutosaveIntervalMinutes = 1;

    int m_startupMode = 0;
    bool m_showStartupDialog = true;
    bool m_checkForUpdatesOnStartup = true;
    bool m_autosaveEnabled = true;
    int m_autosaveIntervalMinutes = 5;
};
