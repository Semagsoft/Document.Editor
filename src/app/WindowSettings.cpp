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
#include "WindowSettings.h"

WindowSettings::WindowSettings(QObject* parent) : QObject(parent) { }

void WindowSettings::load(QSettings& settings)
{
    settings.beginGroup(QStringLiteral("MainWindow"));
    m_windowGeometry =
        settings.value(QStringLiteral("Geometry"), QRect(100, 100, 1024, 720)).toRect();
    m_windowMaximized = settings.value(QStringLiteral("Maximized"), false).toBool();
    m_showRuler = settings.value(QStringLiteral("ShowRuler"), true).toBool();
    m_showStatusBar = settings.value(QStringLiteral("ShowStatusBar"), true).toBool();
    m_mainWindowState = settings.value(QStringLiteral("MainWindowState")).toByteArray();
    settings.endGroup();
}

void WindowSettings::save(QSettings& settings) const
{
    settings.beginGroup(QStringLiteral("MainWindow"));
    settings.setValue(QStringLiteral("Geometry"), m_windowGeometry);
    settings.setValue(QStringLiteral("Maximized"), m_windowMaximized);
    settings.setValue(QStringLiteral("ShowRuler"), m_showRuler);
    settings.setValue(QStringLiteral("ShowStatusBar"), m_showStatusBar);
    settings.setValue(QStringLiteral("MainWindowState"), m_mainWindowState);
    settings.endGroup();
}

void WindowSettings::setWindowGeometry(const QRect& rect)
{
    m_windowGeometry = rect;
    emit settingsChanged();
}

void WindowSettings::setWindowMaximized(bool maximized)
{
    m_windowMaximized = maximized;
    emit settingsChanged();
}

void WindowSettings::setShowRuler(bool show)
{
    m_showRuler = show;
    emit settingsChanged();
}

void WindowSettings::setShowStatusBar(bool show)
{
    m_showStatusBar = show;
    emit settingsChanged();
}

void WindowSettings::setMainWindowState(const QByteArray& state)
{
    m_mainWindowState = state;
}
