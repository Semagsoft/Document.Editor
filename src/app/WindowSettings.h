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

#include <QByteArray>
#include <QObject>
#include <QRect>
#include <QSettings>

class WindowSettings : public QObject
{
    Q_OBJECT

public:
    explicit WindowSettings(QObject* parent = nullptr);

    void load(QSettings& settings);
    void save(QSettings& settings) const;

    // Window geometry
    QRect windowGeometry() const { return m_windowGeometry; }
    void setWindowGeometry(const QRect& rect);
    bool windowMaximized() const { return m_windowMaximized; }
    void setWindowMaximized(bool maximized);
    bool showRuler() const { return m_showRuler; }
    void setShowRuler(bool show);
    bool showStatusBar() const { return m_showStatusBar; }
    void setShowStatusBar(bool show);
    QByteArray mainWindowState() const { return m_mainWindowState; }
    void setMainWindowState(const QByteArray& state);

signals:
    void settingsChanged();

private:
    QRect m_windowGeometry {100, 100, 1024, 720};
    bool m_windowMaximized = false;
    bool m_showRuler = true;
    bool m_showStatusBar = true;
    QByteArray m_mainWindowState;
};
