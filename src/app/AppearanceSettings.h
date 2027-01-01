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

#include <QFont>
#include <QObject>
#include <QSettings>

class AppearanceSettings : public QObject
{
    Q_OBJECT

public:
    explicit AppearanceSettings(QObject* parent = nullptr);

    void load(QSettings& settings);
    void save(QSettings& settings) const;

    // Appearance
    int theme() const { return m_theme; }
    void setTheme(int theme);
    bool enableGlass() const { return m_enableGlass; }
    void setEnableGlass(bool enable);

    // Interface font
    QFont interfaceFont() const { return m_interfaceFont; }
    void setInterfaceFont(const QFont& font);
    int interfaceFontSize() const { return m_interfaceFontSize; }
    void setInterfaceFontSize(int size);

signals:
    void settingsChanged();

private:
    int m_theme = 0;
    bool m_enableGlass = false;
    QFont m_interfaceFont;
    int m_interfaceFontSize = 9;
};
