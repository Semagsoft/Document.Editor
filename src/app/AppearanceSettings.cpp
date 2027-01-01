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
#include "AppearanceSettings.h"

AppearanceSettings::AppearanceSettings(QObject* parent) : QObject(parent) { }

void AppearanceSettings::load(QSettings& settings)
{
    settings.beginGroup(QStringLiteral("Options"));
    m_theme = settings.value(QStringLiteral("Theme"), 0).toInt();
    m_enableGlass = settings.value(QStringLiteral("EnableGlass"), false).toBool();
    settings.endGroup();
}

void AppearanceSettings::save(QSettings& settings) const
{
    settings.beginGroup(QStringLiteral("Options"));
    settings.setValue(QStringLiteral("Theme"), m_theme);
    settings.setValue(QStringLiteral("EnableGlass"), m_enableGlass);
    settings.endGroup();
}

void AppearanceSettings::setTheme(int theme)
{
    m_theme = theme;
    emit settingsChanged();
}

void AppearanceSettings::setEnableGlass(bool enable)
{
    m_enableGlass = enable;
    emit settingsChanged();
}
