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
#include "EditingSettings.h"

EditingSettings::EditingSettings(QObject* parent) : QObject(parent) { }

void EditingSettings::load(QSettings& settings)
{
    settings.beginGroup(QStringLiteral("Options"));
    m_spellCheckEnabled = settings.value(QStringLiteral("SpellCheck"), false).toBool();

    QString family = settings.value(QStringLiteral("DefaultFont"), QString()).toString();
    if (!family.isEmpty())
        m_defaultFont = QFont(family);
    else
        m_defaultFont = QFont(QStringLiteral("Segoe UI"));
    m_defaultFontSize = settings.value(QStringLiteral("DefaultFontSize"), 12).toInt();

    m_tabPlacement = settings.value(QStringLiteral("TabPlacement"), 0).toInt();
    m_tabSizeMode = settings.value(QStringLiteral("TabSizeMode"), 0).toInt();
    m_tabCloseButtonMode = settings.value(QStringLiteral("TabCloseButtonMode"), 0).toInt();
    m_rulerMeasurement = settings.value(QStringLiteral("RulerMeasurement"), 0).toInt();
    m_templatesFolder = settings.value(QStringLiteral("TemplatesFolder"), QString()).toString();
    settings.endGroup();
}

void EditingSettings::save(QSettings& settings) const
{
    settings.beginGroup(QStringLiteral("Options"));
    settings.setValue(QStringLiteral("SpellCheck"), m_spellCheckEnabled);
    settings.setValue(QStringLiteral("DefaultFont"), m_defaultFont.family());
    settings.setValue(QStringLiteral("DefaultFontSize"), m_defaultFontSize);
    settings.setValue(QStringLiteral("TabPlacement"), m_tabPlacement);
    settings.setValue(QStringLiteral("TabSizeMode"), m_tabSizeMode);
    settings.setValue(QStringLiteral("TabCloseButtonMode"), m_tabCloseButtonMode);
    settings.setValue(QStringLiteral("RulerMeasurement"), m_rulerMeasurement);
    settings.setValue(QStringLiteral("TemplatesFolder"), m_templatesFolder);
    settings.endGroup();
}

void EditingSettings::setSpellCheckEnabled(bool enabled)
{
    m_spellCheckEnabled = enabled;
    emit settingsChanged();
}

void EditingSettings::setTabPlacement(int placement)
{
    m_tabPlacement = placement;
    emit settingsChanged();
}

void EditingSettings::setTabSizeMode(int mode)
{
    m_tabSizeMode = mode;
    emit settingsChanged();
}

void EditingSettings::setTabCloseButtonMode(int mode)
{
    m_tabCloseButtonMode = mode;
    emit settingsChanged();
}

void EditingSettings::setRulerMeasurement(int measurement)
{
    m_rulerMeasurement = measurement;
    emit settingsChanged();
}

void EditingSettings::setTemplatesFolder(const QString& folder)
{
    m_templatesFolder = folder;
    emit settingsChanged();
}

void EditingSettings::setDefaultFont(const QFont& font)
{
    m_defaultFont = font;
    emit settingsChanged();
}

void EditingSettings::setDefaultFontSize(int size)
{
    m_defaultFontSize = size;
    emit settingsChanged();
}
