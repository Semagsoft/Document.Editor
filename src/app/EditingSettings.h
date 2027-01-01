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
#include <QString>
#include <QStringList>

class EditingSettings : public QObject
{
    Q_OBJECT

public:
    explicit EditingSettings(QObject* parent = nullptr);

    void load(QSettings& settings);
    void save(QSettings& settings) const;

    // Editing
    bool spellCheckEnabled() const { return m_spellCheckEnabled; }
    void setSpellCheckEnabled(bool enabled);

    // Default font
    QFont defaultFont() const { return m_defaultFont; }
    void setDefaultFont(const QFont& font);
    int defaultFontSize() const { return m_defaultFontSize; }
    void setDefaultFontSize(int size);

    // Tabs
    int tabPlacement() const { return m_tabPlacement; }
    void setTabPlacement(int placement);
    int tabSizeMode() const { return m_tabSizeMode; }
    void setTabSizeMode(int mode);
    int tabCloseButtonMode() const { return m_tabCloseButtonMode; }
    void setTabCloseButtonMode(int mode);

    // Ruler / templates
    int rulerMeasurement() const { return m_rulerMeasurement; }
    void setRulerMeasurement(int measurement);
    QString templatesFolder() const { return m_templatesFolder; }
    void setTemplatesFolder(const QString& folder);

signals:
    void settingsChanged();

private:
    bool m_spellCheckEnabled = false;
    QFont m_defaultFont;
    int m_defaultFontSize = 12;
    int m_tabPlacement = 0;
    int m_tabSizeMode = 0;
    int m_tabCloseButtonMode = 0;
    int m_rulerMeasurement = 0; // 0 = Inch, 1 = Cm
    QString m_templatesFolder;
};
