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

#include <QDialog>

class QTabWidget;
class QCheckBox;
class QComboBox;
class QFontComboBox;
class QSpinBox;
class Settings;

class OptionsDialog : public QDialog
{
    Q_OBJECT

public:
    explicit OptionsDialog(Settings* settings, QWidget* parent = nullptr);

    void accept() override;

private:
    Settings* m_settings = nullptr;
    QTabWidget* m_tabs = nullptr;

    QCheckBox* m_showStartupCheck = nullptr;
    QCheckBox* m_updateCheck = nullptr;
    QCheckBox* m_recentCheck = nullptr;
    QCheckBox* m_autosaveCheck = nullptr;
    QSpinBox* m_autosaveSpin = nullptr;
    QComboBox* m_startupModeCombo = nullptr;
    QComboBox* m_templatesFolderEdit = nullptr;

    QComboBox* m_themeCombo = nullptr;
    QFontComboBox* m_fontCombo = nullptr;
    QSpinBox* m_fontSizeSpin = nullptr;
    QFontComboBox* m_interfaceFontCombo = nullptr;
    QSpinBox* m_interfaceFontSizeSpin = nullptr;
    QCheckBox* m_glassCheck = nullptr;

    QCheckBox* m_spellCheck = nullptr;

    QComboBox* m_tabPlacementCombo = nullptr;
    QComboBox* m_tabSizeCombo = nullptr;
    QComboBox* m_tabCloseCombo = nullptr;

    QComboBox* m_rulerUnitCombo = nullptr;

    QComboBox* m_voiceCombo = nullptr;
    QSpinBox* m_speedSpin = nullptr;

    QWidget* createGeneralTab();
    QWidget* createAppearanceTab();
    QWidget* createEditingTab();
    QWidget* createTabsTab();
    QWidget* createRulerTab();
    QWidget* createTtsTab();
};
