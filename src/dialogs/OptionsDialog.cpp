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
#include "OptionsDialog.h"
#include "app/Application.h"
#include "app/Settings.h"
#include "utils/TextUtils.h"

#include <QApplication>
#include <QCheckBox>
#include <QComboBox>
#include <QFontComboBox>
#include <QFormLayout>
#include <QGroupBox>
#include <QHBoxLayout>
#include <QLabel>
#include <QPushButton>
#include <QSpinBox>
#include <QTabWidget>
#include <QVBoxLayout>

OptionsDialog::OptionsDialog(Settings* settings, QWidget* parent)
    : QDialog(parent), m_settings(settings)
{
    setWindowTitle(tr("Options"));
    setFixedSize(650, 500);

    auto* layout = new QVBoxLayout(this);

    m_tabs = new QTabWidget();
    m_tabs->addTab(createGeneralTab(), tr("General"));
    m_tabs->addTab(createAppearanceTab(), tr("Appearance"));
    m_tabs->addTab(createEditingTab(), tr("Editing"));
    m_tabs->addTab(createTabsTab(), tr("Tabs"));
    m_tabs->addTab(createRulerTab(), tr("Ruler"));
#ifdef Document_Editor_HAVE_TTS
    m_tabs->addTab(createTtsTab(), tr("Text-to-Speech"));
#endif
    layout->addWidget(m_tabs);

    auto* btnLayout = new QHBoxLayout();
    auto* okBtn = new QPushButton(tr("OK"));
    auto* cancelBtn = new QPushButton(tr("Cancel"));
    btnLayout->addStretch();
    btnLayout->addWidget(okBtn);
    btnLayout->addWidget(cancelBtn);
    layout->addLayout(btnLayout);

    connect(okBtn, &QPushButton::clicked, this, &QDialog::accept);
    connect(cancelBtn, &QPushButton::clicked, this, &QDialog::reject);
}

void OptionsDialog::accept()
{
    m_settings->setShowStartupDialog(m_showStartupCheck->isChecked());
    m_settings->setCheckForUpdatesOnStartup(m_updateCheck->isChecked());
    m_settings->setShowRecentDocuments(m_recentCheck->isChecked());
    m_settings->setAutosaveEnabled(m_autosaveCheck->isChecked());
    m_settings->setAutosaveIntervalMinutes(m_autosaveSpin->value());
    m_settings->setStartupMode(m_startupModeCombo->currentIndex());
    m_settings->setTemplatesFolder(m_templatesFolderEdit->currentText());

    m_settings->setTheme(m_themeCombo->currentIndex());
    m_settings->setDefaultFont(m_fontCombo->currentFont());
    m_settings->setDefaultFontSize(m_fontSizeSpin->value());
    m_settings->setInterfaceFont(m_interfaceFontCombo->currentFont());
    m_settings->setInterfaceFontSize(m_interfaceFontSizeSpin->value());
    m_settings->setEnableGlass(m_glassCheck->isChecked());

    m_settings->setSpellCheckEnabled(m_spellCheck->isChecked());

    m_settings->setTabPlacement(m_tabPlacementCombo->currentIndex());
    m_settings->setTabSizeMode(m_tabSizeCombo->currentIndex());
    m_settings->setTabCloseButtonMode(m_tabCloseCombo->currentIndex());

    m_settings->setRulerMeasurement(m_rulerUnitCombo->currentIndex());

#ifdef Document_Editor_HAVE_TTS
    m_settings->setTtsVoice(m_voiceCombo->currentIndex());
    m_settings->setTtsVoiceModel(m_voiceCombo->currentData().toString());
    m_settings->setTtsSpeed(m_speedSpin->value());
#endif

    QDialog::accept();
}

QWidget* OptionsDialog::createGeneralTab()
{
    auto* widget = new QWidget();
    auto* layout = new QVBoxLayout(widget);

    auto* startupGroup = new QGroupBox(tr("Startup"));
    auto* startupLayout = new QVBoxLayout(startupGroup);
    startupLayout->setSpacing(8);
    startupLayout->setContentsMargins(12, 12, 12, 12);
    auto* showStartupCheck = new QCheckBox(tr("Show startup dialog"));
    showStartupCheck->setChecked(m_settings->showStartupDialog());
    startupLayout->addWidget(showStartupCheck);
    m_showStartupCheck = showStartupCheck;

    auto* updateCheck = new QCheckBox(tr("Check for updates on startup"));
    updateCheck->setChecked(m_settings->checkForUpdatesOnStartup());
    startupLayout->addWidget(updateCheck);
    m_updateCheck = updateCheck;

    auto* recentCheck = new QCheckBox(tr("Show recent documents"));
    recentCheck->setChecked(m_settings->showRecentDocuments());
    startupLayout->addWidget(recentCheck);
    m_recentCheck = recentCheck;

    auto* startupModeLabel = new QLabel(tr("Startup mode:"));
    auto* startupModeCombo = new QComboBox();
    startupModeCombo->addItems({tr("New document"), tr("Open dialog"), tr("Blank")});
    startupModeCombo->setCurrentIndex(m_settings->startupMode());
    startupLayout->addWidget(startupModeLabel);
    startupLayout->addWidget(startupModeCombo);
    m_startupModeCombo = startupModeCombo;

    layout->addWidget(startupGroup);

    auto* templatesGroup = new QGroupBox(tr("Templates"));
    auto* templatesLayout = new QVBoxLayout(templatesGroup);
    auto* templatesFolderLabel = new QLabel(tr("Templates folder:"));
    auto* templatesFolderEdit = new QComboBox();
    templatesFolderEdit->setEditable(true);
    templatesFolderEdit->setCurrentText(m_settings->templatesFolder());
    templatesLayout->addWidget(templatesFolderLabel);
    templatesLayout->addWidget(templatesFolderEdit);
    layout->addWidget(templatesGroup);
    m_templatesFolderEdit = templatesFolderEdit;

    auto* autosaveGroup = new QGroupBox(tr("Autosave"));
    auto* autosaveLayout = new QVBoxLayout(autosaveGroup);
    auto* autosaveCheck = new QCheckBox(tr("Enable autosave"));
    autosaveCheck->setChecked(m_settings->autosaveEnabled());
    autosaveLayout->addWidget(autosaveCheck);
    m_autosaveCheck = autosaveCheck;

    auto* autosaveSpin = new QSpinBox();
    autosaveSpin->setRange(1, 120);
    autosaveSpin->setSuffix(tr(" minutes"));
    autosaveSpin->setValue(m_settings->autosaveIntervalMinutes());
    autosaveSpin->setEnabled(m_settings->autosaveEnabled());
    connect(autosaveCheck, &QCheckBox::toggled, autosaveSpin, &QSpinBox::setEnabled);
    autosaveLayout->addWidget(autosaveSpin);
    m_autosaveSpin = autosaveSpin;

    layout->addWidget(autosaveGroup);

    layout->addStretch();
    return widget;
}

QWidget* OptionsDialog::createAppearanceTab()
{
    auto* widget = new QWidget();
    auto* layout = new QFormLayout(widget);

    auto* themeCombo = new QComboBox();
    themeCombo->addItems({tr("Office 2010 Blue"),
        tr("Office 2010 Silver"),
        tr("Office 2010 Black"),
        tr("Office 2013"),
        tr("Windows 8"),
        tr("Dark"),
        tr("System")});
    themeCombo->setCurrentIndex(m_settings->theme());
    layout->addRow(tr("Theme:"), themeCombo);
    m_themeCombo = themeCombo;

    auto* glassCheck = new QCheckBox(tr("Enable glass (Aero)"));
    glassCheck->setChecked(m_settings->enableGlass());
    layout->addRow(QString(), glassCheck);
    m_glassCheck = glassCheck;

    auto* interfaceFontCombo = new QFontComboBox();
    interfaceFontCombo->setCurrentFont(QFont(m_settings->interfaceFont()));
    layout->addRow(tr("Interface font:"), interfaceFontCombo);
    m_interfaceFontCombo = interfaceFontCombo;

    auto* interfaceFontSizeSpin = new QSpinBox();
    interfaceFontSizeSpin->setRange(8, 72);
    interfaceFontSizeSpin->setValue(m_settings->interfaceFontSize());
    layout->addRow(tr("Interface font size:"), interfaceFontSizeSpin);
    m_interfaceFontSizeSpin = interfaceFontSizeSpin;

    return widget;
}

QWidget* OptionsDialog::createEditingTab()
{
    auto* widget = new QWidget();
    auto* layout = new QVBoxLayout(widget);

    auto* spellCheck = new QCheckBox(tr("Enable spell check"));
    spellCheck->setChecked(m_settings->spellCheckEnabled());
    layout->addWidget(spellCheck);
    m_spellCheck = spellCheck;

    auto* fontGroup = new QGroupBox(tr("Default Font"));
    auto* fontLayout = new QFormLayout(fontGroup);

    auto* fontCombo = new QFontComboBox();
    fontCombo->setCurrentFont(QFont(m_settings->defaultFont()));
    fontLayout->addRow(tr("Default font:"), fontCombo);
    m_fontCombo = fontCombo;

    auto* fontSizeSpin = new QSpinBox();
    fontSizeSpin->setRange(8, 72);
    fontSizeSpin->setValue(m_settings->defaultFontSize());
    fontLayout->addRow(tr("Default font size:"), fontSizeSpin);
    m_fontSizeSpin = fontSizeSpin;

    layout->addWidget(fontGroup);
    layout->addStretch();
    return widget;
}

QWidget* OptionsDialog::createTabsTab()
{
    auto* widget = new QWidget();
    auto* layout = new QFormLayout(widget);

    auto* placementCombo = new QComboBox();
    placementCombo->addItems({tr("Top"), tr("Bottom"), tr("Left"), tr("Right")});
    placementCombo->setCurrentIndex(m_settings->tabPlacement());
    layout->addRow(tr("Tab placement:"), placementCombo);
    m_tabPlacementCombo = placementCombo;

    auto* sizeCombo = new QComboBox();
    sizeCombo->addItems({tr("Fit"), tr("Fill"), tr("Fixed")});
    sizeCombo->setCurrentIndex(m_settings->tabSizeMode());
    layout->addRow(tr("Tab size mode:"), sizeCombo);
    m_tabSizeCombo = sizeCombo;

    auto* closeCombo = new QComboBox();
    closeCombo->addItems({tr("All tabs"), tr("Active tab"), tr("None")});
    closeCombo->setCurrentIndex(m_settings->tabCloseButtonMode());
    layout->addRow(tr("Close button:"), closeCombo);
    m_tabCloseCombo = closeCombo;

    return widget;
}

QWidget* OptionsDialog::createRulerTab()
{
    auto* widget = new QWidget();
    auto* layout = new QFormLayout(widget);

    auto* unitCombo = new QComboBox();
    unitCombo->addItems({tr("Inches"), tr("Centimeters")});
    unitCombo->setCurrentIndex(m_settings->rulerMeasurement());
    layout->addRow(tr("Measurement unit:"), unitCombo);
    m_rulerUnitCombo = unitCombo;

    return widget;
}

QWidget* OptionsDialog::createTtsTab()
{
    auto* widget = new QWidget();
#ifdef Document_Editor_HAVE_TTS
    auto* layout = new QFormLayout(widget);
    auto* voiceCombo = new QComboBox();

    // Populate with Piper voice models discovered on the system.
    const auto voices = TextUtils::discoverPiperVoices();
    int currentIndex = 0;
    const QString savedModel = m_settings->ttsVoiceModel();
    for (int i = 0; i < voices.size(); ++i)
    {
        voiceCombo->addItem(voices[i].first, voices[i].second);
        if (!savedModel.isEmpty() && voices[i].second == savedModel)
            currentIndex = i;
    }
    if (voices.isEmpty())
        voiceCombo->addItem(tr("No Piper voices found"), QString());
    voiceCombo->setCurrentIndex(currentIndex);
    layout->addRow(tr("Voice:"), voiceCombo);
    m_voiceCombo = voiceCombo;

    auto* speedSpin = new QSpinBox();
    speedSpin->setRange(-10, 10);
    speedSpin->setValue(m_settings->ttsSpeed());
    layout->addRow(tr("Speed:"), speedSpin);
    m_speedSpin = speedSpin;
#endif
    return widget;
}
