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
#include "Settings.h"

#include "AppearanceSettings.h"
#include "EditingSettings.h"
#include "GeneralSettings.h"
#include "PluginsSettings.h"
#include "RecentFilesSettings.h"
#include "TtsSettings.h"
#include "WindowSettings.h"

Settings::Settings(QObject* parent)
    : QObject(parent),
      m_settings(QSettings::IniFormat,
          QSettings::UserScope,
          QStringLiteral("Semagsoft"),
          QStringLiteral("Document.Editor"))
{
    m_windowSettings = new WindowSettings(this);
    m_appearanceSettings = new AppearanceSettings(this);
    m_editingSettings = new EditingSettings(this);
    m_generalSettings = new GeneralSettings(this);
    m_ttsSettings = new TtsSettings(this);
    m_pluginsSettings = new PluginsSettings(this);
    m_recentFilesSettings = new RecentFilesSettings(&m_settings, this);

    // Forward every domain object's settingsChanged() to our own signal so
    // existing consumers (MainWindow's autosave timer, etc.) keep working.
    auto forwardChanged = [this]() {
        emit settingsChanged();
    };
    connect(m_windowSettings, &WindowSettings::settingsChanged, this, forwardChanged);
    connect(m_appearanceSettings, &AppearanceSettings::settingsChanged, this, forwardChanged);
    connect(m_editingSettings, &EditingSettings::settingsChanged, this, forwardChanged);
    connect(m_generalSettings, &GeneralSettings::settingsChanged, this, forwardChanged);
    connect(m_ttsSettings, &TtsSettings::settingsChanged, this, forwardChanged);
    connect(m_pluginsSettings, &PluginsSettings::settingsChanged, this, forwardChanged);

    // Recent files has its own signal which we forward as-is.
    connect(m_recentFilesSettings, &RecentFilesSettings::settingsChanged, this, forwardChanged);
    connect(m_recentFilesSettings,
        &RecentFilesSettings::recentFilesChanged,
        this,
        &Settings::recentFilesChanged);

    load();
}

Settings::~Settings() = default;

void Settings::load()
{
    m_windowSettings->load(m_settings);
    m_appearanceSettings->load(m_settings);
    m_editingSettings->load(m_settings);
    m_generalSettings->load(m_settings);
    m_ttsSettings->load(m_settings);
    m_pluginsSettings->load(m_settings);
    m_recentFilesSettings->load();

    emit settingsChanged();
}

void Settings::save()
{
    m_windowSettings->save(m_settings);
    m_appearanceSettings->save(m_settings);
    m_editingSettings->save(m_settings);
    m_generalSettings->save(m_settings);
    m_ttsSettings->save(m_settings);
    m_pluginsSettings->save(m_settings);
    m_recentFilesSettings->save();

    m_settings.sync();
    emit settingsChanged();
}

// ---------------------------------------------------------------------------
// Window geometry
// ---------------------------------------------------------------------------

QRect Settings::windowGeometry() const
{
    return m_windowSettings->windowGeometry();
}
void Settings::setWindowGeometry(const QRect& rect)
{
    m_windowSettings->setWindowGeometry(rect);
}
bool Settings::windowMaximized() const
{
    return m_windowSettings->windowMaximized();
}
void Settings::setWindowMaximized(bool maximized)
{
    m_windowSettings->setWindowMaximized(maximized);
}
bool Settings::showRuler() const
{
    return m_windowSettings->showRuler();
}
void Settings::setShowRuler(bool show)
{
    m_windowSettings->setShowRuler(show);
}
bool Settings::showStatusBar() const
{
    return m_windowSettings->showStatusBar();
}
void Settings::setShowStatusBar(bool show)
{
    m_windowSettings->setShowStatusBar(show);
}
QByteArray Settings::mainWindowState() const
{
    return m_windowSettings->mainWindowState();
}
void Settings::setMainWindowState(const QByteArray& state)
{
    m_windowSettings->setMainWindowState(state);
}

// ---------------------------------------------------------------------------
// General options
// ---------------------------------------------------------------------------

int Settings::startupMode() const
{
    return m_generalSettings->startupMode();
}
void Settings::setStartupMode(int mode)
{
    m_generalSettings->setStartupMode(mode);
}
bool Settings::showStartupDialog() const
{
    return m_generalSettings->showStartupDialog();
}
void Settings::setShowStartupDialog(bool show)
{
    m_generalSettings->setShowStartupDialog(show);
}
bool Settings::checkForUpdatesOnStartup() const
{
    return m_generalSettings->checkForUpdatesOnStartup();
}
void Settings::setCheckForUpdatesOnStartup(bool check)
{
    m_generalSettings->setCheckForUpdatesOnStartup(check);
}

// ---------------------------------------------------------------------------
// Appearance
// ---------------------------------------------------------------------------

int Settings::theme() const
{
    return m_appearanceSettings->theme();
}
void Settings::setTheme(int theme)
{
    m_appearanceSettings->setTheme(theme);
}
bool Settings::enableGlass() const
{
    return m_appearanceSettings->enableGlass();
}
void Settings::setEnableGlass(bool enable)
{
    m_appearanceSettings->setEnableGlass(enable);
}

// ---------------------------------------------------------------------------
// Interface font
// ---------------------------------------------------------------------------

QFont Settings::interfaceFont() const
{
    return m_appearanceSettings->interfaceFont();
}
void Settings::setInterfaceFont(const QFont& font)
{
    m_appearanceSettings->setInterfaceFont(font);
}
int Settings::interfaceFontSize() const
{
    return m_appearanceSettings->interfaceFontSize();
}
void Settings::setInterfaceFontSize(int size)
{
    m_appearanceSettings->setInterfaceFontSize(size);
}

// ---------------------------------------------------------------------------
// Font
// ---------------------------------------------------------------------------

QFont Settings::defaultFont() const
{
    return m_editingSettings->defaultFont();
}
void Settings::setDefaultFont(const QFont& font)
{
    m_editingSettings->setDefaultFont(font);
}
int Settings::defaultFontSize() const
{
    return m_editingSettings->defaultFontSize();
}
void Settings::setDefaultFontSize(int size)
{
    m_editingSettings->setDefaultFontSize(size);
}

// ---------------------------------------------------------------------------
// Editing
// ---------------------------------------------------------------------------

bool Settings::spellCheckEnabled() const
{
    return m_editingSettings->spellCheckEnabled();
}
void Settings::setSpellCheckEnabled(bool enabled)
{
    m_editingSettings->setSpellCheckEnabled(enabled);
}

// ---------------------------------------------------------------------------
// Tabs
// ---------------------------------------------------------------------------

int Settings::tabPlacement() const
{
    return m_editingSettings->tabPlacement();
}
void Settings::setTabPlacement(int placement)
{
    m_editingSettings->setTabPlacement(placement);
}
int Settings::tabSizeMode() const
{
    return m_editingSettings->tabSizeMode();
}
void Settings::setTabSizeMode(int mode)
{
    m_editingSettings->setTabSizeMode(mode);
}
int Settings::tabCloseButtonMode() const
{
    return m_editingSettings->tabCloseButtonMode();
}
void Settings::setTabCloseButtonMode(int mode)
{
    m_editingSettings->setTabCloseButtonMode(mode);
}

// ---------------------------------------------------------------------------
// Recent files
// ---------------------------------------------------------------------------

QStringList Settings::recentFiles() const
{
    return m_recentFilesSettings->recentFiles();
}
void Settings::setRecentFiles(const QStringList& files)
{
    m_recentFilesSettings->setRecentFiles(files);
}
void Settings::addRecentFile(const QString& file)
{
    m_recentFilesSettings->addRecentFile(file);
}
void Settings::clearRecentFiles()
{
    m_recentFilesSettings->clearRecentFiles();
}
bool Settings::showRecentDocuments() const
{
    return m_recentFilesSettings->showRecentDocuments();
}
void Settings::setShowRecentDocuments(bool show)
{
    m_recentFilesSettings->setShowRecentDocuments(show);
}

// ---------------------------------------------------------------------------
// Ruler
// ---------------------------------------------------------------------------

int Settings::rulerMeasurement() const
{
    return m_editingSettings->rulerMeasurement();
}
void Settings::setRulerMeasurement(int measurement)
{
    m_editingSettings->setRulerMeasurement(measurement);
}

// ---------------------------------------------------------------------------
// Templates
// ---------------------------------------------------------------------------

QString Settings::templatesFolder() const
{
    return m_editingSettings->templatesFolder();
}
void Settings::setTemplatesFolder(const QString& folder)
{
    m_editingSettings->setTemplatesFolder(folder);
}

// ---------------------------------------------------------------------------
// Text-to-Speech
// ---------------------------------------------------------------------------

int Settings::ttsVoice() const
{
    return m_ttsSettings->ttsVoice();
}
void Settings::setTtsVoice(int voice)
{
    m_ttsSettings->setTtsVoice(voice);
}
QString Settings::ttsVoiceModel() const
{
    return m_ttsSettings->ttsVoiceModel();
}
void Settings::setTtsVoiceModel(const QString& model)
{
    m_ttsSettings->setTtsVoiceModel(model);
}
int Settings::ttsSpeed() const
{
    return m_ttsSettings->ttsSpeed();
}
void Settings::setTtsSpeed(int speed)
{
    m_ttsSettings->setTtsSpeed(speed);
}

// ---------------------------------------------------------------------------
// Plugins
// ---------------------------------------------------------------------------

bool Settings::pluginsEnabled() const
{
    return m_pluginsSettings->pluginsEnabled();
}
void Settings::setPluginsEnabled(bool enabled)
{
    m_pluginsSettings->setPluginsEnabled(enabled);
}

// ---------------------------------------------------------------------------
// Autosave
// ---------------------------------------------------------------------------

bool Settings::autosaveEnabled() const
{
    return m_generalSettings->autosaveEnabled();
}
void Settings::setAutosaveEnabled(bool enabled)
{
    m_generalSettings->setAutosaveEnabled(enabled);
}
int Settings::autosaveIntervalMinutes() const
{
    return m_generalSettings->autosaveIntervalMinutes();
}
void Settings::setAutosaveIntervalMinutes(int minutes)
{
    m_generalSettings->setAutosaveIntervalMinutes(minutes);
}
