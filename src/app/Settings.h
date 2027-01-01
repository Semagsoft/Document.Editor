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
#include <QFont>
#include <QObject>
#include <QRect>
#include <QSettings>
#include <QString>
#include <QStringList>

class WindowSettings;
class AppearanceSettings;
class EditingSettings;
class GeneralSettings;
class TtsSettings;
class PluginsSettings;
class RecentFilesSettings;

// Facade that aggregates domain-specific settings objects. The public API is
// intentionally unchanged so existing consumers (MainWindow, OptionsDialog,
// PluginContext, tests) keep working. Each domain class owns its own defaults,
// QSettings group, and change notification; Settings forwards load/save and
// aggregates the settingsChanged() signals.
class Settings : public QObject
{
    Q_OBJECT

public:
    explicit Settings(QObject* parent = nullptr);
    ~Settings() override;

    void load();
    void save();

    // Window geometry
    QRect windowGeometry() const;
    void setWindowGeometry(const QRect& rect);
    bool windowMaximized() const;
    void setWindowMaximized(bool maximized);
    bool showRuler() const;
    void setShowRuler(bool show);
    bool showStatusBar() const;
    void setShowStatusBar(bool show);
    QByteArray mainWindowState() const;
    void setMainWindowState(const QByteArray& state);

    // General options
    int startupMode() const;
    void setStartupMode(int mode);
    bool showStartupDialog() const;
    void setShowStartupDialog(bool show);
    bool checkForUpdatesOnStartup() const;
    void setCheckForUpdatesOnStartup(bool check);

    // Appearance
    int theme() const;
    void setTheme(int theme);
    bool enableGlass() const;
    void setEnableGlass(bool enable);

    // Interface font
    QFont interfaceFont() const;
    void setInterfaceFont(const QFont& font);
    int interfaceFontSize() const;
    void setInterfaceFontSize(int size);

    // Font
    QFont defaultFont() const;
    void setDefaultFont(const QFont& font);
    int defaultFontSize() const;
    void setDefaultFontSize(int size);

    // Editing
    bool spellCheckEnabled() const;
    void setSpellCheckEnabled(bool enabled);

    // Tabs
    int tabPlacement() const;
    void setTabPlacement(int placement);
    int tabSizeMode() const;
    void setTabSizeMode(int mode);
    int tabCloseButtonMode() const;
    void setTabCloseButtonMode(int mode);

    // Recent files
    QStringList recentFiles() const;
    void setRecentFiles(const QStringList& files);
    void addRecentFile(const QString& file);
    void clearRecentFiles();
    bool showRecentDocuments() const;
    void setShowRecentDocuments(bool show);

    // Ruler
    int rulerMeasurement() const;
    void setRulerMeasurement(int measurement);

    // Templates
    QString templatesFolder() const;
    void setTemplatesFolder(const QString& folder);

    // Text-to-Speech
    int ttsVoice() const;
    void setTtsVoice(int voice);
    QString ttsVoiceModel() const;
    void setTtsVoiceModel(const QString& model);
    int ttsSpeed() const;
    void setTtsSpeed(int speed);

    // Plugins
    bool pluginsEnabled() const;
    void setPluginsEnabled(bool enabled);

    // Autosave
    bool autosaveEnabled() const;
    void setAutosaveEnabled(bool enabled);
    int autosaveIntervalMinutes() const;
    void setAutosaveIntervalMinutes(int minutes);

signals:
    void settingsChanged();
    void recentFilesChanged();

private:
    static constexpr int kMaxRecentFiles = 10;

    QSettings m_settings;

    WindowSettings* m_windowSettings = nullptr;
    AppearanceSettings* m_appearanceSettings = nullptr;
    EditingSettings* m_editingSettings = nullptr;
    GeneralSettings* m_generalSettings = nullptr;
    TtsSettings* m_ttsSettings = nullptr;
    PluginsSettings* m_pluginsSettings = nullptr;
    RecentFilesSettings* m_recentFilesSettings = nullptr;
};
