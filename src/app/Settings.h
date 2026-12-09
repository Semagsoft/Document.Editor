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
