#pragma once

#include <QObject>
#include <QSettings>

class GeneralSettings : public QObject
{
    Q_OBJECT

public:
    explicit GeneralSettings(QObject* parent = nullptr);

    void load(QSettings& settings);
    void save(QSettings& settings) const;

    // General options
    int startupMode() const { return m_startupMode; }
    void setStartupMode(int mode);
    bool showStartupDialog() const { return m_showStartupDialog; }
    void setShowStartupDialog(bool show);
    bool checkForUpdatesOnStartup() const { return m_checkForUpdatesOnStartup; }
    void setCheckForUpdatesOnStartup(bool check);

    // Autosave
    bool autosaveEnabled() const { return m_autosaveEnabled; }
    void setAutosaveEnabled(bool enabled);
    int autosaveIntervalMinutes() const { return m_autosaveIntervalMinutes; }
    void setAutosaveIntervalMinutes(int minutes);

signals:
    void settingsChanged();

private:
    static constexpr int kMinAutosaveIntervalMinutes = 1;

    int m_startupMode = 0;
    bool m_showStartupDialog = true;
    bool m_checkForUpdatesOnStartup = true;
    bool m_autosaveEnabled = true;
    int m_autosaveIntervalMinutes = 5;
};
