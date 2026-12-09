#include "GeneralSettings.h"

GeneralSettings::GeneralSettings(QObject* parent) : QObject(parent) { }

void GeneralSettings::load(QSettings& settings)
{
    settings.beginGroup(QStringLiteral("Options"));
    m_startupMode = settings.value(QStringLiteral("StartupMode"), 0).toInt();
    m_showStartupDialog = settings.value(QStringLiteral("ShowStartupDialog"), true).toBool();
    m_checkForUpdatesOnStartup =
        settings.value(QStringLiteral("CheckForUpdatesOnStartup"), true).toBool();
    m_autosaveEnabled = settings.value(QStringLiteral("AutosaveEnabled"), true).toBool();
    m_autosaveIntervalMinutes =
        settings.value(QStringLiteral("AutosaveIntervalMinutes"), 5).toInt();
    settings.endGroup();
}

void GeneralSettings::save(QSettings& settings) const
{
    settings.beginGroup(QStringLiteral("Options"));
    settings.setValue(QStringLiteral("StartupMode"), m_startupMode);
    settings.setValue(QStringLiteral("ShowStartupDialog"), m_showStartupDialog);
    settings.setValue(QStringLiteral("CheckForUpdatesOnStartup"), m_checkForUpdatesOnStartup);
    settings.setValue(QStringLiteral("AutosaveEnabled"), m_autosaveEnabled);
    settings.setValue(QStringLiteral("AutosaveIntervalMinutes"), m_autosaveIntervalMinutes);
    settings.endGroup();
}

void GeneralSettings::setStartupMode(int mode)
{
    m_startupMode = mode;
    emit settingsChanged();
}

void GeneralSettings::setShowStartupDialog(bool show)
{
    m_showStartupDialog = show;
    emit settingsChanged();
}

void GeneralSettings::setCheckForUpdatesOnStartup(bool check)
{
    m_checkForUpdatesOnStartup = check;
    emit settingsChanged();
}

void GeneralSettings::setAutosaveEnabled(bool enabled)
{
    m_autosaveEnabled = enabled;
    emit settingsChanged();
}

void GeneralSettings::setAutosaveIntervalMinutes(int minutes)
{
    if (minutes < kMinAutosaveIntervalMinutes)
        minutes = kMinAutosaveIntervalMinutes;
    m_autosaveIntervalMinutes = minutes;
    emit settingsChanged();
}
