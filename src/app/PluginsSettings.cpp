#include "PluginsSettings.h"

PluginsSettings::PluginsSettings(QObject *parent)
    : QObject(parent)
{
}

void PluginsSettings::load(QSettings &settings)
{
    settings.beginGroup(QStringLiteral("Options"));
    m_pluginsEnabled = settings.value(QStringLiteral("EnablePlugins"), false).toBool();
    settings.endGroup();
}

void PluginsSettings::save(QSettings &settings) const
{
    settings.beginGroup(QStringLiteral("Options"));
    settings.setValue(QStringLiteral("EnablePlugins"), m_pluginsEnabled);
    settings.endGroup();
}

void PluginsSettings::setPluginsEnabled(bool enabled)
{
    m_pluginsEnabled = enabled;
    emit settingsChanged();
}
