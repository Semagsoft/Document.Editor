#include "EditingSettings.h"

EditingSettings::EditingSettings(QObject *parent)
    : QObject(parent)
{
}

void EditingSettings::load(QSettings &settings)
{
    settings.beginGroup(QStringLiteral("Options"));
    m_spellCheckEnabled = settings.value(QStringLiteral("SpellCheck"), false).toBool();
    m_tabPlacement = settings.value(QStringLiteral("TabPlacement"), 0).toInt();
    m_tabSizeMode = settings.value(QStringLiteral("TabSizeMode"), 0).toInt();
    m_tabCloseButtonMode = settings.value(QStringLiteral("TabCloseButtonMode"), 0).toInt();
    m_rulerMeasurement = settings.value(QStringLiteral("RulerMeasurement"), 0).toInt();
    m_templatesFolder = settings.value(QStringLiteral("TemplatesFolder"), QString()).toString();
    settings.endGroup();
}

void EditingSettings::save(QSettings &settings) const
{
    settings.beginGroup(QStringLiteral("Options"));
    settings.setValue(QStringLiteral("SpellCheck"), m_spellCheckEnabled);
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

void EditingSettings::setTemplatesFolder(const QString &folder)
{
    m_templatesFolder = folder;
    emit settingsChanged();
}
