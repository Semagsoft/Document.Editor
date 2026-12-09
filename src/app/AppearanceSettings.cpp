#include "AppearanceSettings.h"

AppearanceSettings::AppearanceSettings(QObject *parent)
    : QObject(parent)
{
}

void AppearanceSettings::load(QSettings &settings)
{
    settings.beginGroup(QStringLiteral("Options"));
    m_theme = settings.value(QStringLiteral("Theme"), 0).toInt();
    m_enableGlass = settings.value(QStringLiteral("EnableGlass"), false).toBool();

    QString family = settings.value(QStringLiteral("DefaultFont"), QString()).toString();
    if (!family.isEmpty())
        m_defaultFont = QFont(family);
    else
        m_defaultFont = QFont(QStringLiteral("Segoe UI"));
    m_defaultFontSize = settings.value(QStringLiteral("DefaultFontSize"), 12).toInt();
    settings.endGroup();
}

void AppearanceSettings::save(QSettings &settings) const
{
    settings.beginGroup(QStringLiteral("Options"));
    settings.setValue(QStringLiteral("Theme"), m_theme);
    settings.setValue(QStringLiteral("EnableGlass"), m_enableGlass);
    settings.setValue(QStringLiteral("DefaultFont"), m_defaultFont.family());
    settings.setValue(QStringLiteral("DefaultFontSize"), m_defaultFontSize);
    settings.endGroup();
}

void AppearanceSettings::setTheme(int theme)
{
    m_theme = theme;
    emit settingsChanged();
}

void AppearanceSettings::setEnableGlass(bool enable)
{
    m_enableGlass = enable;
    emit settingsChanged();
}

void AppearanceSettings::setDefaultFont(const QFont &font)
{
    m_defaultFont = font;
    emit settingsChanged();
}

void AppearanceSettings::setDefaultFontSize(int size)
{
    m_defaultFontSize = size;
    emit settingsChanged();
}
