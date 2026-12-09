#include "WindowSettings.h"

WindowSettings::WindowSettings(QObject *parent)
    : QObject(parent)
{
}

void WindowSettings::load(QSettings &settings)
{
    settings.beginGroup(QStringLiteral("MainWindow"));
    m_windowGeometry = settings.value(QStringLiteral("Geometry"),
                                      QRect(100, 100, 1024, 720)).toRect();
    m_windowMaximized = settings.value(QStringLiteral("Maximized"), false).toBool();
    m_showRuler = settings.value(QStringLiteral("ShowRuler"), true).toBool();
    m_showStatusBar = settings.value(QStringLiteral("ShowStatusBar"), true).toBool();
    m_mainWindowState = settings.value(QStringLiteral("MainWindowState")).toByteArray();
    settings.endGroup();
}

void WindowSettings::save(QSettings &settings) const
{
    settings.beginGroup(QStringLiteral("MainWindow"));
    settings.setValue(QStringLiteral("Geometry"), m_windowGeometry);
    settings.setValue(QStringLiteral("Maximized"), m_windowMaximized);
    settings.setValue(QStringLiteral("ShowRuler"), m_showRuler);
    settings.setValue(QStringLiteral("ShowStatusBar"), m_showStatusBar);
    settings.setValue(QStringLiteral("MainWindowState"), m_mainWindowState);
    settings.endGroup();
}

void WindowSettings::setWindowGeometry(const QRect &rect)
{
    m_windowGeometry = rect;
    emit settingsChanged();
}

void WindowSettings::setWindowMaximized(bool maximized)
{
    m_windowMaximized = maximized;
    emit settingsChanged();
}

void WindowSettings::setShowRuler(bool show)
{
    m_showRuler = show;
    emit settingsChanged();
}

void WindowSettings::setShowStatusBar(bool show)
{
    m_showStatusBar = show;
    emit settingsChanged();
}

void WindowSettings::setMainWindowState(const QByteArray &state)
{
    m_mainWindowState = state;
}
