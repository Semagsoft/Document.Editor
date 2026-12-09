#pragma once

#include <QByteArray>
#include <QObject>
#include <QRect>
#include <QSettings>

class WindowSettings : public QObject
{
    Q_OBJECT

public:
    explicit WindowSettings(QObject *parent = nullptr);

    void load(QSettings &settings);
    void save(QSettings &settings) const;

    // Window geometry
    QRect windowGeometry() const { return m_windowGeometry; }
    void setWindowGeometry(const QRect &rect);
    bool windowMaximized() const { return m_windowMaximized; }
    void setWindowMaximized(bool maximized);
    bool showRuler() const { return m_showRuler; }
    void setShowRuler(bool show);
    bool showStatusBar() const { return m_showStatusBar; }
    void setShowStatusBar(bool show);
    QByteArray mainWindowState() const { return m_mainWindowState; }
    void setMainWindowState(const QByteArray &state);

signals:
    void settingsChanged();

private:
    QRect m_windowGeometry { 100, 100, 1024, 720 };
    bool m_windowMaximized = false;
    bool m_showRuler = true;
    bool m_showStatusBar = true;
    QByteArray m_mainWindowState;
};
