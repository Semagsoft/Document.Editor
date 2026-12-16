#pragma once

#include <QObject>
#include <QSettings>

class PluginsSettings : public QObject
{
    Q_OBJECT

public:
    explicit PluginsSettings(QObject* parent = nullptr);

    void load(QSettings& settings);
    void save(QSettings& settings) const;

    // Plugins
    bool pluginsEnabled() const { return m_pluginsEnabled; }
    void setPluginsEnabled(bool enabled);

signals:
    void settingsChanged();

private:
    bool m_pluginsEnabled = false;
};
