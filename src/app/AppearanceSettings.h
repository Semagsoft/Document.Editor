#pragma once

#include <QFont>
#include <QObject>
#include <QSettings>

class AppearanceSettings : public QObject
{
    Q_OBJECT

public:
    explicit AppearanceSettings(QObject* parent = nullptr);

    void load(QSettings& settings);
    void save(QSettings& settings) const;

    // Appearance
    int theme() const { return m_theme; }
    void setTheme(int theme);
    bool enableGlass() const { return m_enableGlass; }
    void setEnableGlass(bool enable);

    // Font
    QFont defaultFont() const { return m_defaultFont; }
    void setDefaultFont(const QFont& font);
    int defaultFontSize() const { return m_defaultFontSize; }
    void setDefaultFontSize(int size);

signals:
    void settingsChanged();

private:
    int m_theme = 0;
    bool m_enableGlass = false;
    QFont m_defaultFont;
    int m_defaultFontSize = 12;
};
