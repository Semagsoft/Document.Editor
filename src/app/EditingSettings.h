#pragma once

#include <QObject>
#include <QSettings>
#include <QString>
#include <QStringList>

class EditingSettings : public QObject
{
    Q_OBJECT

public:
    explicit EditingSettings(QObject *parent = nullptr);

    void load(QSettings &settings);
    void save(QSettings &settings) const;

    // Editing
    bool spellCheckEnabled() const { return m_spellCheckEnabled; }
    void setSpellCheckEnabled(bool enabled);

    // Tabs
    int tabPlacement() const { return m_tabPlacement; }
    void setTabPlacement(int placement);
    int tabSizeMode() const { return m_tabSizeMode; }
    void setTabSizeMode(int mode);
    int tabCloseButtonMode() const { return m_tabCloseButtonMode; }
    void setTabCloseButtonMode(int mode);

    // Ruler / templates
    int rulerMeasurement() const { return m_rulerMeasurement; }
    void setRulerMeasurement(int measurement);
    QString templatesFolder() const { return m_templatesFolder; }
    void setTemplatesFolder(const QString &folder);

signals:
    void settingsChanged();

private:
    bool m_spellCheckEnabled = false;
    int m_tabPlacement = 0;
    int m_tabSizeMode = 0;
    int m_tabCloseButtonMode = 0;
    int m_rulerMeasurement = 0; // 0 = Inch, 1 = Cm
    QString m_templatesFolder;
};
