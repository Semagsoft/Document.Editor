#pragma once

#include <QObject>
#include <QSettings>
#include <QStringList>

class RecentFilesSettings : public QObject
{
    Q_OBJECT

public:
    explicit RecentFilesSettings(QSettings* settings, QObject* parent = nullptr);

    void load();
    void save() const;

    // Recent files
    static constexpr int kMaxRecentFiles = 10;

    QStringList recentFiles() const { return m_recentFiles; }
    void setRecentFiles(const QStringList& files);
    void addRecentFile(const QString& file);
    void clearRecentFiles();
    bool showRecentDocuments() const { return m_showRecentDocuments; }
    void setShowRecentDocuments(bool show);

signals:
    void settingsChanged();
    void recentFilesChanged();

private:
    void persist();

    QSettings* m_settings;
    QStringList m_recentFiles;
    bool m_showRecentDocuments = true;
};
