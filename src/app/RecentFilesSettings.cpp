#include "RecentFilesSettings.h"

RecentFilesSettings::RecentFilesSettings(QSettings *settings, QObject *parent)
    : QObject(parent)
    , m_settings(settings)
{
}

void RecentFilesSettings::load()
{
    m_settings->beginGroup(QStringLiteral("Options"));
    m_recentFiles = m_settings->value(QStringLiteral("RecentFiles"), QStringList()).toStringList();
    m_showRecentDocuments = m_settings->value(QStringLiteral("ShowRecentDocuments"), true).toBool();
    m_settings->endGroup();
}

void RecentFilesSettings::save() const
{
    m_settings->beginGroup(QStringLiteral("Options"));
    m_settings->setValue(QStringLiteral("RecentFiles"), m_recentFiles);
    m_settings->setValue(QStringLiteral("ShowRecentDocuments"), m_showRecentDocuments);
    m_settings->endGroup();
}

void RecentFilesSettings::persist()
{
    m_settings->beginGroup(QStringLiteral("Options"));
    m_settings->setValue(QStringLiteral("RecentFiles"), m_recentFiles);
    m_settings->sync();
    m_settings->endGroup();
}

void RecentFilesSettings::setRecentFiles(const QStringList &files)
{
    m_recentFiles = files;
    persist();
    emit recentFilesChanged();
}

void RecentFilesSettings::addRecentFile(const QString &file)
{
    m_recentFiles.removeAll(file);
    m_recentFiles.prepend(file);
    while (m_recentFiles.size() > kMaxRecentFiles)
        m_recentFiles.removeLast();
    persist();
    emit recentFilesChanged();
}

void RecentFilesSettings::clearRecentFiles()
{
    m_recentFiles.clear();
    persist();
    emit recentFilesChanged();
}

void RecentFilesSettings::setShowRecentDocuments(bool show)
{
    m_showRecentDocuments = show;
    emit settingsChanged();
}
