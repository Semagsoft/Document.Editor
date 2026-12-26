/****************************************************************************
**
** Document.Editor - A cross-platform rich text document editor built with Qt6 and C++17.
** Copyright (C) 2027  Semagsoft
**
** This program is free software; you can redistribute it and/or modify
** it under the terms of the GNU General Public License as published by
** the Free Software Foundation; either version 2 of the License, or
** (at your option) any later version.
**
** This program is distributed in the hope that it will be useful,
** but WITHOUT ANY WARRANTY; without even the implied warranty of
** MERCHANTABILITY or FITNESS FOR A PARTICULAR PURPOSE.  See the
** GNU General Public License for more details.
**
** You should have received a copy of the GNU General Public License along
** with this program; if not, write to the Free Software Foundation, Inc.,
** 51 Franklin Street, Fifth Floor, Boston, MA 02110-1301 USA.
**
***************************************************************************/
#pragma once

#include <QList>
#include <QObject>
#include <QPluginLoader>
#include <QString>
#include <QStringList>

class IPlugin;
class PluginContext;

class PluginManager : public QObject
{
    Q_OBJECT

public:
    struct PluginInfo
    {
        QString name;
        QString version;
        QString description;
        QString filePath;
        IPlugin* instance = nullptr;
        QPluginLoader* loader = nullptr;
        bool loaded = false;
    };

    explicit PluginManager(QObject* parent = nullptr);

    void loadPlugins(const QString& directory = QString());
    void unloadPlugins();

    QList<PluginInfo> plugins() const;
    int pluginCount() const;
    bool hasPlugin(const QString& name) const;

    QStringList pluginNames() const;
    QStringList loadedPluginNames() const;

    PluginContext* context() const;
    void setContext(PluginContext* context);

signals:
    void pluginLoaded(const QString& name);
    void pluginUnloaded(const QString& name);
    void pluginError(const QString& name, const QString& error);

private:
    QList<PluginInfo> m_plugins;
    PluginContext* m_context = nullptr;
    QString m_directory;

    void loadPlugin(const QString& filePath);
};
