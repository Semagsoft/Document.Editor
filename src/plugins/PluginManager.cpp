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
#include "PluginManager.h"
#include "IPlugin.h"

#include <QCoreApplication>
#include <QDir>
#include <QFileInfo>
#include <QJsonObject>
#include <QLibrary>
#include <QMetaObject>

PluginManager::PluginManager(QObject* parent) : QObject(parent) { }

void PluginManager::loadPlugins(const QString& directory)
{
    m_directory = directory.isEmpty()
        ? QDir(QCoreApplication::applicationDirPath() + QStringLiteral("/plugins")).absolutePath()
        : directory;

    QDir pluginsDir(m_directory);
    if (!pluginsDir.exists())
    {
        qDebug() << "Plugin directory does not exist:" << m_directory;
        return;
    }

    const QStringList entries = pluginsDir.entryList(QDir::Files | QDir::NoDotAndDotDot);
    qDebug() << "Found" << entries.size() << "plugin files in" << m_directory;

    for (const QString& entry : entries)
    {
        QString filePath = pluginsDir.absoluteFilePath(entry);
        if (QLibrary::isLibrary(filePath))
            loadPlugin(filePath);
        else
            qWarning() << "Skipping non-plugin file:" << entry;
    }
}

void PluginManager::loadPlugin(const QString& filePath)
{
    qDebug() << "Loading plugin from:" << filePath;

    auto* loader = new QPluginLoader(filePath);

    // Verify the plugin declares the expected interface before executing any
    // plugin code. QPluginLoader::instance() would happily dlopen any library,
    // so this is the last checkpoint before running third-party code.
    const QJsonObject meta = loader->metaData();
    const QString iid = meta.value(QStringLiteral("IID")).toString();
    if (iid != QLatin1String(IPlugin_IID))
    {
        QString pluginName = QFileInfo(filePath).baseName();
        qWarning() << "Plugin refused: IID mismatch or missing for" << pluginName << "(got"
                   << (iid.isEmpty() ? QStringLiteral("<none>") : iid) << ")";
        emit pluginError(pluginName,
            tr("Plugin does not declare the expected interface (%1)")
                .arg(QLatin1String(IPlugin_IID)));
        delete loader;
        return;
    }

    // Verify the plugin's API version before running any plugin code. A
    // plugin compiled against a different IPlugin layout may share the IID
    // but crash inside the editor; the metadata JSON never executes.
    const QJsonObject metaDataBlock = meta.value(QStringLiteral("MetaData")).toObject();
    const int apiVersion = metaDataBlock.value(QStringLiteral("apiVersion")).toInt(-1);
    if (apiVersion != IPlugin::InterfaceVersion)
    {
        QString pluginName = QFileInfo(filePath).baseName();
        qWarning() << "Plugin refused: apiVersion mismatch for" << pluginName << "(expected"
                   << IPlugin::InterfaceVersion << ", got" << apiVersion << ")";
        emit pluginError(pluginName,
            tr("Plugin is built for a different API version (expected %1)")
                .arg(IPlugin::InterfaceVersion));
        delete loader;
        return;
    }

    QObject* instance = loader->instance();
    if (!instance)
    {
        QString pluginName = QFileInfo(filePath).baseName();
        qWarning() << "Failed to load plugin" << pluginName << ":" << loader->errorString();
        emit pluginError(pluginName, loader->errorString());
        loader->unload();
        delete loader;
        return;
    }

    IPlugin* plugin = qobject_cast<IPlugin*>(instance);
    if (!plugin)
    {
        QString pluginName = QFileInfo(filePath).baseName();
        qWarning() << "Loaded object is not a valid plugin:" << pluginName;
        emit pluginError(pluginName, tr("Not a valid plugin"));
        loader->unload();
        delete loader;
        return;
    }

    // Second line of defense: a plugin that was gated in above but reports
    // a different interface version is refused as well (covers builds that
    // set apiVersion correctly but were compiled against a different header).
    if (plugin->interfaceVersion() != IPlugin::InterfaceVersion)
    {
        QString pluginName = QFileInfo(filePath).baseName();
        qWarning() << "Plugin refused: interfaceVersion mismatch for" << pluginName;
        emit pluginError(pluginName,
            tr("Plugin is built for a different API version (expected %1)")
                .arg(IPlugin::InterfaceVersion));
        loader->unload();
        delete loader;
        return;
    }

    if (hasPlugin(plugin->name()))
    {
        // Refuse duplicates — a second plugin with the same name would
        // double-register menus/shortcuts.
        qWarning() << "Plugin refused (duplicate name):" << plugin->name();
        emit pluginError(plugin->name(), tr("A plugin with this name is already loaded"));
        loader->unload();
        delete loader;
        return;
    }

    qDebug() << "Plugin metadata - Name:" << plugin->name() << "Version:" << plugin->version()
             << "Description:" << plugin->description();

    if (!plugin->initialize(m_context))
    {
        qWarning() << "Plugin initialization failed:" << plugin->name();
        emit pluginError(plugin->name(), tr("Plugin failed to initialize"));
        loader->unload();
        delete loader;
        return;
    }

    PluginInfo info;
    info.name = plugin->name();
    info.version = plugin->version();
    info.description = plugin->description();
    info.filePath = filePath;
    info.instance = plugin;
    info.loader = loader;
    info.loaded = true;

    m_plugins.append(info);
    qDebug() << "Successfully loaded plugin:" << info.name;
    emit pluginLoaded(info.name);
}

PluginContext* PluginManager::context() const
{
    return m_context;
}

void PluginManager::setContext(PluginContext* context)
{
    m_context = context;
}

void PluginManager::unloadPlugins()
{
    // Unload in reverse load order so dependents shut down before their
    // dependencies.
    if (m_plugins.isEmpty())
        return;
    for (auto it = m_plugins.end() - 1; it >= m_plugins.begin(); --it)
    {
        if (it->instance)
            it->instance->shutdown();
        emit pluginUnloaded(it->name);
        if (it->loader)
        {
            if (!it->loader->unload())
                qWarning() << "Plugin could not be unloaded:" << it->name
                           << it->loader->errorString();
            delete it->loader;
        }
    }
    m_plugins.clear();
}

QList<PluginManager::PluginInfo> PluginManager::plugins() const
{
    return m_plugins;
}

int PluginManager::pluginCount() const
{
    return m_plugins.size();
}

bool PluginManager::hasPlugin(const QString& name) const
{
    for (const auto& p : m_plugins)
    {
        if (p.name == name)
            return true;
    }
    return false;
}

QStringList PluginManager::pluginNames() const
{
    QStringList names;
    for (const auto& p : m_plugins)
        names.append(p.name);
    return names;
}

QStringList PluginManager::loadedPluginNames() const
{
    QStringList names;
    for (const auto& p : m_plugins)
    {
        if (p.loaded)
            names.append(p.name);
    }
    return names;
}
