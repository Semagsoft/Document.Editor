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

#include <QString>
#include <QtPlugin>

class PluginContext;

class IPlugin
{
public:
    // Bumped whenever the plugin API/ABI changes. New plugins must declare
    // "apiVersion": <this value> in their metadata JSON; PluginManager
    // refuses plugins whose apiVersion does not match, before any plugin
    // code runs. Plugins compiled against a newer header report it via
    // interfaceVersion() as a second line of defense.
    static constexpr int InterfaceVersion = 1;

    virtual ~IPlugin() = default;

    virtual QString name() const = 0;
    virtual QString version() const = 0;
    virtual QString description() const = 0;
    virtual bool initialize(PluginContext* context) = 0;
    virtual void shutdown() = 0;
    virtual int interfaceVersion() const { return InterfaceVersion; }
};

#define IPlugin_IID "org.semagsoft.DocumentEditor.IPlugin"
Q_DECLARE_INTERFACE(IPlugin, IPlugin_IID)
