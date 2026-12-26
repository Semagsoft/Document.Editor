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
****************************************************************************/

#pragma once

#include "plugins/IPlugin.h"
#include <QObject>
#include <QtPlugin>

// Plugin whose metadata JSON declares apiVersion 99, intentionally mismatching
// IPlugin::InterfaceVersion (1). PluginManager must refuse it before any
// plugin code runs.
class MismatchedApiVersionPlugin : public QObject, public IPlugin
{
    Q_OBJECT
    Q_PLUGIN_METADATA(IID "org.semagsoft.DocumentEditor.IPlugin" FILE "mismatchedplugin.json")
    Q_INTERFACES(IPlugin)

public:
    QString name() const override;
    QString version() const override;
    QString description() const override;
    bool initialize(PluginContext* context) override;
    void shutdown() override;
};
