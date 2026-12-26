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
#include "PluginContext.h"

PluginContext::PluginContext(QObject* parent) : QObject(parent) { }

MainWindow* PluginContext::mainWindow() const
{
    return m_mainWindow;
}

void PluginContext::setMainWindow(MainWindow* mw)
{
    m_mainWindow = mw;
}

DocumentManager* PluginContext::documentManager() const
{
    return m_documentManager;
}

void PluginContext::setDocumentManager(DocumentManager* dm)
{
    m_documentManager = dm;
}

Settings* PluginContext::settings() const
{
    return m_settings;
}

void PluginContext::setSettings(Settings* s)
{
    m_settings = s;
}

PluginManager* PluginContext::pluginManager() const
{
    return m_pluginManager;
}

void PluginContext::setPluginManager(PluginManager* pm)
{
    m_pluginManager = pm;
    emit contextReady();
}
