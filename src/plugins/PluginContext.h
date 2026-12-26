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

#include <QObject>

class MainWindow;
class DocumentManager;
class Settings;
class PluginManager;

class PluginContext : public QObject
{
    Q_OBJECT

public:
    explicit PluginContext(QObject* parent = nullptr);

    MainWindow* mainWindow() const;
    void setMainWindow(MainWindow* mw);

    DocumentManager* documentManager() const;
    void setDocumentManager(DocumentManager* dm);

    Settings* settings() const;
    void setSettings(Settings* s);

    PluginManager* pluginManager() const;
    void setPluginManager(PluginManager* pm);

signals:
    void contextReady();

private:
    MainWindow* m_mainWindow = nullptr;
    DocumentManager* m_documentManager = nullptr;
    Settings* m_settings = nullptr;
    PluginManager* m_pluginManager = nullptr;
};
