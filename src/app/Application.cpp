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
#include "Application.h"
#include "Settings.h"

#include "editor/DocumentManager.h"
#include "mainwindow/ThemeManager.h"
#include "plugins/PluginContext.h"
#include "plugins/PluginManager.h"
#include "services/DocumentService.h"
#include "utils/SpellChecker.h"

#ifdef Document_Editor_HAVE_TTS
#include <QTextToSpeech>
#endif

#include <QStyleFactory>

Application::Application(int& argc, char** argv) : QApplication(argc, argv)
{
    setApplicationName(QStringLiteral("Document.Editor"));
    setOrganizationName(QStringLiteral("Semagsoft"));
    setApplicationVersion(QStringLiteral(APP_VERSION));
    setOrganizationDomain(QStringLiteral("com.Semagsoft"));

    // Wayland app-id / desktop entry name shown by the compositor (e.g. Hyprland)
    // and used for window matching. Without this Qt auto-derives a mangled id from
    // the organization/application strings (e.g. "Semagsoft.com.Document").
    setDesktopFileName(QStringLiteral("com.Semagsoft.Document.Editor"));

    QStyle* style = QStyleFactory::create(QStringLiteral("Fusion"));
    if (style)
        setStyle(style);

    m_settings = new Settings(this);

    // App-wide shared managers (owned by Application, outlive any window).
    m_docManager = new DocumentManager(this);
    m_themeManager = new ThemeManager(this);
    m_docService = new DocumentService(m_docManager, nullptr);
    m_pluginManager = new PluginManager(this);
    m_pluginContext = new PluginContext(this);
    m_pluginContext->setDocumentManager(m_docManager);
    m_pluginContext->setSettings(m_settings);
    m_pluginContext->setPluginManager(m_pluginManager);
    m_pluginManager->setContext(m_pluginContext);
    m_spellChecker = std::make_shared<SpellChecker>();
#ifdef Document_Editor_HAVE_TTS
    m_tts = new QTextToSpeech(this);
#endif

    for (int i = 1; i < argc; ++i)
        m_startupFiles.append(QString::fromLocal8Bit(argv[i]));
}

Application::~Application()
{
    if (m_settings)
        m_settings->save();
}

Settings* Application::settings() const
{
    return m_settings;
}

DocumentManager* Application::docManager() const
{
    return m_docManager;
}

DocumentService* Application::docService() const
{
    return m_docService;
}

ThemeManager* Application::themeManager() const
{
    return m_themeManager;
}

PluginManager* Application::pluginManager() const
{
    return m_pluginManager;
}

PluginContext* Application::pluginContext() const
{
    return m_pluginContext;
}

std::shared_ptr<SpellChecker> Application::spellChecker() const
{
    return m_spellChecker;
}

#ifdef Document_Editor_HAVE_TTS
QTextToSpeech* Application::tts() const
{
    return m_tts;
}
#endif

QStringList Application::startupFiles() const
{
    return m_startupFiles;
}
