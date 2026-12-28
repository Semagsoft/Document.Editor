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

#include <QApplication>
#include <QStringList>
#include <memory>

class Settings;
class DocumentManager;
class DocumentService;
class ThemeManager;
class PluginManager;
class PluginContext;
class SpellChecker;
#ifdef Document_Editor_HAVE_TTS
class QTextToSpeech;
#endif

// Application owns the app-wide shared managers (settings, documents, theme,
// plugins, spell checker) so they outlive any individual document window.
// Multiple QMainWindow instances (primary + tear-off) share these managers
// and only duplicate their UI chrome (QMdiArea, ribbon, status bar).
class Application : public QApplication
{
    Q_OBJECT

public:
    Application(int& argc, char** argv);
    ~Application() override;

    Settings* settings() const;

    DocumentManager* docManager() const;
    DocumentService* docService() const;
    ThemeManager* themeManager() const;
    PluginManager* pluginManager() const;
    PluginContext* pluginContext() const;
    std::shared_ptr<SpellChecker> spellChecker() const;
#ifdef Document_Editor_HAVE_TTS
    QTextToSpeech* tts() const;
#endif

    QStringList startupFiles() const;

private:
    Settings* m_settings = nullptr;
    DocumentManager* m_docManager = nullptr;
    DocumentService* m_docService = nullptr;
    ThemeManager* m_themeManager = nullptr;
    PluginManager* m_pluginManager = nullptr;
    PluginContext* m_pluginContext = nullptr;
    std::shared_ptr<SpellChecker> m_spellChecker;
#ifdef Document_Editor_HAVE_TTS
    QTextToSpeech* m_tts = nullptr;
#endif
    QStringList m_startupFiles;
};
