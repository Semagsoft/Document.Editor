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

#include <QDateTime>
#include <QList>
#include <QMainWindow>
#include <QPointer>
#include <QTextEdit>
#include <memory>

#include "ThemeManager.h"

class QMdiArea;
class QTimer;

class ActionManager;
class DocumentService;
class Settings;
class StatusBarManager;
class DocumentManager;
class DocumentEditor;
class DocumentTab;
class PluginManager;
class PluginContext;
class SpellChecker;
class RibbonBar;
#ifdef Document_Editor_HAVE_TTS
class QTextToSpeech;
#endif

class MainWindow : public QMainWindow
{
    Q_OBJECT

public:
    explicit MainWindow(QWidget* parent = nullptr);
    ~MainWindow() override;

    void closeCurrentDocument();
    void closeAllDocuments();
    void closeAllButCurrent();

    void openFile(const QString& filePath);

    Settings* settings() const;
    StatusBarManager* statusBarManager() const;

    ActionManager* actionManager() const;

protected:
    void closeEvent(QCloseEvent* event) override;

private:
    void createCentralArea();
    void createRibbonBar();
    void createStatusBar();

    void connectActions();
    void connectFileActions();
    void connectEditActions();
    void connectFormatActions();
    void connectInsertActions();
    void connectPageLayoutActions();
    void connectReviewActions();
    void connectViewActions();
    void connectHelpActions();
    void connectDocumentSignals();
    void connectEditorActionSignals(DocumentEditor* editor);
    void loadSettings();
    void saveSettings();
    void applyTabSettings();
    void applyRulerToTabs();
    void applyEditorSettings(DocumentEditor* editor);
    void applyTtsSettings();
    void applyTheme(ThemeManager::Theme theme);
    void rebuildRecentFilesMenu();

    // UX / polish
    void updateWindowTitle();
    void updateStatusBarWordCount();
    void showFindHighlight(const QString& text, bool matchCase, bool wholeWord);
    void clearFindHighlight();
    void showKeyboardShortcuts();
    void showWelcomeDialog();

    // Autosave / recovery
    QString recoveryPath() const;
    void saveRecoveryFile(DocumentEditor* editor);
    void clearRecoveryFile(DocumentEditor* editor);
    void saveAllRecoveryFiles();
    void restartAutosaveTimer();
    void checkRecoveryOnStartup();
    void updateAutosaveStatus();

    DocumentEditor* currentEditor() const;

    // Core widgets
    QMdiArea* m_mdiArea = nullptr;
    RibbonBar* m_ribbonBar = nullptr;

    // Managers
    ActionManager* m_actionManager = nullptr;
    DocumentService* m_docService = nullptr;
    ThemeManager* m_themeManager = nullptr;
    StatusBarManager* m_statusBarManager = nullptr;
    DocumentManager* m_docManager = nullptr;
    PluginManager* m_pluginManager = nullptr;
    PluginContext* m_pluginContext = nullptr;
    std::shared_ptr<SpellChecker> m_spellChecker;
#ifdef Document_Editor_HAVE_TTS
    QTextToSpeech* m_tts = nullptr;
#endif

    Settings* m_settings = nullptr;

    QTimer* m_zoomDebounceTimer = nullptr;
    QTimer* m_autosaveTimer = nullptr;
    qreal m_zoomPendingLevel = 1.0;
    QPointer<DocumentEditor> m_zoomPendingEditor;
    QPointer<DocumentEditor> m_actionSignalsEditor;
    QPointer<DocumentTab> m_contextTab;

    // Find / replace live highlight
    QList<QTextEdit::ExtraSelection> m_findSelections;

    // Autosave indicator
    QDateTime m_lastAutosaveTime;
};
