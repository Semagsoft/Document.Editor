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
#include "MainWindow.h"
#include "ActionManager.h"
#include "StatusBarManager.h"
#include "ThemeManager.h"
#include "app/Application.h"
#include "app/Settings.h"
#include "editor/DocumentEditor.h"
#include "editor/DocumentManager.h"
#include "editor/DocumentTab.h"
#include "services/DocumentService.h"
#include "services/InsertService.h"

#include <QAbstractItemView>
#include <QClipboard>
#include <QCloseEvent>
#include <QColor>
#include <QColorDialog>
#include <QComboBox>
#include <QCryptographicHash>
#include <QDesktopServices>
#include <QDialog>
#include <QDialogButtonBox>
#include <QDir>
#include <QFileInfo>
#include <QFontDialog>
#include <QHBoxLayout>
#include <QHeaderView>
#include <QImage>
#include <QInputDialog>
#include <QKeyEvent>
#include <QLabel>
#include <QListWidget>
#include <QMdiArea>
#include <QMenuBar>
#include <QMessageBox>
#include <QPointer>
#include <QPushButton>
#include <QCheckBox>
#include <QSlider>
#include <QStandardPaths>
#include <QStatusBar>
#include <QTableWidget>
#include <QTimer>
#include <QToolBar>
#include <QUrl>
#include <QVBoxLayout>

#include "dialogs/AboutDialog.h"
#include "dialogs/FindDialog.h"
#include "dialogs/GoToLineDialog.h"
#include "dialogs/LineSpacingDialog.h"
#include "dialogs/OptionsDialog.h"
#include "dialogs/ReplaceDialog.h"
#include "dialogs/SpellCheckDialog.h"

#include "converters/XamlConverter.h"
#include "plugins/PluginContext.h"
#include "plugins/PluginManager.h"
#include "utils/NetworkUtils.h"
#include "utils/SpellChecker.h"
#include "utils/TextUtils.h"
#include "widgets/RibbonBar.h"
#ifdef Document_Editor_HAVE_TTS
#include <QTextToSpeech>
#endif

static QTextDocument::FindFlags buildFindFlags(
    bool matchCase, bool wholeWord = false, bool backward = false)
{
    QTextDocument::FindFlags flags;
    if (matchCase)
        flags |= QTextDocument::FindCaseSensitively;
    if (wholeWord)
        flags |= QTextDocument::FindWholeWords;
    if (backward)
        flags |= QTextDocument::FindBackward;
    return flags;
}

MainWindow::MainWindow(QWidget* parent) : QMainWindow(parent)
{
    auto* app = qobject_cast<Application*>(QApplication::instance());
    m_settings = app ? app->settings() : new Settings(this);

    m_themeManager = new ThemeManager(this);

    setWindowTitle(QStringLiteral("Document.Editor"));
    setMinimumSize(800, 600);
    resize(1200, 800);

    createCentralArea();

    m_actionManager = new ActionManager(this);
    m_actionManager->setupActions(this);

    // The ribbon replaces the traditional menu bar and toolbars.
    createRibbonBar();

    createStatusBar();

    m_docManager = new DocumentManager(m_mdiArea, this, this);

    m_docService = new DocumentService(m_docManager, this);

    connect(m_docService, &DocumentService::documentOpened, this, [this](const QString& path) {
        if (!path.isEmpty())
            m_settings->addRecentFile(path);
        connectEditorActionSignals(currentEditor());
        m_actionManager->updateEditorActions(currentEditor(), m_docManager, m_statusBarManager);
        applyEditorSettings(currentEditor());
        applyRulerToTabs();
    });
    connect(m_docService,
        &DocumentService::statusMessage,
        this,
        [this](const QString& msg, int timeout) { statusBar()->showMessage(msg, timeout); });

    m_actionManager->showRulerAction()->setChecked(m_settings->showRuler());

    connectActions();
    loadSettings();

    // Startup dialog
    if (m_settings->showStartupDialog())
    {
        QStringList recent = m_settings->recentFiles();
        if (!recent.isEmpty())
        {
            statusBar()->showMessage(
                tr("Welcome back! Recent files are available under File > Recent Files"), 5000);
        }
    }

    // Check for updates on startup
    if (m_settings->checkForUpdatesOnStartup())
    {
        auto* netUtils = new NetworkUtils(this);
        QPointer<NetworkUtils> safeNet(netUtils);
        connect(netUtils,
            &NetworkUtils::updateAvailable,
            this,
            [this, safeNet](const QString& version, const QString& /*url*/) {
                if (safeNet)
                    safeNet->deleteLater();
                statusBar()->showMessage(
                    tr("Version %1 is available. Go to Help > Check for Updates.").arg(version),
                    8000);
            });
        connect(netUtils, &NetworkUtils::upToDate, netUtils, &QObject::deleteLater);
        connect(netUtils, &NetworkUtils::updateCheckError, netUtils, &QObject::deleteLater);
        netUtils->checkForUpdates(QApplication::applicationVersion());
    }

    // Plugin system
    m_pluginManager = new PluginManager(this);
    m_pluginContext = new PluginContext(this);
    m_pluginContext->setMainWindow(this);
    m_pluginContext->setDocumentManager(m_docManager);
    m_pluginContext->setSettings(m_settings);
    m_pluginManager->setContext(m_pluginContext);
    m_pluginContext->setPluginManager(m_pluginManager);
    if (m_settings->pluginsEnabled())
        m_pluginManager->loadPlugins();

    // Spell checker
    m_spellChecker = std::make_shared<SpellChecker>();

    // Text-to-speech
#ifdef Document_Editor_HAVE_TTS
    m_tts = new QTextToSpeech(this);
    applyTtsSettings();
#endif

    // Zoom debounce timer
    m_zoomDebounceTimer = new QTimer(this);
    m_zoomDebounceTimer->setSingleShot(true);
    m_zoomDebounceTimer->setInterval(50);
    connect(m_zoomDebounceTimer, &QTimer::timeout, this, [this]() {
        int pct = qRound(m_zoomPendingLevel * 100.0);
        if (auto* e = m_zoomPendingEditor.data())
            e->setZoomLevel(m_zoomPendingLevel);
        auto* slider = m_actionManager->zoomSlider();
        slider->blockSignals(true);
        slider->setValue(pct);
        slider->blockSignals(false);
        m_actionManager->zoomLabel()->setText(QStringLiteral(" %1%").arg(pct));
        m_statusBarManager->setZoomLevel(pct);
        applyRulerToTabs();
    });

    // Autosave timer
    m_autosaveTimer = new QTimer(this);
    m_autosaveTimer->setSingleShot(false);
    connect(m_autosaveTimer, &QTimer::timeout, this, &MainWindow::saveAllRecoveryFiles);
    connect(m_settings, &Settings::settingsChanged, this, &MainWindow::restartAutosaveTimer);
    connect(m_settings, &Settings::settingsChanged, this, &MainWindow::updateAutosaveStatus);
    restartAutosaveTimer();

    // Recovery check on startup
    checkRecoveryOnStartup();

    // Startup behavior: create/open per settings (unless files were passed on the CLI)
    const bool hasStartupFiles = app && !app->startupFiles().isEmpty();
    if (!hasStartupFiles)
    {
        // Welcome page: when there are recent files and the startup dialog is
        // enabled, show them up front for quick access instead of jumping
        // straight into a blank document.
        if (m_settings->showStartupDialog() && !m_settings->recentFiles().isEmpty())
        {
            QTimer::singleShot(0, this, [this]() { showWelcomeDialog(); });
        }
        else if (m_settings->startupMode() == 0)
        {
            QTimer::singleShot(0, this, [this]() { m_docService->newDocument(); });
        }
        else if (m_settings->startupMode() == 1)
        {
            QTimer::singleShot(0, this, [this]() { m_docService->openDocument(); });
        }
    }

    updateWindowTitle();
    updateAutosaveStatus();
}

MainWindow::~MainWindow()
{
    // Destroy editors (and their highlighters) before the spell checker they reference.
    if (m_mdiArea)
        qDeleteAll(m_mdiArea->subWindowList());
    if (m_pluginManager)
        m_pluginManager->unloadPlugins();
}

ActionManager* MainWindow::actionManager() const
{
    return m_actionManager;
}

Settings* MainWindow::settings() const
{
    return m_settings;
}

StatusBarManager* MainWindow::statusBarManager() const
{
    return m_statusBarManager;
}

DocumentEditor* MainWindow::currentEditor() const
{
    return m_docManager->activeEditor();
}

void MainWindow::openFile(const QString& filePath)
{
    if (!filePath.isEmpty())
        m_docService->openDocument(filePath);
}

void MainWindow::applyRulerToTabs()
{
    const RulerWidget::Unit unit =
        m_settings->rulerMeasurement() == 1 ? RulerWidget::Centimeters : RulerWidget::Inches;
    const bool visible = m_actionManager->showRulerAction()->isChecked();
    for (DocumentTab* tab : m_docManager->allTabs())
    {
        tab->setRulerVisible(visible);
        tab->setRulerUnit(unit);
        tab->syncRuler();
    }
}

void MainWindow::applyEditorSettings(DocumentEditor* editor)
{
    if (!editor)
        return;
    editor->setSpellChecker(m_spellChecker);
    editor->setSpellCheckEnabled(m_settings->spellCheckEnabled());
    if (editor->document()->toPlainText().isEmpty())
    {
        QFont f = m_settings->defaultFont();
        if (f.family().isEmpty())
            f = QFont(QStringLiteral("Segoe UI"));
        if (f.pointSizeF() <= 0)
            f.setPointSizeF(m_settings->defaultFontSize());
        editor->setBaseFont(f);
    }
}

void MainWindow::applyTtsSettings()
{
#ifdef Document_Editor_HAVE_TTS
    if (!m_tts)
        return;
    const QList<QVoice> voices = m_tts->availableVoices();
    const int idx = m_settings->ttsVoice() - 1;
    if (idx >= 0 && idx < voices.size())
        m_tts->setVoice(voices.at(idx));
    m_tts->setRate(m_settings->ttsSpeed() / 10.0);
#endif
}

void MainWindow::applyTheme(ThemeManager::Theme theme)
{
    m_themeManager->setTheme(theme);
    m_settings->setTheme(static_cast<int>(theme));
    const QList<QPair<ThemeManager::Theme, QAction*>> themeActions = {
        {ThemeManager::Office2010Blue, m_actionManager->themeOffice2010Action()},
        {ThemeManager::Office2010Silver, m_actionManager->themeOffice2010SilverAction()},
        {ThemeManager::Office2010Black, m_actionManager->themeOffice2010BlackAction()},
        {ThemeManager::Office2013, m_actionManager->themeOffice2013Action()},
        {ThemeManager::Windows8, m_actionManager->themeWindows8Action()},
        {ThemeManager::Dark, m_actionManager->themeDarkAction()},
    };
    for (const auto& pair : themeActions)
        pair.second->setChecked(pair.first == theme);
}

void MainWindow::createCentralArea()
{
    m_mdiArea = new QMdiArea(this);
    // Paint the theme background (stylesheet `QMdiArea { background }` needs
    // WA_StyledBackground; auto-fill covers the rest under glass mode).
    m_mdiArea->setAttribute(Qt::WA_StyledBackground, true);
    m_mdiArea->setAutoFillBackground(true);
    m_mdiArea->setViewMode(QMdiArea::TabbedView);
    m_mdiArea->setTabsMovable(true);
    m_mdiArea->setDocumentMode(true);

    applyTabSettings();

    connect(m_mdiArea, &QMdiArea::subWindowActivated, this, [this]() {
        m_actionManager->updateEditorActions(currentEditor(), m_docManager, m_statusBarManager);
    });
    setCentralWidget(m_mdiArea);
}

void MainWindow::applyTabSettings()
{
    m_mdiArea->setTabPosition(static_cast<QTabWidget::TabPosition>(m_settings->tabPlacement()));
    m_mdiArea->setTabShape(
        m_settings->tabSizeMode() == 0 ? QTabWidget::Rounded : QTabWidget::Triangular);
    // Close-button mode: 0 = all tabs, 1 = active tab, 2 = none.
    // QMdiArea has no per-tab close API, so "all" and "active" both enable them.
    m_mdiArea->setTabsClosable(m_settings->tabCloseButtonMode() != 2);
}

void MainWindow::createStatusBar()
{
    m_statusBarManager = new StatusBarManager(statusBar(), this);
}

void MainWindow::createRibbonBar()
{
    // The ribbon replaces the menu bar entirely.
    menuBar()->hide();

    m_ribbonBar = new RibbonBar(m_actionManager, this);

    // QMainWindow does not allow inserting a widget between the menu bar and
    // the central widget, so re-wrap: place the ribbon above the existing
    // central widget (the MDI area) inside a new container.
    QWidget* existingCentral = centralWidget();
    if (!existingCentral)
        return;

    auto* container = new QWidget(this);
    // Theme-colored background behind ribbon + MDI area (see RibbonBar:
    // with glass enabled, unpainted surfaces must not show through).
    container->setAutoFillBackground(true);
    auto* containerLayout = new QVBoxLayout(container);
    containerLayout->setContentsMargins(0, 0, 0, 0);
    containerLayout->setSpacing(0);
    containerLayout->addWidget(m_ribbonBar);

    existingCentral->setParent(nullptr);
    containerLayout->addWidget(existingCentral);

    setCentralWidget(container);
}

void MainWindow::connectActions()
{
    connectFileActions();
    connectEditActions();
    connectFormatActions();
    connectInsertActions();
    connectPageLayoutActions();
    connectReviewActions();
    connectViewActions();
    connectHelpActions();
    connectDocumentSignals();
}

void MainWindow::connectFileActions()
{
    connect(m_actionManager->newAction(),
        &QAction::triggered,
        m_docService,
        &DocumentService::newDocument);
    connect(m_actionManager->openAction(), &QAction::triggered, this, [this]() {
        m_docService->openDocument();
    });
    connect(m_actionManager->closeAction(),
        &QAction::triggered,
        this,
        &MainWindow::closeCurrentDocument);
    connect(m_actionManager->closeAllAction(),
        &QAction::triggered,
        this,
        &MainWindow::closeAllDocuments);
    connect(m_actionManager->closeAllButThisAction(),
        &QAction::triggered,
        this,
        &MainWindow::closeAllButCurrent);
    connect(m_actionManager->saveAction(), &QAction::triggered, this, [this]() {
        m_docManager->saveDocument();
    });
    connect(m_actionManager->saveAsAction(), &QAction::triggered, this, [this]() {
        m_docManager->saveDocumentAs();
    });
    connect(m_actionManager->saveCopyAction(), &QAction::triggered, this, [this]() {
        m_docManager->saveDocumentCopy();
    });
    connect(m_actionManager->saveAllAction(), &QAction::triggered, this, [this]() {
        m_docManager->saveAllDocuments();
    });
    connect(m_actionManager->exitAction(), &QAction::triggered, this, &QWidget::close);

    connect(m_actionManager->importFtpAction(),
        &QAction::triggered,
        m_docService,
        &DocumentService::importFtp);
    connect(m_actionManager->importArchiveAction(),
        &QAction::triggered,
        m_docService,
        &DocumentService::importArchive);
    connect(m_actionManager->importImageAction(),
        &QAction::triggered,
        m_docService,
        &DocumentService::importImage);

    connect(m_actionManager->exportHtmlAction(),
        &QAction::triggered,
        m_docService,
        &DocumentService::exportHtml);
    connect(m_actionManager->exportEmailAction(),
        &QAction::triggered,
        m_docService,
        &DocumentService::exportEmail);
    connect(m_actionManager->exportFtpAction(),
        &QAction::triggered,
        m_docService,
        &DocumentService::exportFtp);
    connect(m_actionManager->exportPdfAction(),
        &QAction::triggered,
        m_docService,
        &DocumentService::exportPdf);
    connect(m_actionManager->exportArchiveAction(),
        &QAction::triggered,
        m_docService,
        &DocumentService::exportArchive);
    connect(m_actionManager->exportImageAction(),
        &QAction::triggered,
        m_docService,
        &DocumentService::exportImage);
    connect(m_actionManager->exportSoundAction(),
        &QAction::triggered,
        m_docService,
        &DocumentService::exportSound);

    connect(m_actionManager->printAction(),
        &QAction::triggered,
        m_docService,
        &DocumentService::printDocument);
    connect(m_actionManager->pageSetupAction(),
        &QAction::triggered,
        m_docService,
        &DocumentService::pageSetup);

    connect(m_actionManager->revertAction(),
        &QAction::triggered,
        m_docService,
        &DocumentService::revertDocument);

    connect(m_actionManager->optionsAction(), &QAction::triggered, this, [this]() {
        OptionsDialog dlg(m_settings, this);
        if (dlg.exec() == QDialog::Accepted)
        {
            m_settings->save();
            int themeIdx = m_settings->theme();
            if (themeIdx >= ThemeManager::Office2010Blue && themeIdx <= ThemeManager::Dark)
                applyTheme(static_cast<ThemeManager::Theme>(themeIdx));
            applyTabSettings();
            applyRulerToTabs();
            applyEditorSettings(currentEditor());
            applyTtsSettings();
            rebuildRecentFilesMenu();
            m_actionManager->updateEditorActions(currentEditor(), m_docManager, m_statusBarManager);
        }
    });
    connect(m_settings, &Settings::recentFilesChanged, this, &MainWindow::rebuildRecentFilesMenu);
}

void MainWindow::connectEditActions()
{
    connect(m_actionManager->undoAction(), &QAction::triggered, this, [this]() {
        if (auto* e = currentEditor())
            e->undo();
    });
    connect(m_actionManager->redoAction(), &QAction::triggered, this, [this]() {
        if (auto* e = currentEditor())
            e->redo();
    });
    connect(m_actionManager->cutAction(), &QAction::triggered, this, [this]() {
        if (auto* e = currentEditor())
            e->cut();
    });
    connect(m_actionManager->copyAction(), &QAction::triggered, this, [this]() {
        if (auto* e = currentEditor())
            e->copy();
    });
    connect(m_actionManager->pasteAction(), &QAction::triggered, this, [this]() {
        if (auto* e = currentEditor())
            e->paste();
    });
    connect(m_actionManager->pasteTextAction(), &QAction::triggered, this, [this]() {
        if (auto* e = currentEditor())
        {
            QString text = QApplication::clipboard()->text();
            if (!text.isEmpty())
            {
                QTextCursor cursor = e->textCursor();
                cursor.insertText(text);
                e->setTextCursor(cursor);
            }
        }
    });
    connect(m_actionManager->pasteImageAction(), &QAction::triggered, this, [this]() {
        if (auto* e = currentEditor())
        {
            QImage img = QApplication::clipboard()->image();
            if (!img.isNull())
            {
                QTextCursor cursor = e->textCursor();
                cursor.insertImage(img);
                e->setTextCursor(cursor);
            }
        }
    });
    connect(m_actionManager->deleteAction(), &QAction::triggered, this, [this]() {
        if (auto* e = currentEditor())
        {
            QTextCursor c = e->textCursor();
            c.removeSelectedText();
            e->setTextCursor(c);
        }
    });
    connect(m_actionManager->selectAllAction(), &QAction::triggered, this, [this]() {
        if (auto* e = currentEditor())
            e->selectAll();
    });
    connect(m_actionManager->findAction(), &QAction::triggered, this, [this]() {
        if (!currentEditor())
            return;
        FindDialog dlg(this);
        connect(&dlg,
            &FindDialog::findNext,
            this,
            [this](const QString& text, bool matchCase, bool wholeWord) {
                currentEditor()->find(text, buildFindFlags(matchCase, wholeWord));
            });
        connect(&dlg,
            &FindDialog::findPrevious,
            this,
            [this](const QString& text, bool matchCase, bool wholeWord) {
                currentEditor()->find(text, buildFindFlags(matchCase, wholeWord, true));
            });
        connect(&dlg, &FindDialog::searchTextChanged, this, [this, &dlg](const QString& text) {
            showFindHighlight(text, dlg.matchCase(), dlg.wholeWord());
        });
        connect(&dlg, &QObject::destroyed, this, &MainWindow::clearFindHighlight);
        dlg.exec();
    });
    connect(m_actionManager->replaceAction(), &QAction::triggered, this, [this]() {
        if (!currentEditor())
            return;
        ReplaceDialog dlg(this);
        connect(&dlg, &ReplaceDialog::findNext, this, [this](const QString& text, bool matchCase) {
            currentEditor()->find(text, buildFindFlags(matchCase));
        });
        connect(&dlg,
            &ReplaceDialog::replace,
            this,
            [this](const QString& find, const QString& replace, bool matchCase) {
                if (currentEditor()->find(find, buildFindFlags(matchCase)))
                {
                    QTextCursor cursor = currentEditor()->textCursor();
                    cursor.insertText(replace);
                    currentEditor()->setTextCursor(cursor);
                }
            });
        connect(&dlg,
            &ReplaceDialog::replaceAll,
            this,
            [this](const QString& find, const QString& replace, bool matchCase) {
                if (find.isEmpty())
                    return;
                const QTextDocument::FindFlags flags = buildFindFlags(matchCase);
                int count = 0;
                // Search forward from a moving position; after each replacement the
                // search continues at the end of the inserted text, so the replaced
                // text is never re-scanned (and empty replacements terminate).
                int pos = 0;
                while (pos < currentEditor()->document()->characterCount())
                {
                    QTextCursor cursor(currentEditor()->document());
                    cursor.setPosition(pos);
                    cursor = currentEditor()->document()->find(find, cursor, flags);
                    if (cursor.isNull())
                        break;
                    const int matchStart = cursor.selectionStart();
                    cursor.insertText(replace);
                    pos = matchStart + replace.length();
                    ++count;
                    if (count > 100000)
                        break;
                }
            });
        connect(&dlg, &ReplaceDialog::findTextChanged, this, [this, &dlg](const QString& text) {
            showFindHighlight(text, dlg.matchCase(), false);
        });
        connect(&dlg, &QObject::destroyed, this, &MainWindow::clearFindHighlight);
        dlg.exec();
    });
    connect(m_actionManager->goToAction(), &QAction::triggered, this, [this]() {
        if (!currentEditor())
            return;
        GoToLineDialog dlg(
            currentEditor()->selectedLineNumber(), currentEditor()->lineCount(), this);
        if (dlg.exec() == QDialog::Accepted)
            currentEditor()->goToLine(dlg.lineNumber());
    });
}

void MainWindow::connectFormatActions()
{
    connect(m_actionManager->boldAction(), &QAction::triggered, this, [this]() {
        if (auto* e = currentEditor())
            e->toggleBold();
    });
    connect(m_actionManager->italicAction(), &QAction::triggered, this, [this]() {
        if (auto* e = currentEditor())
            e->toggleItalic();
    });
    connect(m_actionManager->underlineAction(), &QAction::triggered, this, [this]() {
        if (auto* e = currentEditor())
            e->toggleUnderline();
    });
    connect(m_actionManager->strikethroughAction(), &QAction::triggered, this, [this]() {
        if (auto* e = currentEditor())
            e->toggleStrikethrough();
    });
    connect(m_actionManager->subscriptAction(), &QAction::triggered, this, [this]() {
        if (auto* e = currentEditor())
            e->toggleSubscript();
    });
    connect(m_actionManager->superscriptAction(), &QAction::triggered, this, [this]() {
        if (auto* e = currentEditor())
            e->toggleSuperscript();
    });
    connect(m_actionManager->clearFormattingAction(), &QAction::triggered, this, [this]() {
        if (auto* e = currentEditor())
            e->clearFormatting();
    });
    connect(m_actionManager->fontFaceAction(), &QAction::triggered, this, [this]() {
        if (auto* e = currentEditor())
        {
            bool ok = false;
            QFont font = QFontDialog::getFont(&ok, e->currentFont(), this);
            if (ok)
            {
                QTextCharFormat fmt;
                fmt.setFont(font);
                QTextCursor cursor = e->textCursor();
                cursor.mergeCharFormat(fmt);
                e->setTextCursor(cursor);
            }
        }
    });
    connect(m_actionManager->fontSizeAction(), &QAction::triggered, this, [this]() {
        if (auto* e = currentEditor())
        {
            bool ok = false;
            int size = QInputDialog::getInt(this,
                tr("Font Size"),
                tr("Size:"),
                qRound(e->currentFont().pointSizeF()),
                1,
                999,
                1,
                &ok);
            if (ok)
            {
                QTextCharFormat fmt;
                fmt.setFontPointSize(size);
                QTextCursor cursor = e->textCursor();
                cursor.mergeCharFormat(fmt);
                e->setTextCursor(cursor);
            }
        }
    });
    connect(m_actionManager->fontColorAction(), &QAction::triggered, this, [this]() {
        if (auto* e = currentEditor())
        {
            QColor color = QColorDialog::getColor(e->textColor(), this, tr("Font Color"));
            if (color.isValid())
            {
                QTextCharFormat fmt;
                fmt.setForeground(color);
                QTextCursor cursor = e->textCursor();
                cursor.mergeCharFormat(fmt);
                e->setTextCursor(cursor);
            }
        }
    });
    connect(m_actionManager->highlightColorAction(), &QAction::triggered, this, [this]() {
        if (auto* e = currentEditor())
        {
            QColor color =
                QColorDialog::getColor(e->textBackgroundColor(), this, tr("Highlight Color"));
            if (color.isValid())
            {
                QTextCharFormat fmt;
                fmt.setBackground(color);
                QTextCursor cursor = e->textCursor();
                cursor.mergeCharFormat(fmt);
                e->setTextCursor(cursor);
            }
        }
    });
    connect(m_actionManager->alignLeftAction(), &QAction::triggered, this, [this]() {
        if (auto* e = currentEditor())
            e->setParagraphAlignment(Qt::AlignLeft);
    });
    connect(m_actionManager->alignCenterAction(), &QAction::triggered, this, [this]() {
        if (auto* e = currentEditor())
            e->setParagraphAlignment(Qt::AlignCenter);
    });
    connect(m_actionManager->alignRightAction(), &QAction::triggered, this, [this]() {
        if (auto* e = currentEditor())
            e->setParagraphAlignment(Qt::AlignRight);
    });
    connect(m_actionManager->alignJustifyAction(), &QAction::triggered, this, [this]() {
        if (auto* e = currentEditor())
            e->setParagraphAlignment(Qt::AlignJustify);
    });
    connect(m_actionManager->bulletListAction(), &QAction::triggered, this, [this]() {
        if (auto* e = currentEditor())
            e->toggleBulletList();
    });
    connect(m_actionManager->numberListAction(), &QAction::triggered, this, [this]() {
        if (auto* e = currentEditor())
            e->toggleNumberList();
    });
    connect(m_actionManager->indentMoreAction(), &QAction::triggered, this, [this]() {
        if (auto* e = currentEditor())
            e->indentMore();
    });
    connect(m_actionManager->indentLessAction(), &QAction::triggered, this, [this]() {
        if (auto* e = currentEditor())
            e->indentLess();
    });
    connect(m_actionManager->lineSpacingAction(), &QAction::triggered, this, [this]() {
        if (!currentEditor())
            return;
        const auto blockFmt = currentEditor()->textCursor().blockFormat();
        const qreal lh = blockFmt.lineHeight();
        // Qt reports an unset line height as 0, not 100 (single spacing).
        const qreal current =
            (lh > 0 && blockFmt.lineHeightType() == QTextBlockFormat::ProportionalHeight)
            ? lh / 100.0
            : 1.0;
        LineSpacingDialog dlg(current, this);
        if (dlg.exec() == QDialog::Accepted)
            currentEditor()->setLineSpacing(dlg.lineSpacing());
    });
    connect(m_actionManager->changeCaseToUpperAction(), &QAction::triggered, this, [this]() {
        if (auto* e = currentEditor())
            e->toUpperCase();
    });
    connect(m_actionManager->changeCaseToLowerAction(), &QAction::triggered, this, [this]() {
        if (auto* e = currentEditor())
            e->toLowerCase();
    });
    connect(m_actionManager->changeCaseToTitleAction(), &QAction::triggered, this, [this]() {
        if (auto* e = currentEditor())
            e->toTitleCase();
    });
    connect(m_actionManager->changeCaseToSentenceAction(), &QAction::triggered, this, [this]() {
        if (auto* e = currentEditor())
            e->toSentenceCase();
    });
    connect(m_actionManager->changeCaseToggleAction(), &QAction::triggered, this, [this]() {
        if (auto* e = currentEditor())
            e->toToggleCase();
    });
    connect(m_actionManager->leftToRightAction(), &QAction::triggered, this, [this]() {
        if (auto* e = currentEditor())
            e->setTextDirection(Qt::LeftToRight);
    });
    connect(m_actionManager->rightToLeftAction(), &QAction::triggered, this, [this]() {
        if (auto* e = currentEditor())
            e->setTextDirection(Qt::RightToLeft);
    });

    connect(m_actionManager->fontCombo(),
        &QComboBox::currentTextChanged,
        this,
        [this](const QString& family) {
            if (m_actionManager->isUpdatingFont() || !currentEditor())
                return;
            QTextCharFormat fmt;
            fmt.setFontFamilies({family});
            QTextCursor cursor = currentEditor()->textCursor();
            cursor.mergeCharFormat(fmt);
            currentEditor()->setTextCursor(cursor);
        });
    connect(m_actionManager->fontSizeCombo(),
        &QComboBox::currentTextChanged,
        this,
        [this](const QString& text) {
            if (m_actionManager->isUpdatingFont() || !currentEditor())
                return;
            bool ok;
            qreal size = text.toDouble(&ok);
            if (ok && size > 0)
            {
                QTextCharFormat fmt;
                fmt.setFontPointSize(size);
                QTextCursor cursor = currentEditor()->textCursor();
                cursor.mergeCharFormat(fmt);
                currentEditor()->setTextCursor(cursor);
            }
        });
}

void MainWindow::connectInsertActions()
{
    connect(m_actionManager->insertTableAction(), &QAction::triggered, this, [this]() {
        if (auto* e = currentEditor())
            InsertService::insertTableInteractive(this, e);
    });
    connect(m_actionManager->insertImageAction(), &QAction::triggered, this, [this]() {
        if (auto* e = currentEditor())
            InsertService::insertImageInteractive(this, e);
    });
    connect(m_actionManager->insertShapeAction(), &QAction::triggered, this, [this]() {
        if (auto* e = currentEditor())
            InsertService::insertShapeInteractive(this, e);
    });
    connect(m_actionManager->insertChartAction(), &QAction::triggered, this, [this]() {
        if (auto* e = currentEditor())
            InsertService::insertChartInteractive(this, e);
    });
    connect(m_actionManager->insertLinkAction(), &QAction::triggered, this, [this]() {
        if (auto* e = currentEditor())
            InsertService::insertLinkInteractive(this, e);
    });
    connect(m_actionManager->insertSymbolAction(), &QAction::triggered, this, [this]() {
        if (auto* e = currentEditor())
            InsertService::insertSymbolInteractive(this, e);
    });
    connect(m_actionManager->insertHorizontalLineAction(), &QAction::triggered, this, [this]() {
        if (auto* e = currentEditor())
            InsertService::insertHorizontalLineInteractive(e);
    });
    connect(m_actionManager->insertDateAction(), &QAction::triggered, this, [this]() {
        if (auto* e = currentEditor())
            InsertService::insertDateInteractive(this, e);
    });
    connect(m_actionManager->insertTimeAction(), &QAction::triggered, this, [this]() {
        if (auto* e = currentEditor())
            InsertService::insertTimeInteractive(this, e);
    });
    connect(m_actionManager->insertVideoAction(), &QAction::triggered, this, [this]() {
        if (auto* e = currentEditor())
            InsertService::insertVideoInteractive(this, e);
    });
    connect(m_actionManager->insertHeaderAction(), &QAction::triggered, this, [this]() {
        if (auto* e = currentEditor())
            InsertService::insertHeader(e);
    });
    connect(m_actionManager->insertFooterAction(), &QAction::triggered, this, [this]() {
        if (auto* e = currentEditor())
            InsertService::insertFooter(e);
    });
}

void MainWindow::connectPageLayoutActions()
{
    connect(m_actionManager->pageSizeAction(), &QAction::triggered, this, [this]() {
        if (!currentEditor())
            return;
        qreal w = currentEditor()->pageWidth();
        qreal h = currentEditor()->pageHeight();
        bool ok;
        QString result = QInputDialog::getText(this,
            tr("Page Size"),
            tr("Width x Height (points):"),
            QLineEdit::Normal,
            QStringLiteral("%1 x %2").arg(w).arg(h),
            &ok);
        if (!ok)
            return;
        QStringList parts = result.split(QStringLiteral("x"), Qt::SkipEmptyParts);
        if (parts.size() == 2)
        {
            bool wOk = false, hOk = false;
            qreal w = parts[0].trimmed().toDouble(&wOk);
            qreal h = parts[1].trimmed().toDouble(&hOk);
            if (wOk && hOk && w > 0 && h > 0)
            {
                currentEditor()->setPageWidth(w);
                currentEditor()->setPageHeight(h);
            }
            else
            {
                QMessageBox::warning(
                    this, tr("Page Size"), tr("Invalid page size. Enter positive numbers."));
            }
        }
    });
    connect(m_actionManager->pageMarginsAction(), &QAction::triggered, this, [this]() {
        if (!currentEditor())
            return;
        QMarginsF m = currentEditor()->pageMargins();
        bool ok;
        QString result = QInputDialog::getText(this,
            tr("Page Margins"),
            tr("Left, Top, Right, Bottom (points):"),
            QLineEdit::Normal,
            QStringLiteral("%1, %2, %3, %4")
                .arg(m.left())
                .arg(m.top())
                .arg(m.right())
                .arg(m.bottom()),
            &ok);
        if (!ok)
            return;
        QStringList parts = result.split(QStringLiteral(","), Qt::SkipEmptyParts);
        if (parts.size() == 4)
        {
            bool ok = false;
            const qreal left = parts[0].trimmed().toDouble(&ok);
            if (!ok || left < 0)
            {
                QMessageBox::warning(
                    this, tr("Page Margins"), tr("Invalid margins. Enter non-negative numbers."));
                return;
            }
            qreal top = 0, right = 0, bottom = 0;
            top = parts[1].trimmed().toDouble(&ok);
            if (!ok || top < 0)
            {
                QMessageBox::warning(
                    this, tr("Page Margins"), tr("Invalid margins. Enter non-negative numbers."));
                return;
            }
            right = parts[2].trimmed().toDouble(&ok);
            if (!ok || right < 0)
            {
                QMessageBox::warning(
                    this, tr("Page Margins"), tr("Invalid margins. Enter non-negative numbers."));
                return;
            }
            bottom = parts[3].trimmed().toDouble(&ok);
            if (!ok || bottom < 0)
            {
                QMessageBox::warning(
                    this, tr("Page Margins"), tr("Invalid margins. Enter non-negative numbers."));
                return;
            }
            currentEditor()->setPageMargins(QMarginsF(left, top, right, bottom));
        }
    });
    connect(m_actionManager->pageOrientationAction(), &QAction::triggered, this, [this]() {
        if (auto* e = currentEditor())
            e->togglePageOrientation();
    });
    connect(m_actionManager->pageBackgroundAction(), &QAction::triggered, this, [this]() {
        if (!currentEditor())
            return;
        QColor color =
            QColorDialog::getColor(currentEditor()->pageBackground(), this, tr("Page Background"));
        if (color.isValid())
            currentEditor()->setPageBackground(color);
    });
}

void MainWindow::connectReviewActions()
{
    connect(m_actionManager->spellCheckAction(), &QAction::triggered, this, [this]() {
        if (!currentEditor())
            return;
        if (!m_settings->spellCheckEnabled())
        {
            QMessageBox::information(this,
                tr("Spell Check"),
                tr("Spell check is disabled. Enable it in Options > Editing."));
            return;
        }
        DocumentEditor* e = currentEditor();
        if (!m_spellChecker->hasDictionary())
        {
            QMessageBox::information(this,
                tr("Spell Check"),
                tr("Spell check is unavailable because no system dictionary was found.\n\n"
                   "Install a dictionary (e.g., /usr/share/dict/words) to enable spell checking."));
            return;
        }
        QString text = e->toPlainText();
        QStringList misspelled = m_spellChecker->findMisspelled(text);
        if (misspelled.isEmpty())
        {
            QMessageBox::information(this, tr("Spell Check"), tr("No misspellings found."));
        }
        else
        {
            SpellCheckDialog dlg(m_spellChecker.get(), misspelled, this);
            if (dlg.exec() == QDialog::Accepted)
            {
                const auto reps = dlg.replacements();
                for (const auto& rep : reps)
                {
                    if (rep.original.isEmpty())
                        continue;
                    QTextCursor cursor(e->document());
                    cursor.movePosition(QTextCursor::Start);
                    // Whole words only — a plain substring find would also
                    // rewrite the misspelling inside longer words.
                    const QTextDocument::FindFlags flags = QTextDocument::FindWholeWords;
                    cursor = e->document()->find(rep.original, cursor, flags);
                    int replaced = 0;
                    while (!cursor.isNull() && replaced < 1000)
                    {
                        cursor.insertText(rep.replacement);
                        ++replaced;
                        int pos = cursor.position();
                        cursor = e->document()->find(rep.original, cursor, flags);
                        if (!cursor.isNull() && cursor.position() == pos)
                            break;
                    }
                }
            }
        }
    });
    connect(m_actionManager->translateAction(), &QAction::triggered, this, [this]() {
        if (!currentEditor())
            return;
        QString text = currentEditor()->textCursor().selectedText();
        if (text.isEmpty())
            text = currentEditor()->toPlainText().left(500);
        if (text.isEmpty())
            return;
        QDesktopServices::openUrl(QUrl(
            QStringLiteral("https://translate.google.com/?text=") + QUrl::toPercentEncoding(text)));
    });
    connect(m_actionManager->wordCountAction(), &QAction::triggered, this, [this]() {
        if (!currentEditor())
            return;
        DocumentEditor* e = currentEditor();
        int wc = e->wordCount();
        int cc = e->toPlainText().size();
        int selected = e->textCursor().hasSelection() ? e->textCursor().selectedText().size() : 0;
        QMessageBox::information(this,
            tr("Word Count"),
            tr("Words: %1\nCharacters: %2\nSelected characters: %3").arg(wc).arg(cc).arg(selected));
    });
#ifdef Document_Editor_HAVE_TTS
    connect(m_actionManager->ttsAction(), &QAction::triggered, this, [this]() {
        if (!currentEditor())
            return;
        if (m_tts->state() == QTextToSpeech::Speaking)
        {
            m_tts->stop();
            m_actionManager->ttsAction()->setText(tr("Speak"));
            return;
        }
        QString text = currentEditor()->textCursor().selectedText();
        if (text.isEmpty())
            text = currentEditor()->toPlainText();
        if (!text.isEmpty())
        {
            m_tts->say(text);
            m_actionManager->ttsAction()->setText(tr("Stop"));
        }
    });
    connect(m_tts, &QTextToSpeech::stateChanged, this, [this](QTextToSpeech::State state) {
        if (state == QTextToSpeech::Ready || state == QTextToSpeech::Error)
            m_actionManager->ttsAction()->setText(tr("Speak"));
    });
#endif
}

void MainWindow::connectViewActions()
{
    connect(m_actionManager->showRulerAction(), &QAction::toggled, this, [this](bool checked) {
        m_settings->setShowRuler(checked);
        applyRulerToTabs();
    });
    connect(m_actionManager->showStatusBarAction(), &QAction::toggled, this, [this](bool checked) {
        statusBar()->setVisible(checked);
        m_settings->setShowStatusBar(checked);
    });
    connect(m_actionManager->themeOffice2010Action(), &QAction::triggered, this, [this]() {
        applyTheme(ThemeManager::Office2010Blue);
    });
    connect(m_actionManager->themeOffice2010SilverAction(), &QAction::triggered, this, [this]() {
        applyTheme(ThemeManager::Office2010Silver);
    });
    connect(m_actionManager->themeOffice2010BlackAction(), &QAction::triggered, this, [this]() {
        applyTheme(ThemeManager::Office2010Black);
    });
    connect(m_actionManager->themeOffice2013Action(), &QAction::triggered, this, [this]() {
        applyTheme(ThemeManager::Office2013);
    });
    connect(m_actionManager->themeWindows8Action(), &QAction::triggered, this, [this]() {
        applyTheme(ThemeManager::Windows8);
    });
    connect(m_actionManager->themeDarkAction(), &QAction::triggered, this, [this]() {
        applyTheme(ThemeManager::Dark);
    });

    // Zoom connections
    auto updateZoomDisplay = [this](qreal level) {
        int pct = qRound(level * 100.0);
        auto* slider = m_actionManager->zoomSlider();
        slider->blockSignals(true);
        slider->setValue(pct);
        slider->blockSignals(false);
        m_actionManager->zoomLabel()->setText(QStringLiteral(" %1%").arg(pct));
        m_statusBarManager->setZoomLevel(pct);
        applyRulerToTabs();
    };

    connect(
        m_actionManager->zoomInAction(), &QAction::triggered, this, [this, updateZoomDisplay]() {
            if (auto* e = currentEditor())
            {
                qreal level = qMin(e->zoomLevel() + 0.1, 5.0);
                e->setZoomLevel(level);
                updateZoomDisplay(level);
            }
        });

    connect(
        m_actionManager->zoomOutAction(), &QAction::triggered, this, [this, updateZoomDisplay]() {
            if (auto* e = currentEditor())
            {
                qreal level = qMax(e->zoomLevel() - 0.1, 0.1);
                e->setZoomLevel(level);
                updateZoomDisplay(level);
            }
        });

    connect(
        m_actionManager->zoomResetAction(), &QAction::triggered, this, [this, updateZoomDisplay]() {
            if (auto* e = currentEditor())
            {
                e->setZoomLevel(1.0);
                updateZoomDisplay(1.0);
            }
        });

    connect(m_actionManager->zoomSlider(), &QSlider::valueChanged, this, [this](int value) {
        DocumentEditor* e = currentEditor();
        if (!e)
            return;
        m_zoomPendingLevel = value / 100.0;
        m_zoomPendingEditor = e;
        m_zoomDebounceTimer->stop();
        m_zoomDebounceTimer->start();
    });
}

void MainWindow::connectHelpActions()
{
    connect(m_actionManager->aboutAction(), &QAction::triggered, this, [this]() {
        AboutDialog dlg(this);
        dlg.exec();
    });
    connect(m_actionManager->onlineHelpAction(), &QAction::triggered, this, []() {
        QDesktopServices::openUrl(
            QUrl(QStringLiteral("https://github.com/Semagsoft/Document.Editor/wiki")));
    });
    connect(m_actionManager->websiteAction(), &QAction::triggered, this, []() {
        QDesktopServices::openUrl(
            QUrl(QStringLiteral("https://github.com/Semagsoft/Document.Editor")));
    });
    connect(m_actionManager->checkUpdatesAction(), &QAction::triggered, this, [this]() {
        auto* netUtils = new NetworkUtils(this);
        connect(netUtils,
            &NetworkUtils::updateAvailable,
            this,
            [this, netUtils](const QString& version, const QString& url) {
                QMessageBox::information(this,
                    tr("Update Available"),
                    tr("Version %1 is available.\n%2")
                        .arg(version.toHtmlEscaped(), url.toHtmlEscaped()));
                netUtils->deleteLater();
            });
        connect(netUtils, &NetworkUtils::upToDate, this, [this, netUtils]() {
            QMessageBox::information(
                this, tr("No Updates"), tr("You are using the latest version."));
            netUtils->deleteLater();
        });
        connect(netUtils,
            &NetworkUtils::updateCheckError,
            this,
            [this, netUtils](const QString& error) {
                QMessageBox::warning(this,
                    tr("Update Check Failed"),
                    tr("Could not check for updates:\n%1").arg(error.toHtmlEscaped()));
                netUtils->deleteLater();
            });
        netUtils->checkForUpdates(QApplication::applicationVersion());
    });
    connect(m_actionManager->pluginsAction(), &QAction::triggered, this, [this]() {
        QStringList names = m_pluginManager->loadedPluginNames();
        if (names.isEmpty())
        {
            QMessageBox::information(this,
                tr("Plugins"),
                tr("No plugins are currently loaded.\n\n"
                   "Place plugin DLLs/shared libraries in the plugins folder\n"
                   "and enable plugins in Options to load them."));
        }
        else
        {
            QMessageBox::information(this,
                tr("Plugins"),
                tr("Loaded plugins (%1):\n%2")
                    .arg(names.size())
                    .arg(names.join(QStringLiteral("\n"))));
        }
    });
    connect(m_actionManager->keyboardShortcutsAction(),
        &QAction::triggered,
        this,
        &MainWindow::showKeyboardShortcuts);
}

void MainWindow::connectEditorActionSignals(DocumentEditor* editor)
{
    if (m_actionSignalsEditor == editor)
        return;
    if (m_actionSignalsEditor)
    {
        disconnect(m_actionSignalsEditor, &QTextEdit::textChanged, this, nullptr);
        disconnect(m_actionSignalsEditor, &QTextEdit::cursorPositionChanged, this, nullptr);
    }
    m_actionSignalsEditor = editor;
    if (!editor)
        return;
    QPointer<DocumentEditor> safeEditor(editor);
    connect(editor, &DocumentEditor::saved, this, [this, safeEditor]() {
        if (safeEditor)
            clearRecoveryFile(safeEditor);
    });
    connect(editor, &QTextEdit::textChanged, this, [this]() {
        if (auto* e = currentEditor())
        {
            m_actionManager->updateEditorActions(e, m_docManager, m_statusBarManager);
            updateWindowTitle();
        }
    });
    connect(editor, &QTextEdit::cursorPositionChanged, this, [this]() {
        if (auto* e = currentEditor())
            m_actionManager->updateEditorActions(e, m_docManager, m_statusBarManager);
    });
}

void MainWindow::connectDocumentSignals()
{
    connect(m_docManager, &DocumentManager::tabAboutToClose, this, [this](DocumentTab* tab) {
        // Tab is being discarded/closed — drop its crash-recovery file so a
        // deliberately discarded document is never "restored" later.
        if (tab && tab->editor())
            clearRecoveryFile(tab->editor());
    });
    connect(m_docService, &DocumentService::documentReverted, this, [this](DocumentEditor* editor) {
        clearRecoveryFile(editor);
    });
    connect(m_docManager, &DocumentManager::activeTabChanged, this, [this](DocumentTab* tab) {
        // Contextual tabs: show/hide the table/image ribbon tabs based on the
        // active editor's cursor context. Reconnect when the tab changes.
        if (m_contextTab)
        {
            disconnect(m_contextTab, &DocumentTab::tableContextChanged,
                m_ribbonBar, &RibbonBar::setTableTabVisible);
            disconnect(m_contextTab, &DocumentTab::imageContextChanged,
                m_ribbonBar, &RibbonBar::setImageTabVisible);
            disconnect(m_contextTab, &DocumentTab::shapeContextChanged,
                m_ribbonBar, &RibbonBar::setShapeTabVisible);
            disconnect(m_contextTab, &DocumentTab::chartContextChanged,
                m_ribbonBar, &RibbonBar::setChartTabVisible);
        }
        m_contextTab = tab;
        if (tab)
        {
            connect(tab, &DocumentTab::tableContextChanged,
                m_ribbonBar, &RibbonBar::setTableTabVisible);
            connect(tab, &DocumentTab::imageContextChanged,
                m_ribbonBar, &RibbonBar::setImageTabVisible);
            connect(tab, &DocumentTab::shapeContextChanged,
                m_ribbonBar, &RibbonBar::setShapeTabVisible);
            connect(tab, &DocumentTab::chartContextChanged,
                m_ribbonBar, &RibbonBar::setChartTabVisible);
        }
        m_ribbonBar->setCurrentEditor(tab ? tab->editor() : nullptr);

        connectEditorActionSignals(tab ? tab->editor() : nullptr);
        m_actionManager->updateEditorActions(currentEditor(), m_docManager, m_statusBarManager);
        if (tab)
        {
            applyEditorSettings(tab->editor());
            applyRulerToTabs();
        }
        updateWindowTitle();
    });
    connect(m_docManager,
        &DocumentManager::statusLineColumnChanged,
        m_statusBarManager,
        &StatusBarManager::setLineColumn);
    connect(m_docManager,
        &DocumentManager::statusWordCountChanged,
        m_statusBarManager,
        &StatusBarManager::setWordCount);
}

void MainWindow::rebuildRecentFilesMenu()
{
    m_actionManager->recentFilesMenu()->clear();
    if (!m_settings->showRecentDocuments())
        return;
    QStringList recent = m_settings->recentFiles();
    if (recent.isEmpty())
    {
        QAction* emptyAction = m_actionManager->recentFilesMenu()->addAction(tr("No recent files"));
        emptyAction->setEnabled(false);
        return;
    }
    for (const QString& file : recent)
    {
        QAction* action = m_actionManager->recentFilesMenu()->addAction(file);
        connect(action, &QAction::triggered, this, [this, file]() {
            m_docService->openDocument(file);
        });
    }
    m_actionManager->recentFilesMenu()->addSeparator();
    QAction* clearAction = m_actionManager->recentFilesMenu()->addAction(tr("Clear Recent Files"));
    connect(clearAction, &QAction::triggered, this, [this]() {
        m_settings->setRecentFiles({});
        rebuildRecentFilesMenu();
    });
}

void MainWindow::loadSettings()
{
    QRect geom = m_settings->windowGeometry();
    if (geom.isValid())
        setGeometry(geom);
    if (m_settings->windowMaximized())
        showMaximized();

    statusBar()->setVisible(m_settings->showStatusBar());
    m_actionManager->showStatusBarAction()->setChecked(m_settings->showStatusBar());
    applyTabSettings();

    if (m_settings->enableGlass())
        setAttribute(Qt::WA_TranslucentBackground);

    int themeIdx = m_settings->theme();
    if (themeIdx >= ThemeManager::Office2010Blue && themeIdx <= ThemeManager::Dark)
        applyTheme(static_cast<ThemeManager::Theme>(themeIdx));
    else
        applyTheme(ThemeManager::Office2010Blue);

    QByteArray state = m_settings->mainWindowState();
    if (!state.isEmpty())
        restoreState(state);

    rebuildRecentFilesMenu();
}

void MainWindow::saveSettings()
{
    m_settings->setWindowGeometry(geometry());
    m_settings->setWindowMaximized(isMaximized());
    m_settings->setMainWindowState(saveState());
    m_settings->save();
}

QString MainWindow::recoveryPath() const
{
    return QStandardPaths::writableLocation(QStandardPaths::AppDataLocation) +
        QStringLiteral("/recovery");
}

void MainWindow::saveRecoveryFile(DocumentEditor* editor)
{
    if (!editor || !m_settings->autosaveEnabled())
        return;
    if (!editor->isModified())
        return;

    // Find the owning tab so we can key the recovery file by its stable ID.
    DocumentTab* tab = nullptr;
    for (DocumentTab* t : m_docManager->allTabs())
    {
        if (t->editor() == editor)
        {
            tab = t;
            break;
        }
    }
    if (!tab)
        return;

    QDir dir(recoveryPath());
    if (!dir.mkpath(QStringLiteral(".")))
        return;

    QString recoveryFile = dir.filePath(tab->recoveryId() + QStringLiteral(".xaml"));
    QFile file(recoveryFile);
    if (!file.open(QIODevice::WriteOnly | QIODevice::Truncate))
        return;
    QString xaml = XamlConverter::saveToXaml(
        editor->document(), editor->pageMargins(), editor->pageBackground());
    file.write(xaml.toUtf8());
    file.close();
}

void MainWindow::clearRecoveryFile(DocumentEditor* editor)
{
    if (!editor)
        return;
    DocumentTab* tab = nullptr;
    for (DocumentTab* t : m_docManager->allTabs())
    {
        if (t->editor() == editor)
        {
            tab = t;
            break;
        }
    }
    if (!tab)
        return;
    QDir dir(recoveryPath());
    dir.remove(tab->recoveryId() + QStringLiteral(".xaml"));
}

void MainWindow::saveAllRecoveryFiles()
{
    bool savedAny = false;
    for (DocumentTab* tab : m_docManager->allTabs())
    {
        if (tab && tab->editor() && tab->editor()->isModified())
        {
            saveRecoveryFile(tab->editor());
            savedAny = true;
        }
    }
    if (savedAny)
        m_lastAutosaveTime = QDateTime::currentDateTime();
    updateAutosaveStatus();
}

void MainWindow::restartAutosaveTimer()
{
    m_autosaveTimer->stop();
    if (m_settings->autosaveEnabled())
        m_autosaveTimer->start(m_settings->autosaveIntervalMinutes() * 60 * 1000);
}

void MainWindow::checkRecoveryOnStartup()
{
    QDir dir(recoveryPath());
    if (!dir.exists())
        return;
    QStringList files = dir.entryList(QStringList(QStringLiteral("*.xaml")), QDir::Files);
    if (files.isEmpty())
        return;
    QMessageBox::StandardButton btn = QMessageBox::question(this,
        tr("Recover Documents"),
        tr("Unsaved document recovery files were found (%1). Restore them?").arg(files.size()),
        QMessageBox::Yes | QMessageBox::No);
    if (btn != QMessageBox::Yes)
    {
        // Don't let stale recovery files accumulate forever — discard them.
        for (const QString& file : files)
            dir.remove(file);
        return;
    }
    for (const QString& file : files)
    {
        QString path = dir.absoluteFilePath(file);
        DocumentTab* tab = m_docManager->createDocument(tr("Recovered Document"));
        QString errorDetail;
        if (!tab->editor()->loadFromFile(path, &errorDetail))
        {
            m_docManager->closeDocument(tab);
            continue;
        }
        // Recovered work was never saved — mark it modified so closing the
        // tab prompts instead of silently discarding it.
        tab->editor()->setDocumentName(QString()); // treat recovered work as untitled
        tab->editor()->setModified(true);
        // Consume the recovery file so we don't re-prompt on every launch.
        dir.remove(file);
    }
}

void MainWindow::closeCurrentDocument()
{
    m_docManager->closeDocument();
    m_actionManager->updateEditorActions(currentEditor(), m_docManager, m_statusBarManager);
}

void MainWindow::closeAllDocuments()
{
    m_docManager->closeAllDocuments();
    m_actionManager->updateEditorActions(currentEditor(), m_docManager, m_statusBarManager);
}

void MainWindow::closeAllButCurrent()
{
    m_docManager->closeAllButCurrent();
    m_actionManager->updateEditorActions(currentEditor(), m_docManager, m_statusBarManager);
}

void MainWindow::closeEvent(QCloseEvent* event)
{
    m_docManager->closeAllDocuments();
    if (m_docManager->tabCount() > 0)
    {
        event->ignore();
        return;
    }
    saveSettings();
    event->accept();
}

// ========================================================================
// UX / polish: window title
// ========================================================================

void MainWindow::updateWindowTitle()
{
    QString base = QStringLiteral("Document.Editor");
    if (auto* e = currentEditor())
    {
        QString name = e->documentName();
        if (name.isEmpty())
            name = tr("Untitled");
        else
            name = QFileInfo(name).fileName();
        QString title = QStringLiteral("%1 - %2").arg(name, base);
        if (e->isModified())
            title += QStringLiteral(" *");
        setWindowTitle(title);
    }
    else
    {
        setWindowTitle(base);
    }
}

// ========================================================================
// UX / polish: find / replace live highlight
// ========================================================================

void MainWindow::showFindHighlight(const QString& text, bool matchCase, bool wholeWord)
{
    clearFindHighlight();

    if (text.isEmpty() || !currentEditor())
        return;

    QTextDocument::FindFlags flags;
    if (matchCase)
        flags |= QTextDocument::FindCaseSensitively;
    if (wholeWord)
        flags |= QTextDocument::FindWholeWords;

    QTextDocument* doc = currentEditor()->document();
    QTextCursor cursor(doc);
    QColor highlightColor(255, 255, 0, 120); // semi-transparent yellow

    while (true)
    {
        cursor = doc->find(text, cursor, flags);
        if (cursor.isNull())
            break;

        QTextEdit::ExtraSelection sel;
        sel.cursor = cursor;
        sel.format.setBackground(highlightColor);
        m_findSelections.append(sel);

        // Move past this match to find the next one.
        cursor.setPosition(cursor.selectionEnd());
    }

    if (!m_findSelections.isEmpty())
        currentEditor()->setExtraSelections(m_findSelections);
}

void MainWindow::clearFindHighlight()
{
    m_findSelections.clear();
    if (auto* e = currentEditor())
        e->setExtraSelections({});
}

// ========================================================================
// UX / polish: keyboard shortcuts dialog
// ========================================================================

void MainWindow::showKeyboardShortcuts()
{
    auto* dlg = new QDialog(this);
    dlg->setWindowTitle(tr("Keyboard Shortcuts"));
    dlg->resize(560, 420);

    auto* layout = new QVBoxLayout(dlg);
    auto* table = new QTableWidget(dlg);
    table->setColumnCount(2);
    table->setHorizontalHeaderLabels({tr("Action"), tr("Shortcut")});
    table->horizontalHeader()->setStretchLastSection(true);
    table->setAlternatingRowColors(true);
    table->setEditTriggers(QAbstractItemView::NoEditTriggers);
    table->setSelectionBehavior(QAbstractItemView::SelectRows);

    // Collect (action name, shortcut) pairs.
    struct ShortcutEntry
    {
        QString name;
        QKeySequence seq;
    };
    QList<ShortcutEntry> entries = {
        {tr("New"), m_actionManager->newAction()->shortcut()},
        {tr("Open…"), m_actionManager->openAction()->shortcut()},
        {tr("Save"), m_actionManager->saveAction()->shortcut()},
        {tr("Save As…"), m_actionManager->saveAsAction()->shortcut()},
        {tr("Save All"), m_actionManager->saveAllAction()->shortcut()},
        {tr("Close"), m_actionManager->closeAction()->shortcut()},
        {tr("Print…"), m_actionManager->printAction()->shortcut()},
        {tr("Undo"), m_actionManager->undoAction()->shortcut()},
        {tr("Redo"), m_actionManager->redoAction()->shortcut()},
        {tr("Cut"), m_actionManager->cutAction()->shortcut()},
        {tr("Copy"), m_actionManager->copyAction()->shortcut()},
        {tr("Paste"), m_actionManager->pasteAction()->shortcut()},
        {tr("Select All"), m_actionManager->selectAllAction()->shortcut()},
        {tr("Find…"), m_actionManager->findAction()->shortcut()},
        {tr("Replace…"), m_actionManager->replaceAction()->shortcut()},
        {tr("Go To…"), m_actionManager->goToAction()->shortcut()},
        {tr("Bold"), m_actionManager->boldAction()->shortcut()},
        {tr("Italic"), m_actionManager->italicAction()->shortcut()},
        {tr("Underline"), m_actionManager->underlineAction()->shortcut()},
        {tr("Zoom In"), m_actionManager->zoomInAction()->shortcut()},
        {tr("Zoom Out"), m_actionManager->zoomOutAction()->shortcut()},
        {tr("Zoom Reset"), m_actionManager->zoomResetAction()->shortcut()},
    };

    table->setRowCount(entries.size());
    for (int i = 0; i < entries.size(); ++i)
    {
        table->setItem(i, 0, new QTableWidgetItem(entries[i].name));
        table->setItem(
            i, 1, new QTableWidgetItem(entries[i].seq.toString(QKeySequence::NativeText)));
    }

    layout->addWidget(table);

    auto* closeBtn = new QPushButton(tr("Close"), dlg);
    layout->addWidget(closeBtn, 0, Qt::AlignRight);
    connect(closeBtn, &QPushButton::clicked, dlg, &QDialog::accept);

    dlg->exec();
    dlg->deleteLater();
}

// ========================================================================
// UX / polish: autosave status indicator
// ========================================================================

void MainWindow::updateAutosaveStatus()
{
    if (!m_settings || !m_settings->autosaveEnabled())
    {
        m_statusBarManager->setAutosaveStatus(tr("Autosave off"));
        return;
    }
    if (m_lastAutosaveTime.isValid())
    {
        m_statusBarManager->setAutosaveStatus(
            tr("Auto-saved %1").arg(m_lastAutosaveTime.toString(QStringLiteral("hh:mm"))));
    }
    else
    {
        m_statusBarManager->setAutosaveStatus(tr("Autosave on"));
    }
}

// ========================================================================
// UX / polish: welcome / start page with recent files
// ========================================================================

void MainWindow::showWelcomeDialog()
{
    auto* dlg = new QDialog(this);
    dlg->setWindowTitle(tr("Welcome to Document.Editor"));
    dlg->setMinimumSize(520, 360);

    auto* layout = new QVBoxLayout(dlg);

    auto* label = new QLabel(tr("Open a recent file:"));
    label->setStyleSheet(QStringLiteral("font-weight: bold;"));
    layout->addWidget(label);

    auto* list = new QListWidget(dlg);
    QStringList recent = m_settings->recentFiles();
    for (const QString& file : recent)
    {
        QFileInfo fi(file);
        QString display = fi.isFile() ? fi.fileName() : file;
        auto* item = new QListWidgetItem(display, list);
        item->setData(Qt::UserRole, file);
        if (!fi.isFile())
            item->setFlags(item->flags() & ~Qt::ItemIsEnabled);
    }
    layout->addWidget(list);

    if (recent.isEmpty())
    {
        auto* empty = new QListWidgetItem(tr("No recent files"), list);
        empty->setFlags(empty->flags() & ~Qt::ItemIsEnabled);
    }

    auto* btnLayout = new QHBoxLayout();
    auto* newBtn = new QPushButton(tr("New Document"), dlg);
    auto* openBtn = new QPushButton(tr("Open…"), dlg);
    btnLayout->addWidget(newBtn);
    btnLayout->addWidget(openBtn);
    btnLayout->addStretch();
    layout->addLayout(btnLayout);

    auto* buttonBox = new QDialogButtonBox(QDialogButtonBox::Cancel, dlg);
    layout->addWidget(buttonBox);

    auto* showOnStartupCheck = new QCheckBox(tr("Show on startup"), dlg);
    showOnStartupCheck->setChecked(m_settings->showStartupDialog());
    layout->addWidget(showOnStartupCheck);

    QPointer<QDialog> safeDlg(dlg);
    bool newDocRequested = false;
    connect(list, &QListWidget::itemDoubleClicked, this, [this, safeDlg](QListWidgetItem* item) {
        if (!safeDlg)
            return;
        QString file = item->data(Qt::UserRole).toString();
        if (!file.isEmpty())
        {
            safeDlg->accept();
            m_docService->openDocument(file);
        }
    });
    connect(newBtn, &QPushButton::clicked, this, [safeDlg, &newDocRequested]() {
        newDocRequested = true;
        if (safeDlg)
            safeDlg->accept();
    });
    connect(openBtn, &QPushButton::clicked, this, [safeDlg, this]() {
        if (safeDlg)
            safeDlg->accept();
        m_docService->openDocument();
    });
    connect(buttonBox, &QDialogButtonBox::rejected, this, [safeDlg]() {
        if (safeDlg)
            safeDlg->reject();
    });
    connect(showOnStartupCheck, &QCheckBox::toggled, this,
        [this](bool show) { m_settings->setShowStartupDialog(show); });

    dlg->exec();

    if (newDocRequested || (dlg->result() == QDialog::Rejected && m_docManager->tabCount() == 0))
    {
        // New document requested, or user cancelled with no documents open —
        // create a blank one so the app is never left with an empty MDI area.
        m_docService->newDocument();
    }

    dlg->deleteLater();
}
