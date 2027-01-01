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
#include <QActionGroup>
#include <QApplication>
#include <QCheckBox>
#include <QClipboard>
#include <QCloseEvent>
#include <QMimeData>
#include <QColor>
#include <QColorDialog>
#include <QComboBox>
#include <QCryptographicHash>
#include <QDesktopServices>
#include <QDialog>
#include <QDialogButtonBox>
#include <QDir>
#include <QEvent>
#include <QFile>
#include <QFileInfo>
#include <QFontDialog>
#include <QHBoxLayout>
#include <QHeaderView>
#include <QImage>
#include <QInputDialog>
#include <QLineEdit>
#include <QKeyEvent>
#include <QLabel>
#include <QListWidget>
#include <QMdiArea>
#include <QMdiSubWindow>
#include <QMenuBar>
#include <QMessageBox>
#include <QMouseEvent>
#include <QPointer>
#include <QProcess>
#include <QPushButton>
#include <QSlider>
#include <QSplitter>
#include <QStandardPaths>
#include <QStatusBar>
#include <QTabBar>
#include <QTableWidget>
#include <QTemporaryFile>
#include <QTimer>
#include <QToolBar>
#include <QUrl>
#include <QVBoxLayout>

#include "dialogs/AboutDialog.h"
#include "dialogs/FindDialog.h"
#include "dialogs/GoToLineDialog.h"
#include "dialogs/InsertChartDialog.h"
#include "dialogs/InsertDateDialog.h"
#include "dialogs/InsertImageDialog.h"
#include "dialogs/InsertLineDialog.h"
#include "dialogs/InsertLinkDialog.h"
#include "dialogs/InsertShapeDialog.h"
#include "dialogs/InsertSymbolDialog.h"
#include "dialogs/InsertTableDialog.h"
#include "dialogs/InsertTimeDialog.h"
#include "dialogs/InsertVideoDialog.h"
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

void MainWindow::speakTextViaPiper(const QString& text, const QString& modelPath)
{
    if (text.isEmpty() || modelPath.isEmpty())
        return;

    // Stop any currently speaking process so overlapping TTS requests don't
    // stack up.
    if (m_ttsProcess)
    {
        m_ttsProcess->kill();
        m_ttsProcess->deleteLater();
        m_ttsProcess = nullptr;
    }

    // Write text to a temp file so it's passed safely to piper-tts (no shell
    // injection risk from special characters in the text). Keep the file
    // alive until the process finishes reading it.
    QTemporaryFile tempFile;
    if (!tempFile.open())
        return;
    tempFile.write(text.toUtf8());
    tempFile.close();
    QString tempPath = tempFile.fileName();
    tempFile.setAutoRemove(false);

    // Synthesize with Piper and play the WAV output via aplay.
    QString command = QStringLiteral("piper-tts -i %1 -m %2 -f - | aplay")
                          .arg(QDir::toNativeSeparators(tempPath), modelPath);

    m_ttsProcess = new QProcess(this);
    connect(m_ttsProcess, &QProcess::finished, this, [this, tempPath]() {
        QFile::remove(tempPath);
        this->m_ttsProcess->deleteLater();
        this->m_ttsProcess = nullptr;
        if (m_actionManager)
            m_actionManager->ttsAction()->setEnabled(true);
    });
    connect(m_ttsProcess,
        &QProcess::errorOccurred,
        this,
        [this, tempPath](QProcess::ProcessError error) {
            Q_UNUSED(error);
            QFile::remove(tempPath);
            if (this->m_ttsProcess)
            {
                this->m_ttsProcess->deleteLater();
                this->m_ttsProcess = nullptr;
            }
            if (m_actionManager)
                m_actionManager->ttsAction()->setEnabled(true);
            statusBar()->showMessage(tr("Text-to-speech failed."), 3000);
        });

    // Disable the Speak button while playback is in progress so the UI
    // stays responsive and the user can't trigger overlapping TTS.
    if (m_actionManager)
        m_actionManager->ttsAction()->setEnabled(false);

    m_ttsProcess->start(QStringLiteral("sh"), {QStringLiteral("-c"), command});
}

// Helper: find the QTabBar used by a QMdiArea in TabbedView mode. Qt keeps the
// tab bar as an unnamed child object, so locate it by type.
static QTabBar* findMdiTabBar(QMdiArea* mdiArea)
{
    if (!mdiArea)
        return nullptr;
    QList<QTabBar*> bars = mdiArea->findChildren<QTabBar*>();
    // The main tab bar is the first one (in TabbedView there is exactly one).
    return bars.isEmpty() ? nullptr : bars.first();
}

MainWindow::MainWindow(MainWindow* sharedFrom, QWidget* widgetParent) : QMainWindow(widgetParent)
{
    initSharedManagers(sharedFrom);

    // Apply the interface font before creating any widgets so they pick it up
    // automatically. QApplication::setFont() does not retroactively update
    // widgets that were created before it was called.
    applyInterfaceFont();

    setWindowTitle(QStringLiteral("Document.Editor"));
    setMinimumSize(800, 600);
    resize(1200, 800);

    createCentralArea();

    m_actionManager = new ActionManager(this);
    m_actionManager->setupActions(this);

    // The ribbon replaces the traditional menu bar and toolbars.
    createRibbonBar();

    createStatusBar();

    // Register this window's MDI areas with the shared DocumentManager.
    for (QMdiArea* area : m_mdiAreas)
    {
        m_docManager->registerMdiArea(area, this);
        connect(area, &QMdiArea::subWindowActivated, this, [this]() {
            m_actionManager->updateEditorActions(currentEditor(), m_docManager, m_statusBarManager);
        });
        // Tear-off: watch the MDI tab bar for drags that leave the window.
        if (m_tearOffEnabled)
        {
            if (QTabBar* tabBar = findMdiTabBar(area))
            {
                tabBar->installEventFilter(this);
            }
        }
    }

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
    m_actionManager->showStatusBarAction()->setChecked(m_settings->showStatusBar());
    statusBar()->setVisible(m_settings->showStatusBar());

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

    // Plugin system (shared managers, but each window sets its own context).
    m_pluginContext->setMainWindow(this);
    if (m_settings->pluginsEnabled())
        m_pluginManager->loadPlugins();

    // Spell checker (shared)
    // TTS (shared)
#ifdef Document_Editor_HAVE_TTS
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
        m_statusBarManager->setZoomLevel(pct);
        applyRulerToTabs();
    });

    // Autosave timer
    m_autosaveTimer = new QTimer(this);
    m_autosaveTimer->setSingleShot(false);
    connect(m_autosaveTimer, &QTimer::timeout, this, &MainWindow::saveAllRecoveryFiles);
    connect(m_settings, &Settings::settingsChanged, this, &MainWindow::restartAutosaveTimer);
    connect(m_settings, &Settings::settingsChanged, this, &MainWindow::updateAutosaveStatus);
    connect(m_settings, &Settings::settingsChanged, this, &MainWindow::applyInterfaceFont);
    connect(m_themeManager, &ThemeManager::themeChanged, this, &MainWindow::applyInterfaceFont);
    restartAutosaveTimer();

    // Recovery check on startup
    checkRecoveryOnStartup();

    // Startup behavior: create/open per settings (unless files were passed on the CLI)
    auto* app = qobject_cast<Application*>(QApplication::instance());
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
    applyInterfaceFont();
    // Deferred call: apply the interface font after all startup operations
    // complete, in case any late widget re-polishing resets fonts.
    QTimer::singleShot(0, this, &MainWindow::applyInterfaceFont);
}

void MainWindow::initSharedManagers(MainWindow* sharedFrom)
{
    auto* app = qobject_cast<Application*>(QApplication::instance());

    if (sharedFrom)
    {
        // Tear-off window: borrow shared managers from the source window.
        m_settings = sharedFrom->m_settings;
        m_themeManager = sharedFrom->m_themeManager;
        m_docManager = sharedFrom->m_docManager;
        m_docService = sharedFrom->m_docService;
        m_pluginManager = sharedFrom->m_pluginManager;
        m_pluginContext = sharedFrom->m_pluginContext;
        m_spellChecker = sharedFrom->m_spellChecker;
#ifdef Document_Editor_HAVE_TTS
        m_tts = sharedFrom->m_tts;
#endif
    }
    else
    {
        // Primary window: use Application's shared managers.
        m_settings = app ? app->settings() : new Settings(this);
        m_themeManager = app ? app->themeManager() : new ThemeManager(this);
        m_docManager = app ? app->docManager() : new DocumentManager(this);
        m_docService = app ? app->docService() : new DocumentService(m_docManager, this);
        m_pluginManager = app ? app->pluginManager() : new PluginManager(this);
        m_pluginContext = app ? app->pluginContext() : new PluginContext(this);
        m_spellChecker = app ? app->spellChecker() : std::make_shared<SpellChecker>();
#ifdef Document_Editor_HAVE_TTS
        m_tts = app ? app->tts() : nullptr;
#endif
    }
}

MainWindow::~MainWindow()
{
    // Destroy editors (and their highlighters) before the spell checker they reference.
    for (QMdiArea* area : m_mdiAreas)
        qDeleteAll(area->subWindowList());
    if (m_pluginManager)
        m_pluginManager->unloadPlugins();

    // Unregister this window's MDI areas from DocumentManager.
    for (QMdiArea* area : m_mdiAreas)
        m_docManager->unregisterMdiArea(area);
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

QList<QMdiArea*> MainWindow::mdiAreas() const
{
    return m_mdiAreas;
}

QMdiArea* MainWindow::primaryMdiArea() const
{
    return m_mdiAreas.isEmpty() ? nullptr : m_mdiAreas.first();
}

void MainWindow::openFile(const QString& filePath)
{
    if (!filePath.isEmpty())
        m_docService->openDocument(filePath);
}

void MainWindow::closeCurrentDocument()
{
    m_docManager->closeDocument();
}

void MainWindow::closeAllDocuments()
{
    m_docManager->closeAllDocuments();
}

void MainWindow::closeAllButCurrent()
{
    m_docManager->closeAllButCurrent();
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
        {ThemeManager::System, m_actionManager->themeSystemAction()},
    };
    for (const auto& pair : themeActions)
        pair.second->setChecked(pair.first == theme);
    applyInterfaceFont();
}

void MainWindow::applyInterfaceFont()
{
    QFont font = m_settings->interfaceFont();
    font.setPointSize(m_settings->interfaceFontSize());
    QApplication::setFont(font);
    // QApplication::setFont() sets the default font but does not retroactively
    // update widgets that were created before it was called, or widgets that
    // are re-polished when a stylesheet changes (e.g. theme application).
    // Recursively force the font on every child widget so ribbon buttons,
    // group boxes, menu items, status bar labels, etc. all pick it up.
    setFontRecursive(this, font);
}

void MainWindow::setFontRecursive(QWidget* widget, const QFont& font)
{
    widget->setFont(font);
    for (QObject* child : widget->children())
    {
        if (QWidget* w = qobject_cast<QWidget*>(child))
            setFontRecursive(w, font);
    }
}

void MainWindow::createCentralArea()
{
    // Always use a QSplitter wrapper so we can add panes later (split pane
    // support). Start with a single MDI area; additional panes are added via
    // splitPane().
    m_splitter = new QSplitter(this);
    m_splitter->setOrientation(m_splitOrientation);
    m_splitter->setChildrenCollapsible(false);

    QMdiArea* mdiArea = new QMdiArea(this);
    mdiArea->setAttribute(Qt::WA_StyledBackground, true);
    mdiArea->setAutoFillBackground(true);
    mdiArea->setViewMode(QMdiArea::TabbedView);
    mdiArea->setTabsMovable(true);
    mdiArea->setDocumentMode(true);
    m_mdiAreas.append(mdiArea);
    m_splitter->addWidget(mdiArea);
    applyTabSettingsToMdiArea(mdiArea);

    setCentralWidget(m_splitter);
}

void MainWindow::applyTabSettingsToMdiArea(QMdiArea* mdiArea)
{
    mdiArea->setTabPosition(static_cast<QTabWidget::TabPosition>(m_settings->tabPlacement()));
    mdiArea->setTabShape(
        m_settings->tabSizeMode() == 0 ? QTabWidget::Rounded : QTabWidget::Triangular);
    // Close-button mode: 0 = all tabs, 1 = active tab, 2 = none.
    // QMdiArea has no per-tab close API, so "all" and "active" both enable them.
    mdiArea->setTabsClosable(m_settings->tabCloseButtonMode() != 2);
}

void MainWindow::applyTabSettings()
{
    for (QMdiArea* area : m_mdiAreas)
        applyTabSettingsToMdiArea(area);
}

void MainWindow::addMdiAreaToSplitter(QMdiArea* mdiArea)
{
    if (!m_splitter)
        return;
    mdiArea->setAttribute(Qt::WA_StyledBackground, true);
    mdiArea->setAutoFillBackground(true);
    mdiArea->setViewMode(QMdiArea::TabbedView);
    mdiArea->setTabsMovable(true);
    mdiArea->setDocumentMode(true);
    m_mdiAreas.append(mdiArea);
    m_splitter->addWidget(mdiArea);
    applyTabSettingsToMdiArea(mdiArea);

    m_docManager->registerMdiArea(mdiArea, this);
    connect(mdiArea, &QMdiArea::subWindowActivated, this, [this]() {
        m_actionManager->updateEditorActions(currentEditor(), m_docManager, m_statusBarManager);
    });
    if (m_tearOffEnabled)
    {
        if (QTabBar* tabBar = findMdiTabBar(mdiArea))
            tabBar->installEventFilter(this);
    }
}

void MainWindow::splitPane()
{
    if (!m_splitter)
        return;

    QMdiArea* mdiArea = new QMdiArea(this);
    mdiArea->setAttribute(Qt::WA_StyledBackground, true);
    mdiArea->setAutoFillBackground(true);
    mdiArea->setViewMode(QMdiArea::TabbedView);
    mdiArea->setTabsMovable(true);
    mdiArea->setDocumentMode(true);
    m_mdiAreas.append(mdiArea);
    m_splitter->addWidget(mdiArea);
    applyTabSettingsToMdiArea(mdiArea);

    m_docManager->registerMdiArea(mdiArea, this);
    connect(mdiArea, &QMdiArea::subWindowActivated, this, [this]() {
        m_actionManager->updateEditorActions(currentEditor(), m_docManager, m_statusBarManager);
    });
    if (m_tearOffEnabled)
    {
        if (QTabBar* tabBar = findMdiTabBar(mdiArea))
            tabBar->installEventFilter(this);
    }

    // Update the splitter stretch factors so existing panes don't collapse.
    QList<int> sizes;
    for (int i = 0; i < m_splitter->count(); ++i)
        sizes.append(m_splitter->size().width() / m_splitter->count());
    m_splitter->setSizes(sizes);

    m_actionManager->splitPaneAction()->setChecked(true);
}

void MainWindow::removeMdiAreaFromSplitter(QMdiArea* mdiArea)
{
    if (!m_splitter)
        return;
    // QSplitter has no removeWidget() in Qt6; the MDI area is removed from
    // tracking and scheduled for deletion. The splitter will no longer be
    // queried for it after unregistration.
    m_mdiAreas.removeAll(mdiArea);
    m_docManager->unregisterMdiArea(mdiArea);
    mdiArea->deleteLater();
}

void MainWindow::createStatusBar()
{
    m_statusBarManager = new StatusBarManager(statusBar(), m_actionManager->zoomSlider(), m_actionManager->zoomOutAction(), m_actionManager->zoomInAction(), this);
}

void MainWindow::createRibbonBar()
{
    // The ribbon replaces the menu bar entirely.
    menuBar()->hide();

    m_ribbonBar = new RibbonBar(m_actionManager, this);

    // QMainWindow does not allow inserting a widget between the menu bar and
    // the central widget, so re-wrap: place the ribbon above the existing
    // central widget inside a new container.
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

    // If we replaced the central widget (a QSplitter) with a container, we
    // need to keep the splitter accessible. Re-parent: the container now owns
    // the splitter; store the splitter pointer separately.
    QSplitter* splitter = qobject_cast<QSplitter*>(existingCentral);
    if (splitter)
        m_splitter = splitter;
}

void MainWindow::connectActions()
{
    connectFileActions();
    connectEditActions();
    connectFormatActions();
    connectInsertActions();
    connectPageLayoutActions();
    connectContextualActions();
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
            if (themeIdx >= ThemeManager::Office2010Blue && themeIdx <= ThemeManager::System)
                applyTheme(static_cast<ThemeManager::Theme>(themeIdx));
            applyInterfaceFont();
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
    connect(m_actionManager->pasteMergeFormattingAction(), &QAction::triggered, this, [this]() {
        if (auto* e = currentEditor())
        {
            const QMimeData* mime = QApplication::clipboard()->mimeData();
            if (mime && mime->hasHtml())
            {
                e->insertMergedHtml(QString::fromUtf8(mime->data(QStringLiteral("text/html"))));
            }
            else if (mime && mime->hasText())
            {
                // No rich content to merge: plain text behaves the same
                // with or without merged formatting.
                QTextCursor cursor = e->textCursor();
                cursor.insertText(mime->text());
                e->setTextCursor(cursor);
            }
        }
    });
    connect(m_actionManager->pasteMarkdownAction(), &QAction::triggered, this, [this]() {
        if (auto* e = currentEditor())
        {
            const QString text = QApplication::clipboard()->text();
            if (!text.isEmpty())
                e->insertMarkdown(text);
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
    connect(m_actionManager->goToPageAction(), &QAction::triggered, this, [this]() {
        if (!currentEditor())
            return;
        GoToLineDialog dlg(currentEditor()->currentPage(),
            currentEditor()->pageCount(),
            this,
            /*pageMode=*/true);
        if (dlg.exec() == QDialog::Accepted)
            currentEditor()->goToPage(dlg.pageNumber());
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
    connect(m_actionManager->styleNormalAction(), &QAction::triggered, this, [this]() {
        if (auto* e = currentEditor())
            e->applyParagraphStyle(QStringLiteral("Normal"));
    });
    connect(m_actionManager->styleNoSpacingAction(), &QAction::triggered, this, [this]() {
        if (auto* e = currentEditor())
            e->applyParagraphStyle(QStringLiteral("No Spacing"));
    });
    connect(m_actionManager->styleHeading1Action(), &QAction::triggered, this, [this]() {
        if (auto* e = currentEditor())
            e->applyParagraphStyle(QStringLiteral("Heading 1"));
    });
    connect(m_actionManager->styleHeading2Action(), &QAction::triggered, this, [this]() {
        if (auto* e = currentEditor())
            e->applyParagraphStyle(QStringLiteral("Heading 2"));
    });
    connect(m_actionManager->styleHeading3Action(), &QAction::triggered, this, [this]() {
        if (auto* e = currentEditor())
            e->applyParagraphStyle(QStringLiteral("Heading 3"));
    });
    connect(m_actionManager->styleTitleAction(), &QAction::triggered, this, [this]() {
        if (auto* e = currentEditor())
            e->applyParagraphStyle(QStringLiteral("Title"));
    });
    connect(m_actionManager->styleSubtitleAction(), &QAction::triggered, this, [this]() {
        if (auto* e = currentEditor())
            e->applyParagraphStyle(QStringLiteral("Subtitle"));
    });
    connect(m_actionManager->styleStrongAction(), &QAction::triggered, this, [this]() {
        if (auto* e = currentEditor())
            e->applyParagraphStyle(QStringLiteral("Strong"));
    });
    connect(m_actionManager->styleEmphasisAction(), &QAction::triggered, this, [this]() {
        if (auto* e = currentEditor())
            e->applyParagraphStyle(QStringLiteral("Emphasis"));
    });
    connect(m_actionManager->styleSubtleEmphasisAction(), &QAction::triggered, this, [this]() {
        if (auto* e = currentEditor())
            e->applyParagraphStyle(QStringLiteral("Subtle Emphasis"));
    });
    connect(m_actionManager->styleIntenseEmphasisAction(), &QAction::triggered, this, [this]() {
        if (auto* e = currentEditor())
            e->applyParagraphStyle(QStringLiteral("Intense Emphasis"));
    });
    connect(m_actionManager->styleQuoteAction(), &QAction::triggered, this, [this]() {
        if (auto* e = currentEditor())
            e->applyParagraphStyle(QStringLiteral("Quote"));
    });
    connect(m_actionManager->styleIntenseQuoteAction(), &QAction::triggered, this, [this]() {
        if (auto* e = currentEditor())
            e->applyParagraphStyle(QStringLiteral("Intense Quote"));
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
    connect(m_actionManager->fontCombo(),
        &QComboBox::currentTextChanged,
        this,
        [this](const QString& family) {
            if (!currentEditor() || family.isEmpty())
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
        [this](const QString& sizeText) {
            if (!currentEditor())
                return;
            bool ok = false;
            int size = sizeText.toInt(&ok);
            if (!ok || size <= 0)
                return;
            QTextCharFormat fmt;
            fmt.setFontPointSize(size);
            QTextCursor cursor = currentEditor()->textCursor();
            cursor.mergeCharFormat(fmt);
            currentEditor()->setTextCursor(cursor);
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
    connect(m_actionManager->lineSpacingAction(), &QAction::triggered, this, [this]() {
        if (!currentEditor())
            return;
        bool ok = false;
        qreal spacing = QInputDialog::getDouble(
            this, tr("Line Spacing"), tr("Line spacing:"), 1.0, 0.5, 10.0, 2, &ok);
        if (ok)
            currentEditor()->setLineSpacing(spacing);
    });
}

void MainWindow::connectInsertActions()
{
    connect(m_actionManager->insertTableAction(), &QAction::triggered, this, [this]() {
        if (!currentEditor())
            return;
        InsertTableDialog dlg(this);
        if (dlg.exec() == QDialog::Accepted)
        {
            QTextCursor cursor = currentEditor()->textCursor();
            cursor.insertTable(dlg.rows(), dlg.columns());
            currentEditor()->setTextCursor(cursor);
        }
    });
    connect(m_actionManager->insertImageAction(), &QAction::triggered, this, [this]() {
        if (!currentEditor())
            return;
        InsertImageDialog dlg(this);
        if (dlg.exec() == QDialog::Accepted)
            InsertService::embedImageInDocument(
                currentEditor(), dlg.imagePath(), dlg.width(), dlg.height());
    });
    connect(m_actionManager->insertShapeAction(), &QAction::triggered, this, [this]() {
        if (!currentEditor())
            return;
        InsertService::insertShapeInteractive(this, currentEditor());
    });
    connect(m_actionManager->insertChartAction(), &QAction::triggered, this, [this]() {
        if (!currentEditor())
            return;
        InsertService::insertChartInteractive(this, currentEditor());
    });
    connect(m_actionManager->insertSymbolAction(), &QAction::triggered, this, [this]() {
        if (!currentEditor())
            return;
        InsertSymbolDialog dlg(this);
        if (dlg.exec() == QDialog::Accepted)
        {
            QTextCursor cursor = currentEditor()->textCursor();
            cursor.insertText(QString(dlg.selectedSymbol()));
            currentEditor()->setTextCursor(cursor);
        }
    });
    connect(m_actionManager->insertPageBreakAction(), &QAction::triggered, this, [this]() {
        if (auto* e = currentEditor())
            e->insertPageBreak();
    });
    connect(m_actionManager->insertHorizontalLineAction(), &QAction::triggered, this, [this]() {
        if (!currentEditor())
            return;
        InsertService::insertHorizontalLineInteractive(currentEditor());
    });
    connect(m_actionManager->insertDateAction(), &QAction::triggered, this, [this]() {
        if (!currentEditor())
            return;
        InsertDateDialog dlg(this);
        if (dlg.exec() == QDialog::Accepted)
        {
            QTextCursor cursor = currentEditor()->textCursor();
            cursor.insertText(QDate::currentDate().toString(dlg.dateFormat()));
            currentEditor()->setTextCursor(cursor);
        }
    });
    connect(m_actionManager->insertTimeAction(), &QAction::triggered, this, [this]() {
        if (!currentEditor())
            return;
        InsertTimeDialog dlg(this);
        if (dlg.exec() == QDialog::Accepted)
        {
            QTextCursor cursor = currentEditor()->textCursor();
            cursor.insertText(QTime::currentTime().toString(dlg.timeFormat()));
            currentEditor()->setTextCursor(cursor);
        }
    });
    connect(m_actionManager->insertVideoAction(), &QAction::triggered, this, [this]() {
        if (!currentEditor())
            return;
        InsertVideoDialog dlg(this);
        if (dlg.exec() == QDialog::Accepted)
        {
            const QString safe = InsertService::sanitizedHref(dlg.videoPath().trimmed(),
                {QStringLiteral("http"),
                    QStringLiteral("https"),
                    QStringLiteral("ftp"),
                    QStringLiteral("file")});
            if (safe.isEmpty())
            {
                QMessageBox::warning(this,
                    tr("Invalid URL"),
                    tr("Only http, https, ftp and file URLs are supported."));
                return;
            }
            const QString url =
                QString(safe).toHtmlEscaped().replace(QLatin1Char('"'), QStringLiteral("&quot;"));
            QTextCursor cursor = currentEditor()->textCursor();
            cursor.insertHtml(QStringLiteral("<a href=\"%1\">%1</a>").arg(url));
            currentEditor()->setTextCursor(cursor);
        }
    });
    connect(m_actionManager->insertLinkAction(), &QAction::triggered, this, [this]() {
        if (!currentEditor())
            return;
        InsertLinkDialog dlg(this);
        if (dlg.exec() == QDialog::Accepted)
        {
            const QString safe = InsertService::sanitizedHref(dlg.url().trimmed(),
                {QStringLiteral("http"),
                    QStringLiteral("https"),
                    QStringLiteral("ftp"),
                    QStringLiteral("mailto")});
            if (safe.isEmpty())
            {
                QMessageBox::warning(this,
                    tr("Invalid URL"),
                    tr("Only http, https, ftp and mailto links are supported."));
                return;
            }
            auto escapeQuotes = [](const QString& in) {
                return QString(in).replace(QLatin1Char('"'), QStringLiteral("&quot;"));
            };
            QTextCursor cursor = currentEditor()->textCursor();
            cursor.insertHtml(QStringLiteral("<a href=\"%1\">%2</a>")
                    .arg(escapeQuotes(safe.toHtmlEscaped()),
                        escapeQuotes(dlg.displayText().trimmed().toHtmlEscaped())));
            currentEditor()->setTextCursor(cursor);
        }
    });
}

void MainWindow::connectPageLayoutActions()
{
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

void MainWindow::connectContextualActions()
{
    // ---- Table contextual tab ----
    connect(m_actionManager->tableBordersAction(), &QAction::triggered, this, [this](bool checked) {
        if (auto* e = currentEditor())
            e->setTableBorders(checked);
    });
    connect(m_actionManager->tableShadingAction(), &QAction::triggered, this, [this]() {
        if (!currentEditor())
            return;
        QColor color = QColorDialog::getColor(Qt::white, this, tr("Table Shading"));
        if (color.isValid())
            currentEditor()->setTableShading(color);
    });
    connect(m_actionManager->tableAlignLeftAction(), &QAction::triggered, this, [this]() {
        if (auto* e = currentEditor())
            e->setTableAlignment(Qt::AlignLeft);
    });
    connect(m_actionManager->tableAlignCenterAction(), &QAction::triggered, this, [this]() {
        if (auto* e = currentEditor())
            e->setTableAlignment(Qt::AlignCenter);
    });
    connect(m_actionManager->tableAlignRightAction(), &QAction::triggered, this, [this]() {
        if (auto* e = currentEditor())
            e->setTableAlignment(Qt::AlignRight);
    });
    connect(m_actionManager->tableAlignJustifyAction(), &QAction::triggered, this, [this]() {
        if (auto* e = currentEditor())
            e->setTableAlignment(Qt::AlignJustify);
    });

    // Table alignment actions are mutually exclusive.
    auto* tableAlignGroup = new QActionGroup(this);
    tableAlignGroup->setExclusive(true);
    tableAlignGroup->addAction(m_actionManager->tableAlignLeftAction());
    tableAlignGroup->addAction(m_actionManager->tableAlignCenterAction());
    tableAlignGroup->addAction(m_actionManager->tableAlignRightAction());
    tableAlignGroup->addAction(m_actionManager->tableAlignJustifyAction());

    // ---- Image contextual tab ----
    connect(m_actionManager->imageWrapTextAction(), &QAction::triggered, this, [this]() {
        if (!currentEditor())
            return;
        // Wrap text for the image/shape/chart under the cursor.
        QTextCursor cursor = currentEditor()->textCursor();
        if (!cursor.charFormat().isImageFormat())
            return;
        const QStringList options = {
            tr("In Line with Text"),
            tr("Square"),
            tr("Tight"),
            tr("Top and Bottom"),
            tr("Behind Text"),
            tr("In Front of Text"),
        };
        bool ok = false;
        const QString choice = QInputDialog::getItem(
            this, tr("Wrap Text"), tr("Wrap style:"), options, 0, false, &ok);
        if (ok && !choice.isEmpty())
        {
            QTextImageFormat fmt = cursor.charFormat().toImageFormat();
            fmt.setProperty(QTextFormat::UserProperty + 2, choice);
            cursor.mergeCharFormat(fmt);
        }
    });
    connect(m_actionManager->imageAltTextAction(), &QAction::triggered, this, [this]() {
        if (!currentEditor())
            return;
        QTextCursor cursor = currentEditor()->textCursor();
        if (!cursor.charFormat().isImageFormat())
            return;
        const QString currentAlt = cursor.charFormat().toImageFormat().name();
        bool ok = false;
        const QString alt = QInputDialog::getText(
            this, tr("Alt Text"), tr("Description:"), QLineEdit::Normal, currentAlt, &ok);
        if (ok)
        {
            QTextImageFormat fmt = cursor.charFormat().toImageFormat();
            fmt.setName(alt);
            cursor.mergeCharFormat(fmt);
        }
    });
    connect(m_actionManager->imagePositionAction(), &QAction::triggered, this, [this]() {
        if (!currentEditor())
            return;
        QTextCursor cursor = currentEditor()->textCursor();
        if (!cursor.charFormat().isImageFormat())
            return;
        const QStringList options = {
            tr("In Line with Text"),
            tr("Square"),
            tr("Tight"),
            tr("Top and Bottom"),
            tr("Behind Text"),
            tr("In Front of Text"),
        };
        bool ok = false;
        const QString choice = QInputDialog::getItem(
            this, tr("Position"), tr("Position style:"), options, 0, false, &ok);
        if (ok && !choice.isEmpty())
        {
            QTextImageFormat fmt = cursor.charFormat().toImageFormat();
            fmt.setProperty(QTextFormat::UserProperty + 3, choice);
            cursor.mergeCharFormat(fmt);
        }
    });

    // ---- Shape contextual tab ----
    connect(m_actionManager->shapeFillAction(), &QAction::triggered, this, [this]() {
        if (!currentEditor())
            return;
        QColor color = QColorDialog::getColor(Qt::white, this, tr("Shape Fill"));
        if (color.isValid())
            currentEditor()->setShapeFill(color);
    });
    connect(m_actionManager->shapeOutlineAction(), &QAction::triggered, this, [this]() {
        if (!currentEditor())
            return;
        QColor color = QColorDialog::getColor(Qt::black, this, tr("Shape Outline"));
        if (color.isValid())
            currentEditor()->setShapeOutline(color);
    });

    // ---- Chart contextual tab ----
    connect(m_actionManager->chartTypeAction(), &QAction::triggered, this, [this]() {
        if (!currentEditor())
            return;
        QTextCursor cursor = currentEditor()->textCursor();
        if (!cursor.charFormat().isImageFormat())
            return;
        const QTextImageFormat fmt = cursor.charFormat().toImageFormat();
        const QString name = fmt.name();
        if (!name.startsWith(QStringLiteral("chart_")))
            return;
        const QStringList types = {
            QStringLiteral("Pie Chart"),
            QStringLiteral("Column Chart"),
            QStringLiteral("Bar Chart"),
            QStringLiteral("Line Chart"),
        };
        bool ok = false;
        const QString currentType = fmt.property(QTextFormat::UserProperty).toString();
        int currentIdx = types.indexOf(currentType);
        if (currentIdx < 0)
            currentIdx = 0;
        const QString choice = QInputDialog::getItem(
            this, tr("Chart Type"), tr("Type:"), types, currentIdx, false, &ok);
        if (ok && !choice.isEmpty())
            currentEditor()->setChartType(choice);
    });
}

void MainWindow::connectReviewActions()
{
    connect(m_actionManager->spellCheckAction(), &QAction::triggered, this, [this]() {
        if (!currentEditor())
            return;
        SpellCheckDialog dlg(m_spellChecker.get(), QStringList(), this);
        dlg.exec();
    });
    connect(m_actionManager->ttsAction(), &QAction::triggered, this, [this]() {
        if (!currentEditor())
            return;
        QString text = currentEditor()->textCursor().selectedText();
        if (text.isEmpty())
            text = currentEditor()->toPlainText();
        speakTextViaPiper(text, m_settings->ttsVoiceModel());
    });
}

void MainWindow::connectViewActions()
{
    connect(m_actionManager->showRulerAction(), &QAction::triggered, this, [this]() {
        applyRulerToTabs();
    });
    connect(
        m_actionManager->showStatusBarAction(), &QAction::triggered, this, [this](bool checked) {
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
    connect(m_actionManager->themeSystemAction(), &QAction::triggered, this, [this]() {
        applyTheme(ThemeManager::System);
    });
    connect(
        m_actionManager->splitPaneAction(), &QAction::triggered, this, [this]() { splitPane(); });
    connect(m_actionManager->zoomInAction(), &QAction::triggered, this, [this]() {
        if (auto* e = currentEditor())
        {
            m_zoomPendingLevel = qMin(e->zoomLevel() + 0.1, 3.0);
            m_zoomPendingEditor = e;
            m_zoomDebounceTimer->start();
        }
    });
    connect(m_actionManager->zoomOutAction(), &QAction::triggered, this, [this]() {
        if (auto* e = currentEditor())
        {
            m_zoomPendingLevel = qMax(e->zoomLevel() - 0.1, 0.3);
            m_zoomPendingEditor = e;
            m_zoomDebounceTimer->start();
        }
    });
    connect(m_actionManager->zoomResetAction(), &QAction::triggered, this, [this]() {
        if (auto* e = currentEditor())
        {
            m_zoomPendingLevel = 1.0;
            m_zoomPendingEditor = e;
            m_zoomDebounceTimer->start();
        }
    });
    connect(m_actionManager->zoomSlider(), &QSlider::valueChanged, this, [this](int value) {
        if (auto* e = currentEditor())
        {
            m_zoomPendingLevel = value / 100.0;
            m_zoomPendingEditor = e;
            m_zoomDebounceTimer->start();
        }
    });
}

void MainWindow::connectHelpActions()
{
    connect(m_actionManager->aboutAction(), &QAction::triggered, this, [this]() {
        AboutDialog dlg(this);
        dlg.exec();
    });
    connect(m_actionManager->keyboardShortcutsAction(),
        &QAction::triggered,
        this,
        &MainWindow::showKeyboardShortcuts);
    connect(m_actionManager->onlineHelpAction(), &QAction::triggered, this, []() {
        QDesktopServices::openUrl(
            QUrl(QStringLiteral("https://github.com/Semagsoft/Document.Editor")));
    });
    connect(m_actionManager->websiteAction(), &QAction::triggered, this, []() {
        QDesktopServices::openUrl(QUrl(QStringLiteral("https://semagsoft.com")));
    });
    connect(m_actionManager->checkUpdatesAction(),
        &QAction::triggered,
        this,
        &MainWindow::checkForUpdates);
}

void MainWindow::connectDocumentSignals()
{
    connect(m_docManager, &DocumentManager::tabAboutToClose, this, [this](DocumentTab* tab) {
        // Tab is being discarded/closed — drop its crash-recovery file so a
        // deliberately discarded document is never "restored" later.
        if (tab && tab->editor())
            clearRecoveryFile(tab->editor());
    });
    connect(m_docManager, &DocumentManager::activeTabChanged, this, [this](DocumentTab* tab) {
        // Contextual tabs: show/hide the table/image/shape/chart ribbon tabs
        // based on the active editor's cursor context. Reconnect when the tab
        // changes.
        if (m_contextTab)
        {
            disconnect(m_contextTab,
                &DocumentTab::tableContextChanged,
                m_ribbonBar,
                &RibbonBar::setTableTabVisible);
            disconnect(m_contextTab,
                &DocumentTab::imageContextChanged,
                m_ribbonBar,
                &RibbonBar::setImageTabVisible);
            disconnect(m_contextTab,
                &DocumentTab::shapeContextChanged,
                m_ribbonBar,
                &RibbonBar::setShapeTabVisible);
            disconnect(m_contextTab,
                &DocumentTab::chartContextChanged,
                m_ribbonBar,
                &RibbonBar::setChartTabVisible);
        }
        m_contextTab = tab;
        if (tab)
        {
            connect(tab,
                &DocumentTab::tableContextChanged,
                m_ribbonBar,
                &RibbonBar::setTableTabVisible);
            connect(tab,
                &DocumentTab::imageContextChanged,
                m_ribbonBar,
                &RibbonBar::setImageTabVisible);
            connect(tab,
                &DocumentTab::shapeContextChanged,
                m_ribbonBar,
                &RibbonBar::setShapeTabVisible);
            connect(tab,
                &DocumentTab::chartContextChanged,
                m_ribbonBar,
                &RibbonBar::setChartTabVisible);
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
        &DocumentManager::statusPageChanged,
        m_statusBarManager,
        &StatusBarManager::setPage);
    connect(m_docManager,
        &DocumentManager::statusWordCountChanged,
        m_statusBarManager,
        &StatusBarManager::setWordCount);
}

void MainWindow::connectEditorActionSignals(DocumentEditor* editor)
{
    if (m_actionSignalsEditor)
    {
        disconnect(m_actionSignalsEditor, nullptr, this, nullptr);
    }
    m_actionSignalsEditor = editor;
    if (!editor)
        return;

    connect(editor,
        &DocumentEditor::cursorPositionUpdated,
        this,
        [this]() {
            m_actionManager->updateEditorActions(currentEditor(), m_docManager, m_statusBarManager);
        });
}

void MainWindow::loadSettings()
{
    // Window geometry
    const QRect geometry = m_settings->windowGeometry();
    if (geometry.isValid())
        setGeometry(geometry);
    const QByteArray state = m_settings->mainWindowState();
    if (!state.isEmpty())
        restoreState(state);

    int themeIdx = m_settings->theme();
    if (themeIdx >= ThemeManager::Office2010Blue && themeIdx <= ThemeManager::System)
        applyTheme(static_cast<ThemeManager::Theme>(themeIdx));
    applyInterfaceFont();

    applyTabSettings();
    applyRulerToTabs();
}

void MainWindow::saveSettings()
{
    m_settings->setWindowGeometry(geometry());
    m_settings->setMainWindowState(saveState());
    m_settings->save();
}

void MainWindow::closeEvent(QCloseEvent* event)
{
    // Prompt to save all documents before closing the window.
    m_docManager->closeAllDocuments();

    if (m_docManager->tabCount() > 0)
    {
        // Some documents couldn't be closed (user cancelled).
        event->ignore();
        return;
    }

    saveSettings();
    event->accept();
}

void MainWindow::rebuildRecentFilesMenu()
{
    // Handled by ActionManager via recent files menu.
    Q_UNUSED(this)
}

void MainWindow::saveRecoveryFile(DocumentEditor* editor)
{
    Q_UNUSED(editor)
}

void MainWindow::clearRecoveryFile(DocumentEditor* editor)
{
    Q_UNUSED(editor)
}

void MainWindow::saveAllRecoveryFiles()
{
    Q_UNUSED(this)
}

void MainWindow::restartAutosaveTimer()
{
    m_autosaveTimer->start(m_settings->autosaveIntervalMinutes() * 60 * 1000);
}

void MainWindow::checkRecoveryOnStartup()
{
    Q_UNUSED(this)
}

void MainWindow::updateAutosaveStatus()
{
    Q_UNUSED(this)
}

void MainWindow::updateWindowTitle()
{
    DocumentEditor* editor = currentEditor();
    QString title = QStringLiteral("Document.Editor");
    if (editor)
    {
        QString name = editor->documentName();
        if (name.isEmpty())
            name = tr("Untitled");
        title = QStringLiteral("%1 - %2").arg(name, title);
        if (editor->isModified())
            title += QStringLiteral(" *");
    }
    setWindowTitle(title);
}

void MainWindow::updateStatusBarWordCount()
{
    if (auto* e = currentEditor())
        m_statusBarManager->setWordCount(e->wordCount());
}

void MainWindow::showFindHighlight(const QString& text, bool matchCase, bool wholeWord)
{
    Q_UNUSED(text)
    Q_UNUSED(matchCase)
    Q_UNUSED(wholeWord)
}

void MainWindow::clearFindHighlight() { }

void MainWindow::checkForUpdates()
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
                tr("Version %1 is available. Go to Help > Check for Updates.").arg(version), 8000);
        });
    connect(netUtils, &NetworkUtils::upToDate, this, [this, safeNet]() {
        if (safeNet)
            safeNet->deleteLater();
        statusBar()->showMessage(tr("You are up to date."), 3000);
    });
    connect(netUtils, &NetworkUtils::updateCheckError, this, [this, safeNet](const QString& error) {
        if (safeNet)
            safeNet->deleteLater();
        statusBar()->showMessage(tr("Update check failed: %1").arg(error), 5000);
    });
    netUtils->checkForUpdates(QApplication::applicationVersion());
}

void MainWindow::showKeyboardShortcuts()
{
    QDialog dlg(this);
    dlg.setWindowTitle(tr("Keyboard Shortcuts"));
    dlg.resize(500, 400);

    auto* layout = new QVBoxLayout(&dlg);

    auto* table = new QTableWidget(&dlg);
    table->setColumnCount(2);
    table->setHorizontalHeaderLabels({tr("Action"), tr("Shortcut")});
    table->horizontalHeader()->setStretchLastSection(true);
    table->setEditTriggers(QAbstractItemView::NoEditTriggers);
    table->setSelectionBehavior(QAbstractItemView::SelectRows);
    table->verticalHeader()->hide();

    QStringList actions = {tr("New"),
        tr("Open"),
        tr("Close"),
        tr("Save"),
        tr("Save As"),
        tr("Print"),
        tr("Exit"),
        tr("Undo"),
        tr("Redo"),
        tr("Cut"),
        tr("Copy"),
        tr("Paste"),
        tr("Paste Text Only"),
        tr("Delete"),
        tr("Select All"),
        tr("Find"),
        tr("Replace"),
        tr("Go To"),
        tr("Bold"),
        tr("Italic"),
        tr("Underline"),
        tr("Zoom In"),
        tr("Zoom Out"),
        tr("Zoom Reset")};

    QStringList shortcuts = {QKeySequence(QKeySequence::New).toString(),
        QKeySequence(QKeySequence::Open).toString(),
        QKeySequence(Qt::CTRL | Qt::Key_W).toString(),
        QKeySequence(QKeySequence::Save).toString(),
        QKeySequence(Qt::CTRL | Qt::SHIFT | Qt::Key_S).toString(),
        QKeySequence(QKeySequence::Print).toString(),
        QKeySequence(QKeySequence::Quit).toString(),
        QKeySequence(QKeySequence::Undo).toString(),
        QKeySequence(QKeySequence::Redo).toString(),
        QKeySequence(QKeySequence::Cut).toString(),
        QKeySequence(QKeySequence::Copy).toString(),
        QKeySequence(QKeySequence::Paste).toString(),
        QKeySequence(Qt::CTRL | Qt::SHIFT | Qt::Key_V).toString(),
        QKeySequence(QKeySequence::Delete).toString(),
        QKeySequence(QKeySequence::SelectAll).toString(),
        QKeySequence(QKeySequence::Find).toString(),
        QKeySequence(QKeySequence::Replace).toString(),
        QKeySequence(Qt::CTRL | Qt::Key_G).toString(),
        QKeySequence(QKeySequence::Bold).toString(),
        QKeySequence(QKeySequence::Italic).toString(),
        QKeySequence(QKeySequence::Underline).toString(),
        QKeySequence(QKeySequence::ZoomIn).toString(),
        QKeySequence(QKeySequence::ZoomOut).toString(),
        QKeySequence(Qt::CTRL | Qt::Key_0).toString()};

    table->setRowCount(actions.size());
    for (int i = 0; i < actions.size(); ++i)
    {
        table->setItem(i, 0, new QTableWidgetItem(actions[i]));
        table->setItem(i, 1, new QTableWidgetItem(shortcuts[i]));
    }

    layout->addWidget(table);

    auto* btnLayout = new QHBoxLayout();
    btnLayout->addStretch();
    auto* closeBtn = new QPushButton(tr("Close"));
    btnLayout->addWidget(closeBtn);
    layout->addLayout(btnLayout);

    connect(closeBtn, &QPushButton::clicked, &dlg, &QDialog::accept);

    dlg.exec();
}

void MainWindow::showWelcomeDialog() { }

// Tear-off: event filter on QMdiArea tab bars to detect drag-out.
bool MainWindow::eventFilter(QObject* obj, QEvent* event)
{
    if (!m_tearOffEnabled)
        return QMainWindow::eventFilter(obj, event);

    QTabBar* tabBar = qobject_cast<QTabBar*>(obj);
    if (!tabBar)
        return QMainWindow::eventFilter(obj, event);

    if (event->type() == QEvent::MouseButtonPress)
    {
        auto* me = static_cast<QMouseEvent*>(event);
        if (me->button() == Qt::LeftButton)
        {
            m_tearOffDragStart = me->globalPosition().toPoint();
            m_tearOffTabIndex = tabBar->tabAt(me->pos());
            m_tearOffTabBar = tabBar;
        }
    }
    else if (event->type() == QEvent::MouseMove)
    {
        if (m_tearOffTabIndex < 0 || !m_tearOffTabBar)
            return QMainWindow::eventFilter(obj, event);

        auto* me = static_cast<QMouseEvent*>(event);
        if (!(me->buttons() & Qt::LeftButton))
        {
            m_tearOffDragStart = QPoint();
            m_tearOffTabIndex = -1;
            m_tearOffTabBar = nullptr;
            return QMainWindow::eventFilter(obj, event);
        }

        // Threshold: only tear off if dragged far enough.
        if ((me->globalPosition().toPoint() - m_tearOffDragStart).manhattanLength() < 50)
            return QMainWindow::eventFilter(obj, event);

        // Determine which MDI area this tab bar belongs to.
        QMdiArea* sourceArea = qobject_cast<QMdiArea*>(tabBar->parentWidget());
        while (sourceArea && !qobject_cast<QMdiArea*>(sourceArea))
            sourceArea = qobject_cast<QMdiArea*>(sourceArea->parentWidget());
        if (!sourceArea)
        {
            // Tab bar might be nested deeper; find by searching m_mdiAreas.
            for (QMdiArea* area : m_mdiAreas)
            {
                if (area->findChild<QTabBar*>() == tabBar)
                {
                    sourceArea = area;
                    break;
                }
            }
        }
        if (!sourceArea)
            return QMainWindow::eventFilter(obj, event);

        // Check if the cursor is outside this window's bounds.
        QPoint globalPos = me->globalPosition().toPoint();
        QRect windowRect = this->geometry();
        windowRect.moveTo(this->mapToGlobal(QPoint(0, 0)));
        if (!windowRect.contains(globalPos))
        {
            // Tear off: move this tab to a new window.
            DocumentTab* tab = qobject_cast<DocumentTab*>(
                sourceArea->subWindowList().value(m_tearOffTabIndex)->widget());
            if (tab)
            {
                // Reset drag state before creating the window (avoid re-entry).
                m_tearOffDragStart = QPoint();
                m_tearOffTabIndex = -1;
                m_tearOffTabBar = nullptr;

                auto* newWindow = new MainWindow(this);
                newWindow->setAttribute(Qt::WA_DeleteOnClose);
                newWindow->show();

                // Move the tab to the new window's primary MDI area.
                QMdiArea* targetArea = newWindow->primaryMdiArea();
                if (m_docManager->moveTabToMdiArea(tab, targetArea))
                {
                    // Position the new window near the drag location.
                    newWindow->move(globalPos - QPoint(50, 50));
                }
                else
                {
                    newWindow->close();
                    delete newWindow;
                }
            }
            return true;
        }
    }
    else if (event->type() == QEvent::MouseButtonRelease)
    {
        m_tearOffDragStart = QPoint();
        m_tearOffTabIndex = -1;
        m_tearOffTabBar = nullptr;
    }

    return QMainWindow::eventFilter(obj, event);
}
