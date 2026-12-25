#include "RibbonBar.h"

#include "mainwindow/ActionManager.h"

#include <QAction>
#include <QComboBox>
#include <QHBoxLayout>
#include <QScrollArea>
#include <QSlider>
#include <QTabWidget>
#include <QToolBar>
#include <QToolButton>
#include <QVBoxLayout>

#include <QFrame>
#include <QGroupBox>
#include <QLabel>
#include <QMenu>

static QIcon icon(const QString& name)
{
    return QIcon(QStringLiteral(":/icons/%1.svg").arg(name));
}

RibbonBar::RibbonBar(ActionManager* actionManager, QWidget* parent)
    : QWidget(parent), m_actionManager(actionManager)
{
    setObjectName(QStringLiteral("RibbonBar"));
    buildRibbon();
}

RibbonBar::~RibbonBar() = default;

void RibbonBar::buildRibbon()
{
    auto* mainLayout = new QVBoxLayout(this);
    mainLayout->setContentsMargins(0, 0, 0, 0);
    mainLayout->setSpacing(0);

    // ------------------------------------------------------------------
    // Top strip: application button + quick access toolbar
    // ------------------------------------------------------------------
    auto* topStrip = new QFrame(this);
    topStrip->setObjectName(QStringLiteral("RibbonTopStrip"));
    topStrip->setFixedHeight(40);
    auto* topLayout = new QHBoxLayout(topStrip);
    topLayout->setContentsMargins(4, 4, 4, 4);
    topLayout->setSpacing(8);

    buildAppButton();
    topLayout->addWidget(m_appButton);

    m_quickAccessToolbar = new QToolBar(this);
    m_quickAccessToolbar->setObjectName(QStringLiteral("RibbonQuickAccess"));
    m_quickAccessToolbar->setMovable(false);
    m_quickAccessToolbar->setFloatable(false);
    m_quickAccessToolbar->setIconSize(QSize(18, 18));
    m_quickAccessToolbar->addAction(m_actionManager->newAction());
    m_quickAccessToolbar->addAction(m_actionManager->openAction());
    m_quickAccessToolbar->addAction(m_actionManager->saveAction());
    m_quickAccessToolbar->addSeparator();
    m_quickAccessToolbar->addAction(m_actionManager->undoAction());
    m_quickAccessToolbar->addAction(m_actionManager->redoAction());
    topLayout->addWidget(m_quickAccessToolbar);
    topLayout->addStretch();

    mainLayout->addWidget(topStrip);

    // ------------------------------------------------------------------
    // Tabbed ribbon body
    // ------------------------------------------------------------------
    m_tabWidget = new QTabWidget(this);
    m_tabWidget->setObjectName(QStringLiteral("RibbonTabs"));
    m_tabWidget->setDocumentMode(true);
    m_tabWidget->setElideMode(Qt::ElideRight);

    buildHomeTab();
    buildInsertTab();
    buildPageLayoutTab();
    buildReviewTab();
    buildViewTab();
    buildHelpTab();

    mainLayout->addWidget(m_tabWidget);
}

void RibbonBar::buildAppButton()
{
    m_appButton = new QToolButton(this);
    m_appButton->setObjectName(QStringLiteral("RibbonAppButton"));
    m_appButton->setText(tr("File"));
    m_appButton->setIcon(icon(QStringLiteral("file")));
    m_appButton->setIconSize(QSize(24, 24));
    m_appButton->setToolButtonStyle(Qt::ToolButtonTextUnderIcon);
    m_appButton->setPopupMode(QToolButton::InstantPopup);
    m_appButton->setFixedSize(64, 36);

    auto* menu = new QMenu(m_appButton);

    // File commands
    menu->addAction(m_actionManager->newAction());
    menu->addAction(m_actionManager->openAction());
    menu->addSeparator();
    menu->addAction(m_actionManager->saveAction());
    menu->addAction(m_actionManager->saveAsAction());
    menu->addAction(m_actionManager->saveCopyAction());
    menu->addAction(m_actionManager->saveAllAction());
    menu->addSeparator();
    menu->addAction(m_actionManager->closeAction());
    menu->addAction(m_actionManager->closeAllButThisAction());
    menu->addAction(m_actionManager->closeAllAction());
    menu->addSeparator();
    menu->addMenu(m_actionManager->importMenu());
    menu->addMenu(m_actionManager->exportMenu());
    menu->addSeparator();
    menu->addAction(m_actionManager->printAction());
    menu->addAction(m_actionManager->pageSetupAction());
    menu->addSeparator();
    menu->addAction(m_actionManager->revertAction());
    menu->addSeparator();
    menu->addAction(m_actionManager->optionsAction());
    menu->addSeparator();
    menu->addAction(m_actionManager->exitAction());

    m_appButton->setMenu(menu);
}

QWidget* RibbonBar::buildTabPage()
{
    auto* page = new QWidget();
    auto* pageLayout = new QVBoxLayout(page);
    pageLayout->setContentsMargins(4, 4, 4, 8);
    pageLayout->setSpacing(6);

    auto* scroll = new QScrollArea(page);
    scroll->setWidgetResizable(true);
    scroll->setFrameShape(QFrame::NoFrame);
    scroll->setHorizontalScrollBarPolicy(Qt::ScrollBarAsNeeded);
    scroll->setVerticalScrollBarPolicy(Qt::ScrollBarAlwaysOff);

    auto* groupsContainer = new QWidget();
    auto* groupsLayout = new QHBoxLayout(groupsContainer);
    groupsLayout->setContentsMargins(0, 0, 0, 0);
    groupsLayout->setSpacing(12);
    groupsLayout->addStretch();

    scroll->setWidget(groupsContainer);
    pageLayout->addWidget(scroll);

    return page;
}

QGroupBox* RibbonBar::buildGroup(QWidget* parent, const QString& title)
{
    auto* group = new QGroupBox(title, parent);
    group->setObjectName(QStringLiteral("RibbonGroup"));
    group->setMinimumWidth(90);
    return group;
}

QToolButton* RibbonBar::makeToolButton(QAction* action, bool large)
{
    auto* button = new QToolButton(this);
    button->setDefaultAction(action);
    button->setIconSize(large ? QSize(32, 32) : QSize(24, 24));
    button->setToolButtonStyle(Qt::ToolButtonTextUnderIcon);
    button->setAutoRaise(true);
    button->setSizePolicy(QSizePolicy::Fixed, QSizePolicy::Fixed);

    if (large)
        button->setFixedSize(52, 62);
    else
        button->setFixedSize(40, 52);

    return button;
}

void RibbonBar::addCommand(QGroupBox* group, QAction* action, bool large)
{
    if (!action || !group)
        return;

    auto* button = makeToolButton(action, large);
    group->layout()->addWidget(button);
}

void RibbonBar::addCommandToLayout(QHBoxLayout* layout, QAction* action)
{
    if (!action || !layout)
        return;
    auto* button = makeToolButton(action);
    layout->addWidget(button);
}

void RibbonBar::addWidgetToGroup(QGroupBox* group, QWidget* widget)
{
    if (!widget || !group)
        return;
    group->layout()->addWidget(widget);
}

// ====================================================================
// Tab: Home
// ====================================================================
void RibbonBar::buildHomeTab()
{
    auto* page = buildTabPage();
    auto* scroll = page->findChild<QScrollArea*>();
    auto* container = scroll->widget();
    auto* groupsLayout = qobject_cast<QHBoxLayout*>(container->layout());

    // ---- Clipboard ----
    auto* clipboard = buildGroup(page, tr("Clipboard"));
    auto* clipboardLayout = new QVBoxLayout(clipboard);
    clipboardLayout->setContentsMargins(4, 4, 4, 4);
    clipboardLayout->setSpacing(4);
    clipboardLayout->addWidget(makeToolButton(m_actionManager->cutAction()));
    clipboardLayout->addWidget(makeToolButton(m_actionManager->copyAction()));
    clipboardLayout->addWidget(makeToolButton(m_actionManager->pasteAction(), true));
    groupsLayout->addWidget(clipboard);

    // ---- Font ----
    auto* fontGroup = buildGroup(page, tr("Font"));
    auto* fontLayout = new QVBoxLayout(fontGroup);
    fontLayout->setContentsMargins(4, 4, 4, 4);
    fontLayout->setSpacing(4);

    auto* fontRow = new QHBoxLayout();
    fontRow->setSpacing(4);
    fontRow->addWidget(m_actionManager->fontCombo());
    fontRow->addWidget(m_actionManager->fontSizeCombo());
    fontLayout->addLayout(fontRow);

    auto* fontBtnRow = new QHBoxLayout();
    fontBtnRow->setSpacing(4);
    fontBtnRow->addWidget(makeToolButton(m_actionManager->boldAction()));
    fontBtnRow->addWidget(makeToolButton(m_actionManager->italicAction()));
    fontBtnRow->addWidget(makeToolButton(m_actionManager->underlineAction()));
    fontBtnRow->addWidget(makeToolButton(m_actionManager->strikethroughAction()));
    fontBtnRow->addWidget(makeToolButton(m_actionManager->subscriptAction()));
    fontBtnRow->addWidget(makeToolButton(m_actionManager->superscriptAction()));
    fontLayout->addLayout(fontBtnRow);

    auto* fontColorRow = new QHBoxLayout();
    fontColorRow->setSpacing(4);
    fontColorRow->addWidget(makeToolButton(m_actionManager->fontColorAction()));
    fontColorRow->addWidget(makeToolButton(m_actionManager->highlightColorAction()));
    fontColorRow->addWidget(makeToolButton(m_actionManager->clearFormattingAction()));
    fontLayout->addLayout(fontColorRow);

    groupsLayout->addWidget(fontGroup);

    // ---- Paragraph ----
    auto* para = buildGroup(page, tr("Paragraph"));
    auto* paraLayout = new QVBoxLayout(para);
    paraLayout->setContentsMargins(4, 4, 4, 4);
    paraLayout->setSpacing(4);

    auto* paraRow1 = new QHBoxLayout();
    paraRow1->setSpacing(4);
    paraRow1->addWidget(makeToolButton(m_actionManager->alignLeftAction()));
    paraRow1->addWidget(makeToolButton(m_actionManager->alignCenterAction()));
    paraRow1->addWidget(makeToolButton(m_actionManager->alignRightAction()));
    paraRow1->addWidget(makeToolButton(m_actionManager->alignJustifyAction()));
    paraLayout->addLayout(paraRow1);

    auto* paraRow2 = new QHBoxLayout();
    paraRow2->setSpacing(4);
    paraRow2->addWidget(makeToolButton(m_actionManager->bulletListAction()));
    paraRow2->addWidget(makeToolButton(m_actionManager->numberListAction()));
    paraLayout->addLayout(paraRow2);

    auto* paraRow3 = new QHBoxLayout();
    paraRow3->setSpacing(4);
    paraRow3->addWidget(makeToolButton(m_actionManager->indentMoreAction()));
    paraRow3->addWidget(makeToolButton(m_actionManager->indentLessAction()));
    paraRow3->addWidget(makeToolButton(m_actionManager->lineSpacingAction()));
    paraLayout->addLayout(paraRow3);

    auto* paraRow4 = new QHBoxLayout();
    paraRow4->setSpacing(4);
    paraRow4->addWidget(makeToolButton(m_actionManager->leftToRightAction()));
    paraRow4->addWidget(makeToolButton(m_actionManager->rightToLeftAction()));
    paraLayout->addLayout(paraRow4);

    groupsLayout->addWidget(para);

    // ---- Editing ----
    auto* editing = buildGroup(page, tr("Editing"));
    auto* editingLayout = new QVBoxLayout(editing);
    editingLayout->setContentsMargins(4, 4, 4, 4);
    editingLayout->setSpacing(4);
    editingLayout->addWidget(makeToolButton(m_actionManager->findAction()));
    editingLayout->addWidget(makeToolButton(m_actionManager->replaceAction()));
    editingLayout->addWidget(makeToolButton(m_actionManager->goToAction()));
    editingLayout->addWidget(makeToolButton(m_actionManager->selectAllAction()));
    groupsLayout->addWidget(editing);

    // ---- Change Case ----
    auto* caseGroup = buildGroup(page, tr("Change Case"));
    auto* caseLayout = new QVBoxLayout(caseGroup);
    caseLayout->setContentsMargins(4, 4, 4, 4);
    caseLayout->setSpacing(4);

    auto* caseRow = new QHBoxLayout();
    caseRow->setSpacing(4);
    caseRow->addWidget(makeToolButton(m_actionManager->changeCaseToUpperAction()));
    caseRow->addWidget(makeToolButton(m_actionManager->changeCaseToLowerAction()));
    caseRow->addWidget(makeToolButton(m_actionManager->changeCaseToTitleAction()));
    caseRow->addWidget(makeToolButton(m_actionManager->changeCaseToSentenceAction()));
    caseRow->addWidget(makeToolButton(m_actionManager->changeCaseToggleAction()));
    caseLayout->addLayout(caseRow);
    groupsLayout->addWidget(caseGroup);

    m_tabWidget->addTab(page, tr("Home"));
}

// ====================================================================
// Tab: Insert
// ====================================================================
void RibbonBar::buildInsertTab()
{
    auto* page = buildTabPage();
    auto* scroll = page->findChild<QScrollArea*>();
    auto* container = scroll->widget();
    auto* groupsLayout = qobject_cast<QHBoxLayout*>(container->layout());

    // ---- Tables ----
    auto* tables = buildGroup(page, tr("Tables"));
    auto* tablesLayout = new QVBoxLayout(tables);
    tablesLayout->setContentsMargins(4, 4, 4, 4);
    tablesLayout->setSpacing(4);
    tablesLayout->addWidget(makeToolButton(m_actionManager->insertTableAction(), true));
    groupsLayout->addWidget(tables);

    // ---- Illustrations ----
    auto* illust = buildGroup(page, tr("Illustrations"));
    auto* illustLayout = new QVBoxLayout(illust);
    illustLayout->setContentsMargins(4, 4, 4, 4);
    illustLayout->setSpacing(4);
    illustLayout->addWidget(makeToolButton(m_actionManager->insertImageAction()));
    illustLayout->addWidget(makeToolButton(m_actionManager->insertShapeAction()));
    illustLayout->addWidget(makeToolButton(m_actionManager->insertChartAction()));
    groupsLayout->addWidget(illust);

    // ---- Links ----
    auto* links = buildGroup(page, tr("Links"));
    auto* linksLayout = new QVBoxLayout(links);
    linksLayout->setContentsMargins(4, 4, 4, 4);
    linksLayout->setSpacing(4);
    linksLayout->addWidget(makeToolButton(m_actionManager->insertLinkAction()));
    linksLayout->addWidget(makeToolButton(m_actionManager->insertSymbolAction()));
    groupsLayout->addWidget(links);

    // ---- Text ----
    auto* text = buildGroup(page, tr("Text"));
    auto* textLayout = new QVBoxLayout(text);
    textLayout->setContentsMargins(4, 4, 4, 4);
    textLayout->setSpacing(4);
    textLayout->addWidget(makeToolButton(m_actionManager->insertDateAction()));
    textLayout->addWidget(makeToolButton(m_actionManager->insertTimeAction()));
    textLayout->addWidget(makeToolButton(m_actionManager->insertHeaderAction()));
    textLayout->addWidget(makeToolButton(m_actionManager->insertFooterAction()));
    textLayout->addWidget(makeToolButton(m_actionManager->insertHorizontalLineAction()));
    textLayout->addWidget(makeToolButton(m_actionManager->insertVideoAction()));
    groupsLayout->addWidget(text);

    m_tabWidget->addTab(page, tr("Insert"));
}

// ====================================================================
// Tab: Page Layout
// ====================================================================
void RibbonBar::buildPageLayoutTab()
{
    auto* page = buildTabPage();
    auto* scroll = page->findChild<QScrollArea*>();
    auto* container = scroll->widget();
    auto* groupsLayout = qobject_cast<QHBoxLayout*>(container->layout());

    // ---- Page Setup ----
    auto* pageSetup = buildGroup(page, tr("Page Setup"));
    auto* pageSetupLayout = new QVBoxLayout(pageSetup);
    pageSetupLayout->setContentsMargins(4, 4, 4, 4);
    pageSetupLayout->setSpacing(4);
    pageSetupLayout->addWidget(makeToolButton(m_actionManager->pageSizeAction()));
    pageSetupLayout->addWidget(makeToolButton(m_actionManager->pageMarginsAction()));
    pageSetupLayout->addWidget(makeToolButton(m_actionManager->pageOrientationAction()));
    pageSetupLayout->addWidget(makeToolButton(m_actionManager->pageBackgroundAction()));
    groupsLayout->addWidget(pageSetup);

    m_tabWidget->addTab(page, tr("Page Layout"));
}

// ====================================================================
// Tab: Review
// ====================================================================
void RibbonBar::buildReviewTab()
{
    auto* page = buildTabPage();
    auto* scroll = page->findChild<QScrollArea*>();
    auto* container = scroll->widget();
    auto* groupsLayout = qobject_cast<QHBoxLayout*>(container->layout());

    // ---- Proofing ----
    auto* proofing = buildGroup(page, tr("Proofing"));
    auto* proofingLayout = new QVBoxLayout(proofing);
    proofingLayout->setContentsMargins(4, 4, 4, 4);
    proofingLayout->setSpacing(4);
    proofingLayout->addWidget(makeToolButton(m_actionManager->spellCheckAction()));
    proofingLayout->addWidget(makeToolButton(m_actionManager->translateAction()));
    proofingLayout->addWidget(makeToolButton(m_actionManager->wordCountAction()));
    groupsLayout->addWidget(proofing);

    // ---- Speech ----
    auto* speech = buildGroup(page, tr("Speech"));
    auto* speechLayout = new QVBoxLayout(speech);
    speechLayout->setContentsMargins(4, 4, 4, 4);
    speechLayout->setSpacing(4);
    speechLayout->addWidget(makeToolButton(m_actionManager->ttsAction()));
    groupsLayout->addWidget(speech);

    m_tabWidget->addTab(page, tr("Review"));
}

// ====================================================================
// Tab: View
// ====================================================================
void RibbonBar::buildViewTab()
{
    auto* page = buildTabPage();
    auto* scroll = page->findChild<QScrollArea*>();
    auto* container = scroll->widget();
    auto* groupsLayout = qobject_cast<QHBoxLayout*>(container->layout());

    // ---- Zoom ----
    auto* zoom = buildGroup(page, tr("Zoom"));
    auto* zoomLayout = new QVBoxLayout(zoom);
    zoomLayout->setContentsMargins(4, 4, 4, 4);
    zoomLayout->setSpacing(4);

    auto* zoomBtnRow = new QHBoxLayout();
    zoomBtnRow->setSpacing(4);
    zoomBtnRow->addWidget(makeToolButton(m_actionManager->zoomOutAction()));
    zoomBtnRow->addWidget(makeToolButton(m_actionManager->zoomResetAction()));
    zoomBtnRow->addWidget(makeToolButton(m_actionManager->zoomInAction()));
    zoomLayout->addLayout(zoomBtnRow);

    auto* zoomSliderRow = new QHBoxLayout();
    zoomSliderRow->setSpacing(4);
    zoomSliderRow->addWidget(m_actionManager->zoomSlider());
    zoomSliderRow->addWidget(m_actionManager->zoomLabel());
    zoomLayout->addLayout(zoomSliderRow);

    groupsLayout->addWidget(zoom);

    // ---- Show / Hide ----
    auto* showHide = buildGroup(page, tr("Show / Hide"));
    auto* showHideLayout = new QVBoxLayout(showHide);
    showHideLayout->setContentsMargins(4, 4, 4, 4);
    showHideLayout->setSpacing(4);
    showHideLayout->addWidget(makeToolButton(m_actionManager->showRulerAction()));
    showHideLayout->addWidget(makeToolButton(m_actionManager->showStatusBarAction()));
    groupsLayout->addWidget(showHide);

    // ---- Theme ----
    auto* theme = buildGroup(page, tr("Theme"));
    auto* themeLayout = new QVBoxLayout(theme);
    themeLayout->setContentsMargins(4, 4, 4, 4);
    themeLayout->setSpacing(4);

    auto* themeRow = new QHBoxLayout();
    themeRow->setSpacing(4);
    themeRow->addWidget(makeToolButton(m_actionManager->themeOffice2010Action()));
    themeRow->addWidget(makeToolButton(m_actionManager->themeOffice2010SilverAction()));
    themeRow->addWidget(makeToolButton(m_actionManager->themeOffice2010BlackAction()));
    themeRow->addWidget(makeToolButton(m_actionManager->themeOffice2013Action()));
    themeRow->addWidget(makeToolButton(m_actionManager->themeWindows8Action()));
    themeRow->addWidget(makeToolButton(m_actionManager->themeDarkAction()));
    themeLayout->addLayout(themeRow);

    groupsLayout->addWidget(theme);

    m_tabWidget->addTab(page, tr("View"));
}

// ====================================================================
// Tab: Help
// ====================================================================
void RibbonBar::buildHelpTab()
{
    auto* page = buildTabPage();
    auto* scroll = page->findChild<QScrollArea*>();
    auto* container = scroll->widget();
    auto* groupsLayout = qobject_cast<QHBoxLayout*>(container->layout());

    // ---- Help ----
    auto* help = buildGroup(page, tr("Help"));
    auto* helpLayout = new QVBoxLayout(help);
    helpLayout->setContentsMargins(4, 4, 4, 4);
    helpLayout->setSpacing(4);
    helpLayout->addWidget(makeToolButton(m_actionManager->onlineHelpAction()));
    helpLayout->addWidget(makeToolButton(m_actionManager->websiteAction()));
    helpLayout->addWidget(makeToolButton(m_actionManager->checkUpdatesAction()));
    helpLayout->addWidget(makeToolButton(m_actionManager->pluginsAction()));
    helpLayout->addWidget(makeToolButton(m_actionManager->keyboardShortcutsAction()));
    helpLayout->addWidget(makeToolButton(m_actionManager->aboutAction()));
    groupsLayout->addWidget(help);

    m_tabWidget->addTab(page, tr("Help"));
}
