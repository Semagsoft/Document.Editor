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
#include "RibbonBar.h"

#include "editor/DocumentEditor.h"
#include "mainwindow/ActionManager.h"
#include "widgets/ObjectStyleGallery.h"
#include "widgets/StyleGallery.h"

#include <QAction>
#include <QComboBox>
#include <QDoubleSpinBox>
#include <QHBoxLayout>
#include <QResizeEvent>
#include <QStackedWidget>
#include <QStyle>
#include <QTabBar>
#include <QTabWidget>
#include <QTimer>
#include <QToolBar>
#include <QToolButton>
#include <QVBoxLayout>
#include <QWidgetAction>

#include <QFile>
#include <QFontMetrics>
#include <QFrame>
#include <QGridLayout>
#include <QGroupBox>
#include <QLabel>
#include <QMenu>
#include <QPainter>
#include <QTextCursor>
#include <QTextImageFormat>
#include <QStringList>

// Uniform height of every ribbon group on every tab: tallest group
// (Paragraph, 3 compact rows / Font combo + 2 rows) plus title inset.
static constexpr int kRibbonBodyHeight = 126;

static QIcon icon(const QString& name)
{
    // Prefer the .NET version's PNG icons (mid-tone shaded glyphs that read
    // on both light and dark themes); fall back to SVG where the .NET set
    // has no equivalent.
    QIcon result;
    bool found = false;
    for (int size : {16, 32, 48})
    {
        const QString path = QStringLiteral(":/icons/%1%2.png").arg(name).arg(size);
        if (QFile::exists(path))
        {
            result.addFile(path, QSize(size, size));
            found = true;
        }
    }
    if (found)
        return result;
    return QIcon(QStringLiteral(":/icons/%1.svg").arg(name));
}

// Word-wrap a ribbon label into lines no wider than maxLineWidth (a single
// word longer than that stays on its own line and widens the button instead
// of being elided). Existing '\n' breaks are preserved.
static QStringList wrapButtonLabel(const QString& label, const QFontMetrics& fm, int maxLineWidth)
{
    QStringList lines;
    const QStringList segments = label.split(QLatin1Char('\n'));
    for (const QString& segment : segments)
    {
        const QStringList words = segment.split(QLatin1Char(' '), Qt::SkipEmptyParts);
        if (words.isEmpty())
        {
            lines.append(QString());
            continue;
        }
        QString current;
        for (const QString& word : words)
        {
            if (current.isEmpty())
            {
                current = word;
            }
            else if (fm.horizontalAdvance(current + QLatin1Char(' ') + word) <= maxLineWidth)
            {
                current += QLatin1Char(' ') + word;
            }
            else
            {
                lines.append(current);
                current = word;
            }
        }
        lines.append(current);
    }
    return lines;
}

// Menu-style action text ("&Underline", "&Find...") -> ribbon label.
static QString cleanLabel(const QString& text)
{
    QString label = text;
    label.remove(QLatin1Char('&'));
    while (label.endsWith(QLatin1Char('.')))
        label.chop(1);
    return label.trimmed();
}

// Render a small style preview swatch: a rounded rectangle filled with fill
// color and an accent bar at the top.
static QPixmap renderStylePreview(const QColor& fill, const QColor& accent, int size)
{
    QPixmap pixmap(size, size);
    pixmap.fill(Qt::transparent);
    QPainter painter(&pixmap);
    painter.setRenderHint(QPainter::Antialiasing);

    const int margin = 4;
    const QRect body(margin, margin, size - 2 * margin, size - 2 * margin);
    painter.setBrush(fill);
    painter.setPen(Qt::NoPen);
    painter.drawRoundedRect(body, 6, 6);

    const int barH = qMax(4, size / 8);
    QRect bar(margin, margin, size - 2 * margin, barH);
    painter.setBrush(accent);
    painter.drawRoundedRect(bar, 3, 3);

    return pixmap;
}

RibbonBar::RibbonBar(ActionManager* actionManager, QWidget* parent)
    : QWidget(parent), m_actionManager(actionManager)
{
    setObjectName(QStringLiteral("RibbonBar"));
    // Paint the theme Window color over the whole ribbon rect. With the
    // glass (WA_TranslucentBackground) setting on, unpainted areas would
    // otherwise show through as black/wallpaper instead of the theme.
    setAutoFillBackground(true);
    // Height is fully determined by the fixed-size top strip + tab widget;
    // Fixed policy stops the parent layout stretching the ribbon (which
    // left dead space below the tab widget).
    setSizePolicy(QSizePolicy::Preferred, QSizePolicy::Fixed);
    buildRibbon();
}

RibbonBar::~RibbonBar() = default;

void RibbonBar::buildRibbon()
{
    auto* mainLayout = new QVBoxLayout(this);
    mainLayout->setContentsMargins(0, 0, 0, 0);
    mainLayout->setSpacing(0);
    mainLayout->setAlignment(Qt::AlignTop);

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

    // Collapse button: double-chevron that toggles the ribbon body visibility.
    m_collapseButton = new QToolButton(this);
    m_collapseButton->setObjectName(QStringLiteral("RibbonCollapseButton"));
    m_collapseButton->setArrowType(Qt::UpArrow);
    m_collapseButton->setToolTip(tr("Minimize the Ribbon"));
    m_collapseButton->setAutoRaise(true);
    m_collapseButton->setFixedSize(24, 24);
    connect(m_collapseButton, &QToolButton::clicked, this, &RibbonBar::toggleRibbonCollapsed);
    topLayout->addWidget(m_collapseButton);

    // Options button: opens the Options dialog.
    auto* optionsButton = new QToolButton(this);
    optionsButton->setObjectName(QStringLiteral("RibbonOptionsButton"));
    optionsButton->setDefaultAction(m_actionManager->optionsAction());
    optionsButton->setToolButtonStyle(Qt::ToolButtonIconOnly);
    optionsButton->setIconSize(QSize(18, 18));
    optionsButton->setAutoRaise(true);
    optionsButton->setFixedSize(24, 24);
    topLayout->addWidget(optionsButton);

    // Help button: dropdown with About.
    auto* helpMenu = new QMenu(this);
    helpMenu->addAction(m_actionManager->aboutAction());

    auto* helpButton = new QToolButton(this);
    helpButton->setObjectName(QStringLiteral("RibbonHelpButton"));
    helpButton->setIcon(icon(QStringLiteral("help")));
    helpButton->setIconSize(QSize(16, 16));
    helpButton->setToolButtonStyle(Qt::ToolButtonIconOnly);
    helpButton->setAutoRaise(true);
    // Show the About menu when the button is clicked: pure dropdown button,
    // not a split button with separate action and menu areas.
    connect(helpButton, &QToolButton::clicked, helpButton, [helpButton, helpMenu]() {
        helpMenu->exec(helpButton->mapToGlobal(QPoint(0, helpButton->height())));
    });
    topLayout->addWidget(helpButton);

    mainLayout->addWidget(topStrip);

    // ------------------------------------------------------------------
    // Tabbed ribbon body
    // ------------------------------------------------------------------
    m_tabWidget = new QTabWidget(this);
    m_tabWidget->setObjectName(QStringLiteral("RibbonTabs"));
    m_tabWidget->setAutoFillBackground(true);
    m_tabWidget->setDocumentMode(true);
    m_tabWidget->setElideMode(Qt::ElideRight);
    connect(m_tabWidget, &QTabWidget::currentChanged, this, [this](int) { applyCollapse(); });
    // Clicking a main tab header dismisses the contextual tab so the main
    // tab's content becomes visible again, and the main tab becomes the
    // only selected ribbon tab. dismissContextualTab() records the
    // dismissal so the same context does not immediately reappear.
    connect(m_tabWidget->tabBar(), &QTabBar::currentChanged, this, [this]() {
        dismissContextualTab();
    });
    // tabBarClicked also fires when the already-current main tab is clicked
    // (no currentChanged then), so transfer selection back from the
    // contextual tabs here too.
    connect(m_tabWidget->tabBar(), &QTabBar::tabBarClicked, this, [this](int index) {
        if (isContextualShown())
        {
            dismissContextualTab();
            m_tabWidget->setCurrentIndex(index);
        }
    });

    buildHomeTab();
    buildInsertTab();
    buildPageLayoutTab();
    buildReviewTab();
    buildViewTab();
    buildHelpTab();

    // Body host: the main tab widget spans both grid rows; row 0 is the
    // main tab bar's row (the contextual tab bar overlays its right end)
    // and row 1 is the content pane (the contextual stack covers it).
    // Layout-managed overlay replaces the previous absolute setGeometry().
    m_tabWidget->ensurePolished();
    m_tabBarHeight = m_tabWidget->tabBar()->sizeHint().height();
    m_bodyHost = new QWidget(this);
    m_bodyHost->setObjectName(QStringLiteral("RibbonBodyHost"));
    m_bodyLayout = new QGridLayout(m_bodyHost);
    m_bodyLayout->setContentsMargins(0, 0, 0, 0);
    m_bodyLayout->setSpacing(0);
    m_bodyLayout->addWidget(m_tabWidget, 0, 0, 2, 1);
    m_bodyLayout->setRowMinimumHeight(0, m_tabBarHeight);

    setupContextualTabBar();

    // Cap the tab widget at tab bar + body + page margins (4 top + 8
    // bottom). Without this the pane stretches taller than the groups,
    // leaving dead space above and below the ribbon groups.
    m_tabWidget->setFixedHeight(m_tabBarHeight + kRibbonBodyHeight + 12);

    // Keep the ribbon at a stable height whether or not a contextual tab
    // is active: the body host always contains the fixed-height tab widget.
    m_ribbonExpandedHeight = 40 + m_tabBarHeight + kRibbonBodyHeight + 12;
    setFixedHeight(m_ribbonExpandedHeight);

    mainLayout->addWidget(m_bodyHost);

    // Double-clicking a main tab header toggles ribbon collapse.
    connect(m_tabWidget->tabBar(), &QTabBar::tabBarDoubleClicked,
        this, &RibbonBar::onTabBarDoubleClicked);
}

void RibbonBar::buildAppButton()
{
    m_appButton = new QToolButton(this);
    m_appButton->setObjectName(QStringLiteral("RibbonAppButton"));
    m_appButton->setText(tr("Document.Editor"));
    m_appButton->setIcon(icon(QStringLiteral("document.editor")));
    m_appButton->setIconSize(QSize(24, 24));
    m_appButton->setToolButtonStyle(Qt::ToolButtonTextBesideIcon);
    m_appButton->setPopupMode(QToolButton::InstantPopup);
    // Size to fit the app name + icon instead of a fixed width that can
    // truncate the text at larger interface font sizes.
    m_appButton->setFixedHeight(32);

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
    page->setAutoFillBackground(true);
    auto* pageLayout = new QVBoxLayout(page);
    pageLayout->setContentsMargins(4, 4, 4, 8);
    pageLayout->setSpacing(6);

    // No scroll area: groups collapse in stages when the window narrows
    // (see applyCollapse()). The container's fixed height is the uniform
    // group height: every group stretches to fill it.
    auto* groupsContainer = new QWidget(page);
    groupsContainer->setObjectName(QStringLiteral("RibbonGroupsContainer"));
    groupsContainer->setAutoFillBackground(true);
    groupsContainer->setFixedHeight(kRibbonBodyHeight);
    auto* groupsLayout = new QHBoxLayout(groupsContainer);
    groupsLayout->setContentsMargins(0, 0, 0, 0);
    groupsLayout->setSpacing(12);

    pageLayout->addWidget(groupsContainer, 0, Qt::AlignTop);

    return page;
}

QGroupBox* RibbonBar::buildGroup(QWidget* parent, const QString& title)
{
    auto* group = new QGroupBox(title, parent);
    group->setObjectName(QStringLiteral("RibbonGroup"));
    group->setAutoFillBackground(true);
    group->setSizePolicy(QSizePolicy::Preferred, QSizePolicy::Expanding);
    return group;
}

QToolButton* RibbonBar::makeToolButton(
    QAction* action, bool large, const QString& shortText, bool iconOnly)
{
    auto* button = new QToolButton(this);
    button->setDefaultAction(action);
    button->setAutoRaise(true);
    button->setSizePolicy(QSizePolicy::Fixed, QSizePolicy::Fixed);

    const QString fullLabel = cleanLabel(action->text());
    // Keep the full menu label available; ribbon shows a short form.
    button->setToolTip(action->toolTip().isEmpty() ? fullLabel : action->toolTip());
    const QString label = shortText.isEmpty() ? fullLabel : shortText;

    if (large)
    {
        button->setIconSize(QSize(32, 32));
        button->setToolButtonStyle(Qt::ToolButtonTextUnderIcon);
        // Wrap long labels onto multiple lines instead of letting the fixed
        // 68px width elide them; the button grows to the widest line and,
        // past two lines, taller by one line height each. Widen the wrap
        // limit if needed to stay within three lines.
        const QFontMetrics fm(button->font());
        int maxLineWidth = 64;
        QStringList lines = wrapButtonLabel(label, fm, maxLineWidth);
        while (lines.size() > 3 && maxLineWidth < 160)
        {
            maxLineWidth += 24;
            lines = wrapButtonLabel(label, fm, maxLineWidth);
        }
        int textWidth = 0;
        for (const QString& line : lines)
            textWidth = qMax(textWidth, fm.horizontalAdvance(line));
        button->setText(lines.join(QLatin1Char('\n')));
        const int width = qMax(68, textWidth + 12);
        const int height = 76 + qMax(0, lines.size() - 2) * fm.lineSpacing();
        button->setFixedSize(width, height);
    }
    else if (iconOnly)
    {
        button->setIconSize(QSize(20, 20));
        button->setToolButtonStyle(Qt::ToolButtonIconOnly);
        // Clear the action's text so it can't creep back beside the icon
        // (actions with menus resurrect it); keeps these truly icon-only.
        button->setText(QString());
        button->setFixedSize(34, 30);
    }
    else
    {
        button->setIconSize(QSize(18, 18));
        button->setToolButtonStyle(Qt::ToolButtonTextBesideIcon);
        // Wrap long labels onto multiple lines instead of eliding them with "…".
        const QFontMetrics fm(button->font());
        QStringList lines = wrapButtonLabel(label, fm, 120);
        const QString wrapped = lines.join(QLatin1Char('\n'));
        button->setText(wrapped);
        int textWidth = 0;
        for (const QString& line : lines)
            textWidth = qMax(textWidth, fm.horizontalAdvance(line));
        button->setFixedSize(qMax(textWidth + 18 + 16, 72),
            qMax(30, lines.size() * fm.lineSpacing() + 4));
    }

    ButtonInfo info;
    info.action = action;
    // Store the button's actual (possibly wrapped) text so the collapse/
    // restore path in setGroupIconOnly() re-displays it un-elided.
    info.label = button->text();
    info.large = large;
    info.iconOnlyBase = iconOnly;
    info.fullWidth = button->minimumWidth(); // == fixed width (setFixedSize)
    m_buttonInfo.insert(button, info);

    return button;
}

void RibbonBar::finishTabPage(QHBoxLayout* groupsLayout)
{
    if (!groupsLayout)
        return;
    auto* container = groupsLayout->parentWidget();
    auto* page = container ? container->parentWidget() : nullptr;

    // Register each group on this page with its buttons and a hidden
    // flyout ("collapsed") button placed right after it in the layout.
    // Collect first: inserting the collapse buttons mutates the layout.
    QList<QGroupBox*> groupBoxes;
    for (int i = 0; i < groupsLayout->count(); ++i)
    {
        if (auto* box = qobject_cast<QGroupBox*>(groupsLayout->itemAt(i)->widget()))
            groupBoxes.append(box);
    }
    for (QGroupBox* box : groupBoxes)
    {
        GroupInfo info;
        info.page = page;
        info.container = container;
        info.groupsLayout = groupsLayout;
        info.group = box;
        for (QToolButton* button : box->findChildren<QToolButton*>())
            info.buttons.append(button);
        if (auto* layout = box->layout())
            layout->setAlignment(Qt::AlignTop);

        auto* collapseButton = new QToolButton(container);
        collapseButton->setObjectName(QStringLiteral("RibbonGroupCollapsed"));
        collapseButton->setAutoFillBackground(true);
        collapseButton->setAutoRaise(true);
        collapseButton->setToolButtonStyle(Qt::ToolButtonTextUnderIcon);
        collapseButton->setIconSize(QSize(32, 32));
        collapseButton->setText(box->title());
        for (QToolButton* button : info.buttons)
        {
            if (!button->icon().isNull())
            {
                collapseButton->setIcon(button->icon());
                break;
            }
        }
        const int titleWidth = QFontMetrics(collapseButton->font()).horizontalAdvance(box->title());
        collapseButton->setFixedSize(qBound(72, titleWidth + 28, 110), kRibbonBodyHeight);
        collapseButton->setPopupMode(QToolButton::InstantPopup);
        collapseButton->hide();
        info.collapseButton = collapseButton;
        collapseButton->setMenu(buildFlyoutMenu(&info));

        const int index = groupsLayout->indexOf(box);
        groupsLayout->insertWidget(index + 1, collapseButton);
        m_groups.append(info);
    }

    // Stretch goes last so groups stay flush-left (previously first,
    // which pushed every group to the right edge of the window).
    groupsLayout->addStretch();
}

QMenu* RibbonBar::buildFlyoutMenu(GroupInfo* info)
{
    auto* menu = new QMenu(info->collapseButton);
    auto* holder = new QWidget(menu);
    holder->setObjectName(QStringLiteral("RibbonFlyoutHolder"));
    auto* holderLayout = new QHBoxLayout(holder);
    holderLayout->setContentsMargins(6, 6, 6, 6);
    holderLayout->setSpacing(0);
    auto* action = new QWidgetAction(menu);
    action->setDefaultWidget(holder);
    menu->addAction(action);
    info->flyoutMenu = menu;
    info->flyoutHolder = holder;

    QGroupBox* group = info->group;
    QHBoxLayout* groupsLayout = info->groupsLayout;
    const QList<QToolButton*> buttons = info->buttons;
    // Move the real group widget into the flyout while open (preserves its
    // exact layout, combos and slider included), then move it back to its
    // original slot (hidden again, since the group is collapsed). Buttons
    // are shown full-size in the flyout, icon-only again after it closes.
    connect(menu,
        &QMenu::aboutToShow,
        this,
        [this, holder, holderLayout, groupsLayout, group, buttons] {
            holder->setProperty("restoreIndex", groupsLayout->indexOf(group));
            holderLayout->addWidget(group);
            GroupInfo tmp;
            tmp.buttons = buttons;
            setGroupIconOnly(tmp, false);
            group->show();
        });
    connect(menu,
        &QMenu::aboutToHide,
        this,
        [this, holder, holderLayout, groupsLayout, group, buttons] {
            const int index = holder->property("restoreIndex").toInt();
            holderLayout->removeWidget(group);
            groupsLayout->insertWidget(qMax(index, 0), group);
            GroupInfo tmp;
            tmp.buttons = buttons;
            setGroupIconOnly(tmp, true);
            group->hide();
        });
    return menu;
}

void RibbonBar::resizeEvent(QResizeEvent* event)
{
    QWidget::resizeEvent(event);
    applyCollapse();
}

void RibbonBar::setGroupIconOnly(const GroupInfo& info, bool iconOnly)
{
    for (QToolButton* button : info.buttons)
    {
        const auto it = m_buttonInfo.constFind(button);
        if (it == m_buttonInfo.constEnd())
            continue;
        const ButtonInfo& bi = *it;
        if (bi.large || bi.iconOnlyBase)
            continue;
        // Buttons whose action has no icon would become blank; keep text.
        if (iconOnly && button->icon().isNull())
            continue;
        if (iconOnly)
        {
            button->setToolButtonStyle(Qt::ToolButtonIconOnly);
            button->setText(QString());
            button->setFixedSize(34, 30);
        }
        else
        {
            button->setToolButtonStyle(Qt::ToolButtonTextBesideIcon);
            button->setText(bi.label);
            const int lineCount = bi.label.count(QLatin1Char('\n')) + 1;
            const QFontMetrics fm(button->font());
            button->setFixedSize(bi.fullWidth, qMax(30, lineCount * fm.lineSpacing() + 4));
        }
    }
    if (info.group && info.group->layout())
        info.group->layout()->activate();
}

int RibbonBar::pageGroupsWidth(const QList<GroupInfo*>& groups) const
{
    int width = 0;
    int visible = 0;
    for (const GroupInfo* info : groups)
    {
        if (info->collapsed)
        {
            if (info->collapseButton)
                width += info->collapseButton->width();
        }
        else if (info->group)
        {
            width += info->group->minimumSizeHint().width();
        }
        else
        {
            continue;
        }
        ++visible;
    }
    if (visible > 1)
        width += 12 * (visible - 1); // groupsLayout spacing
    return width;
}

void RibbonBar::applyCollapse()
{
    // When the ribbon is collapsed, the body pane is hidden and there is
    // nothing to collapse; bail out early.
    if (m_ribbonCollapsed)
        return;

    // Collapse whichever page is actually on show: the contextual page
    // while a contextual tab covers the pane, otherwise the main tab's.
    QWidget* page = nullptr;
    if (isContextualShown())
        page = m_contextStack->currentWidget();
    else if (m_tabWidget)
        page = m_tabWidget->currentWidget();
    if (!page)
        return;

    QList<GroupInfo*> pageGroups;
    for (GroupInfo& info : m_groups)
    {
        if (info.page == page)
            pageGroups.append(&info);
    }
    if (pageGroups.isEmpty() || !pageGroups.first()->container)
        return;
    QWidget* container = pageGroups.first()->container;
    const int available = container->width();
    if (available <= 0)
        return;

    // Close any open flyout first: it owns a group widget that may need
    // to move back into the groups layout.
    for (GroupInfo* info : pageGroups)
    {
        if (info->flyoutMenu && info->flyoutMenu->isVisible())
            info->flyoutMenu->close();
    }

    // Always recompute from the fully-expanded state.
    for (GroupInfo* info : pageGroups)
    {
        info->collapsed = false;
        info->group->show();
        info->collapseButton->hide();
        setGroupIconOnly(*info, false);
    }
    if (pageGroupsWidth(pageGroups) <= available)
        return;

    // Stage 1: small buttons become icon-only.
    for (GroupInfo* info : pageGroups)
        setGroupIconOnly(*info, true);
    if (pageGroupsWidth(pageGroups) <= available)
        return;

    // Stage 2: collapse whole groups, rightmost first, until it fits.
    // Stage 3: if all are collapsed and it still doesn't fit, the
    // rightmost collapse buttons are clipped by the pane (no scrolling).
    for (int i = pageGroups.size() - 1; i >= 0; --i)
    {
        if (pageGroupsWidth(pageGroups) <= available)
            break;
        GroupInfo* info = pageGroups.at(i);
        info->collapsed = true;
        info->group->hide();
        info->collapseButton->show();
    }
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
    auto* container = page->findChild<QWidget*>(QStringLiteral("RibbonGroupsContainer"));
    auto* groupsLayout = qobject_cast<QHBoxLayout*>(container->layout());

    // ---- Clipboard ----
    auto* clipboard = buildGroup(page, tr("Clipboard"));
    auto* clipboardLayout = new QHBoxLayout(clipboard);
    clipboardLayout->setContentsMargins(4, 4, 4, 4);
    clipboardLayout->setSpacing(4);
    // Paste is a split button: the main area pastes rich content (the
    // default action, Ctrl+V), and a full-width arrow strip at the
    // bottom of the button opens the paste variants. Qt draws a
    // MenuButtonPopup arrow at the side, so the arrow is a separate
    // button in a composite widget instead.
    auto* pasteButton = makeToolButton(m_actionManager->pasteAction(), true);
    auto* pasteSplit = new QWidget(clipboard);
    auto* pasteSplitLayout = new QVBoxLayout(pasteSplit);
    pasteSplitLayout->setContentsMargins(0, 0, 0, 0);
    pasteSplitLayout->setSpacing(0);
    pasteSplitLayout->addWidget(pasteButton);
    auto* pasteArrow = new QToolButton(pasteSplit);
    pasteArrow->setAutoRaise(true);
    pasteArrow->setToolButtonStyle(Qt::ToolButtonIconOnly);
    pasteArrow->setIcon(pasteArrow->style()->standardIcon(QStyle::SP_ArrowDown));
    pasteArrow->setIconSize(QSize(14, 14));
    pasteArrow->setFixedSize(pasteButton->width(), 18);
    pasteArrow->setToolTip(tr("Paste options"));
    auto* pasteMenu = new QMenu(pasteArrow);
    pasteMenu->addAction(m_actionManager->pasteAction());
    pasteMenu->addAction(m_actionManager->pasteTextAction());
    pasteMenu->addAction(m_actionManager->pasteMergeFormattingAction());
    pasteMenu->addAction(m_actionManager->pasteMarkdownAction());
    // Show the menu manually rather than via setMenu(): a QToolButton
    // with a menu draws its own popup triangle in the corner, which
    // would duplicate the centered arrow icon.
    connect(pasteArrow, &QToolButton::clicked, pasteArrow, [pasteArrow, pasteMenu]() {
        pasteMenu->exec(pasteArrow->mapToGlobal(QPoint(0, pasteArrow->height())));
    });
    // The arrow has no default action of its own; mirror the Paste
    // action's enabled state so both halves grey out together.
    QAction* pasteAction = m_actionManager->pasteAction();
    pasteArrow->setEnabled(pasteAction->isEnabled());
    connect(pasteAction, &QAction::changed, pasteArrow,
        [pasteArrow, pasteAction]() { pasteArrow->setEnabled(pasteAction->isEnabled()); });
    pasteSplitLayout->addWidget(pasteArrow);
    pasteSplit->setFixedSize(pasteButton->width(), pasteButton->height() + 18);
    clipboardLayout->addWidget(pasteSplit);
    auto* cutCopyColumn = new QVBoxLayout();
    cutCopyColumn->setSpacing(4);
    cutCopyColumn->addWidget(makeToolButton(m_actionManager->cutAction()));
    cutCopyColumn->addWidget(makeToolButton(m_actionManager->copyAction()));
    cutCopyColumn->addWidget(makeToolButton(m_actionManager->deleteAction()));
    clipboardLayout->addLayout(cutCopyColumn);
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
    fontBtnRow->addWidget(
        makeToolButton(m_actionManager->strikethroughAction(), false, tr("Strike")));
    fontLayout->addLayout(fontBtnRow);

    auto* fontBtnRow2 = new QHBoxLayout();
    fontBtnRow2->setSpacing(4);
    fontBtnRow2->addWidget(makeToolButton(m_actionManager->subscriptAction()));
    fontBtnRow2->addWidget(makeToolButton(m_actionManager->superscriptAction()));
    // Font/Highlight Color actions have no icon (text-only menu commands),
    // so they get compact text labels; Clear Formatting has an icon.
    fontBtnRow2->addWidget(
        makeToolButton(m_actionManager->fontColorAction(), false, tr("Font Color")));
    fontBtnRow2->addWidget(
        makeToolButton(m_actionManager->highlightColorAction(), false, tr("Highlight")));
    fontBtnRow2->addWidget(
        makeToolButton(m_actionManager->clearFormattingAction(), false, QString(), true));
    fontLayout->addLayout(fontBtnRow2);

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
    paraRow2->addWidget(makeToolButton(m_actionManager->bulletListAction(), false, tr("Bullets")));
    paraRow2->addWidget(makeToolButton(m_actionManager->numberListAction(), false, tr("Numbers")));
    paraRow2->addWidget(makeToolButton(m_actionManager->lineSpacingAction()));
    paraLayout->addLayout(paraRow2);

    auto* paraRow3 = new QHBoxLayout();
    paraRow3->setSpacing(4);
    paraRow3->addWidget(makeToolButton(m_actionManager->indentMoreAction()));
    paraRow3->addWidget(makeToolButton(m_actionManager->indentLessAction()));
    paraRow3->addWidget(makeToolButton(m_actionManager->leftToRightAction(), false, tr("LTR")));
    paraRow3->addWidget(makeToolButton(m_actionManager->rightToLeftAction(), false, tr("RTL")));
    paraLayout->addLayout(paraRow3);

    groupsLayout->addWidget(para);

    // ---- Styles ----
    buildStylesGroup(page, groupsLayout);

    // ---- Editing ----
    auto* editing = buildGroup(page, tr("Editing"));
    auto* editingLayout = new QHBoxLayout(editing);
    editingLayout->setContentsMargins(4, 4, 4, 4);
    editingLayout->setSpacing(4);
    editingLayout->addWidget(makeToolButton(m_actionManager->findAction(), true));
    editingLayout->addWidget(makeToolButton(m_actionManager->replaceAction(), true));
    editingLayout->addWidget(makeToolButton(m_actionManager->goToAction(), true));
    editingLayout->addWidget(makeToolButton(m_actionManager->selectAllAction(), true));
    groupsLayout->addWidget(editing);

    // ---- Change Case ----
    auto* caseGroup = buildGroup(page, tr("Change Case"));
    auto* caseLayout = new QVBoxLayout(caseGroup);
    caseLayout->setContentsMargins(4, 4, 4, 4);
    caseLayout->setSpacing(4);

    auto* caseRow1 = new QHBoxLayout();
    caseRow1->setSpacing(4);
    caseRow1->addWidget(
        makeToolButton(m_actionManager->changeCaseToUpperAction(), false, tr("Upper")));
    caseRow1->addWidget(
        makeToolButton(m_actionManager->changeCaseToLowerAction(), false, tr("Lower")));
    caseRow1->addWidget(
        makeToolButton(m_actionManager->changeCaseToTitleAction(), false, tr("Title")));
    caseLayout->addLayout(caseRow1);

    auto* caseRow2 = new QHBoxLayout();
    caseRow2->setSpacing(4);
    caseRow2->addWidget(
        makeToolButton(m_actionManager->changeCaseToSentenceAction(), false, tr("Sentence")));
    caseRow2->addWidget(
        makeToolButton(m_actionManager->changeCaseToggleAction(), false, tr("Toggle")));
    caseLayout->addLayout(caseRow2);
    groupsLayout->addWidget(caseGroup);

    finishTabPage(groupsLayout);
    m_tabWidget->addTab(page, tr("Home"));
}

void RibbonBar::buildStylesGroup(QWidget* page, QHBoxLayout* groupsLayout)
{
    auto* group = buildGroup(page, tr("Styles"));
    auto* groupLayout = new QVBoxLayout(group);
    groupLayout->setContentsMargins(4, 4, 4, 4);
    groupLayout->setSpacing(4);

    // The gallery owns its own wrapping flow layout and one thumbnail button
    // per paragraph style, each bound to its ActionManager action.
    m_styleGallery = new StyleGallery(m_actionManager, group);
    groupLayout->addWidget(m_styleGallery);

    groupsLayout->addWidget(group);
}

// ====================================================================
// Tab: Insert
// ====================================================================
void RibbonBar::buildInsertTab()
{
    auto* page = buildTabPage();
    auto* container = page->findChild<QWidget*>(QStringLiteral("RibbonGroupsContainer"));
    auto* groupsLayout = qobject_cast<QHBoxLayout*>(container->layout());

    // ---- Pages ----
    auto* pages = buildGroup(page, tr("Pages"));
    auto* pagesLayout = new QVBoxLayout(pages);
    pagesLayout->setContentsMargins(4, 4, 4, 4);
    pagesLayout->setSpacing(4);
    auto* pageBreakBtn = makeToolButton(m_actionManager->insertPageBreakAction(), true);
    pagesLayout->addWidget(pageBreakBtn);
    groupsLayout->addWidget(pages);

    // ---- Tables ----
    auto* tables = buildGroup(page, tr("Tables"));
    auto* tablesLayout = new QVBoxLayout(tables);
    tablesLayout->setContentsMargins(4, 4, 4, 4);
    tablesLayout->setSpacing(4);
    tablesLayout->addWidget(makeToolButton(m_actionManager->insertTableAction(), true));
    groupsLayout->addWidget(tables);

    // ---- Illustrations ----
    auto* illust = buildGroup(page, tr("Illustrations"));
    auto* illustLayout = new QHBoxLayout(illust);
    illustLayout->setContentsMargins(4, 4, 4, 4);
    illustLayout->setSpacing(4);
    illustLayout->addWidget(makeToolButton(m_actionManager->insertImageAction(), true));
    illustLayout->addWidget(makeToolButton(m_actionManager->insertShapeAction(), true));
    illustLayout->addWidget(makeToolButton(m_actionManager->insertChartAction(), true));
    groupsLayout->addWidget(illust);

    // ---- Links ----
    auto* links = buildGroup(page, tr("Links"));
    auto* linksLayout = new QHBoxLayout(links);
    linksLayout->setContentsMargins(4, 4, 4, 4);
    linksLayout->setSpacing(4);
    linksLayout->addWidget(makeToolButton(m_actionManager->insertLinkAction(), true));
    linksLayout->addWidget(makeToolButton(m_actionManager->insertSymbolAction(), true));
    groupsLayout->addWidget(links);

    // ---- Text ----
    auto* text = buildGroup(page, tr("Text"));
    auto* textLayout = new QHBoxLayout(text);
    textLayout->setContentsMargins(4, 4, 4, 4);
    textLayout->setSpacing(4);
    textLayout->addWidget(makeToolButton(m_actionManager->insertDateAction(), true));
    textLayout->addWidget(makeToolButton(m_actionManager->insertTimeAction(), true));
    textLayout->addWidget(makeToolButton(m_actionManager->insertHeaderAction(), true));
    textLayout->addWidget(makeToolButton(m_actionManager->insertFooterAction(), true));
    auto* horizontalLineBtn = makeToolButton(m_actionManager->insertHorizontalLineAction(), true);
    textLayout->addWidget(horizontalLineBtn);
    textLayout->addWidget(makeToolButton(m_actionManager->insertVideoAction(), true));
    groupsLayout->addWidget(text);

    finishTabPage(groupsLayout);
    m_tabWidget->addTab(page, tr("Insert"));
}

// ====================================================================
// Tab: Page Layout
// ====================================================================
void RibbonBar::buildPageLayoutTab()
{
    auto* page = buildTabPage();
    auto* container = page->findChild<QWidget*>(QStringLiteral("RibbonGroupsContainer"));
    auto* groupsLayout = qobject_cast<QHBoxLayout*>(container->layout());

    // ---- Page Setup ----
    auto* pageSetup = buildGroup(page, tr("Page Setup"));
    auto* pageSetupLayout = new QHBoxLayout(pageSetup);
    pageSetupLayout->setContentsMargins(4, 4, 4, 4);
    pageSetupLayout->setSpacing(4);
    pageSetupLayout->addWidget(makeToolButton(m_actionManager->pageSizeAction(), true));
    pageSetupLayout->addWidget(makeToolButton(m_actionManager->pageMarginsAction(), true));
    pageSetupLayout->addWidget(makeToolButton(m_actionManager->pageOrientationAction(), true));
    pageSetupLayout->addWidget(makeToolButton(m_actionManager->pageBackgroundAction(), true));
    groupsLayout->addWidget(pageSetup);

    finishTabPage(groupsLayout);
    m_tabWidget->addTab(page, tr("Page Layout"));
}

// ====================================================================
// Tab: Review
// ====================================================================
void RibbonBar::buildReviewTab()
{
    auto* page = buildTabPage();
    auto* container = page->findChild<QWidget*>(QStringLiteral("RibbonGroupsContainer"));
    auto* groupsLayout = qobject_cast<QHBoxLayout*>(container->layout());

    // ---- Proofing ----
    auto* proofing = buildGroup(page, tr("Proofing"));
    auto* proofingLayout = new QHBoxLayout(proofing);
    proofingLayout->setContentsMargins(4, 4, 4, 4);
    proofingLayout->setSpacing(4);
    proofingLayout->addWidget(makeToolButton(m_actionManager->spellCheckAction(), true));
    proofingLayout->addWidget(makeToolButton(m_actionManager->translateAction(), true));
    proofingLayout->addWidget(makeToolButton(m_actionManager->wordCountAction(), true));
    groupsLayout->addWidget(proofing);

    // ---- Speech ----
    auto* speech = buildGroup(page, tr("Speech"));
    auto* speechLayout = new QVBoxLayout(speech);
    speechLayout->setContentsMargins(4, 4, 4, 4);
    speechLayout->setSpacing(4);
    speechLayout->addWidget(makeToolButton(m_actionManager->ttsAction(), true));
    groupsLayout->addWidget(speech);

    finishTabPage(groupsLayout);
    m_tabWidget->addTab(page, tr("Review"));
}

// ====================================================================
// Tab: View
// ====================================================================
void RibbonBar::buildViewTab()
{
    auto* page = buildTabPage();
    auto* container = page->findChild<QWidget*>(QStringLiteral("RibbonGroupsContainer"));
    auto* groupsLayout = qobject_cast<QHBoxLayout*>(container->layout());

    // ---- Zoom ----
    auto* zoom = buildGroup(page, tr("Zoom"));
    auto* zoomLayout = new QVBoxLayout(zoom);
    zoomLayout->setContentsMargins(4, 4, 4, 4);
    zoomLayout->setSpacing(4);

    auto* zoomBtnRow = new QHBoxLayout();
    zoomBtnRow->setSpacing(4);
    zoomBtnRow->addWidget(makeToolButton(m_actionManager->zoomOutAction(), true));
    zoomBtnRow->addWidget(makeToolButton(m_actionManager->zoomResetAction(), true));
    zoomBtnRow->addWidget(makeToolButton(m_actionManager->zoomInAction(), true));
    zoomLayout->addLayout(zoomBtnRow);

    groupsLayout->addWidget(zoom);

    // ---- Show / Hide ----
    auto* showHide = buildGroup(page, tr("Show / Hide"));
    auto* showHideLayout = new QHBoxLayout(showHide);
    showHideLayout->setContentsMargins(4, 4, 4, 4);
    showHideLayout->setSpacing(4);
    showHideLayout->addWidget(makeToolButton(m_actionManager->showRulerAction(), true));
    showHideLayout->addWidget(makeToolButton(m_actionManager->showStatusBarAction(), true));
    groupsLayout->addWidget(showHide);

    finishTabPage(groupsLayout);
    m_tabWidget->addTab(page, tr("View"));
}

// ====================================================================
// Tab: Help
// ====================================================================
void RibbonBar::buildHelpTab()
{
    auto* page = buildTabPage();
    auto* container = page->findChild<QWidget*>(QStringLiteral("RibbonGroupsContainer"));
    auto* groupsLayout = qobject_cast<QHBoxLayout*>(container->layout());

    // ---- Help ----
    auto* help = buildGroup(page, tr("Help"));
    auto* helpLayout = new QHBoxLayout(help);
    helpLayout->setContentsMargins(4, 4, 4, 4);
    helpLayout->setSpacing(4);
    helpLayout->addWidget(makeToolButton(m_actionManager->onlineHelpAction(), true));
    helpLayout->addWidget(makeToolButton(m_actionManager->websiteAction(), true));
    helpLayout->addWidget(makeToolButton(m_actionManager->checkUpdatesAction(), true));
    helpLayout->addWidget(makeToolButton(m_actionManager->pluginsAction(), true));
    helpLayout->addWidget(makeToolButton(m_actionManager->keyboardShortcutsAction(), true));
    helpLayout->addWidget(makeToolButton(m_actionManager->aboutAction(), true));
    groupsLayout->addWidget(help);

    finishTabPage(groupsLayout);
    m_tabWidget->addTab(page, tr("Help"));
}

// ====================================================================
// Contextual tab: Table
// ====================================================================
QWidget* RibbonBar::buildTableTab()
{
    auto* page = buildTabPage();
    auto* container = page->findChild<QWidget*>(QStringLiteral("RibbonGroupsContainer"));
    auto* groupsLayout = qobject_cast<QHBoxLayout*>(container->layout());

    // Table actions operate on the current editor's table (set via
    // setCurrentEditor()). The lambdas capture 'this' so they read the
    // live editor pointer at trigger time.
    auto* insertRowAbove = new QAction(tr("Insert Row Above"), this);
    connect(insertRowAbove, &QAction::triggered, this, [this]() {
        if (m_currentEditor)
            m_currentEditor->insertTableRowAbove();
    });
    auto* insertRowBelow = new QAction(tr("Insert Row Below"), this);
    connect(insertRowBelow, &QAction::triggered, this, [this]() {
        if (m_currentEditor)
            m_currentEditor->insertTableRowBelow();
    });
    auto* deleteRow = new QAction(tr("Delete Row"), this);
    connect(deleteRow, &QAction::triggered, this, [this]() {
        if (m_currentEditor)
            m_currentEditor->deleteTableRow();
    });
    auto* insertColLeft = new QAction(tr("Insert Column Left"), this);
    connect(insertColLeft, &QAction::triggered, this, [this]() {
        if (m_currentEditor)
            m_currentEditor->insertTableColumnLeft();
    });
    auto* insertColRight = new QAction(tr("Insert Column Right"), this);
    connect(insertColRight, &QAction::triggered, this, [this]() {
        if (m_currentEditor)
            m_currentEditor->insertTableColumnRight();
    });
    auto* deleteCol = new QAction(tr("Delete Column"), this);
    connect(deleteCol, &QAction::triggered, this, [this]() {
        if (m_currentEditor)
            m_currentEditor->deleteTableColumn();
    });

    // ---- Table ----
    auto* tableGroup = buildGroup(page, tr("Table"));
    auto* tableLayout = new QHBoxLayout(tableGroup);
    tableLayout->setContentsMargins(4, 4, 4, 4);
    tableLayout->setSpacing(4);
    tableLayout->addWidget(makeToolButton(insertRowAbove));
    tableLayout->addWidget(makeToolButton(insertRowBelow));
    tableLayout->addWidget(makeToolButton(deleteRow));
    tableLayout->addWidget(makeToolButton(insertColLeft));
    tableLayout->addWidget(makeToolButton(insertColRight));
    tableLayout->addWidget(makeToolButton(deleteCol));
    groupsLayout->addWidget(tableGroup);

    // ---- Table Properties ----
    auto* propsGroup = buildGroup(page, tr("Table Properties"));
    auto* propsLayout = new QVBoxLayout(propsGroup);
    propsLayout->setContentsMargins(4, 4, 4, 4);
    propsLayout->setSpacing(4);

    auto* bordersRow = new QHBoxLayout();
    bordersRow->setSpacing(4);
    bordersRow->addWidget(makeToolButton(m_actionManager->tableBordersAction(), false, tr("Borders")));
    bordersRow->addWidget(makeToolButton(m_actionManager->tableShadingAction(), false, tr("Shading")));
    propsLayout->addLayout(bordersRow);

    auto* alignRow = new QHBoxLayout();
    alignRow->setSpacing(4);
    alignRow->addWidget(makeToolButton(m_actionManager->tableAlignLeftAction(), false, tr("Left")));
    alignRow->addWidget(makeToolButton(m_actionManager->tableAlignCenterAction(), false, tr("Center")));
    alignRow->addWidget(makeToolButton(m_actionManager->tableAlignRightAction(), false, tr("Right")));
    alignRow->addWidget(makeToolButton(m_actionManager->tableAlignJustifyAction(), false, tr("Justify")));
    propsLayout->addLayout(alignRow);

    groupsLayout->addWidget(propsGroup);

    // ---- Table Styles gallery ----
    auto buildTableStyle = [this](const QString& name, const QColor& fill, const QColor& accent,
                                   bool borders) {
        ObjectStyleGallery::StyleDef def;
        def.name = name;
        def.preview = renderStylePreview(fill, accent, 44);
        def.apply = [this, borders]() {
            if (m_currentEditor)
                m_currentEditor->setTableBorders(borders);
        };
        return def;
    };

    QList<ObjectStyleGallery::StyleDef> tableStyles = {
        buildTableStyle(tr("Simple Table"), QColor(0xF2, 0xF2, 0xF2), QColor(0xD9, 0xD9, 0xD9), false),
        buildTableStyle(tr("Grid Table"), Qt::white, QColor(0x2E, 0x74, 0xB5), true),
        buildTableStyle(tr("List Table"), QColor(0xE7, 0xE6, 0xE6), QColor(0xBF, 0xBF, 0xBF), false),
        buildTableStyle(tr("Classic Table"), Qt::white, QColor(0x1F, 0x49, 0x7D), true),
    };

    auto* tableStyleGallery = new ObjectStyleGallery(tableStyles, page);
    auto* galleryGroup = buildGroup(page, tr("Table Styles"));
    auto* galleryLayout = new QVBoxLayout(galleryGroup);
    galleryLayout->setContentsMargins(4, 4, 4, 4);
    galleryLayout->setSpacing(4);
    galleryLayout->addWidget(tableStyleGallery);
    groupsLayout->addWidget(galleryGroup);

    finishTabPage(groupsLayout);
    return page;
}

// ====================================================================
// Contextual tab: Image
// ====================================================================
QWidget* RibbonBar::buildImageTab()
{
    auto* page = buildTabPage();
    auto* container = page->findChild<QWidget*>(QStringLiteral("RibbonGroupsContainer"));
    auto* groupsLayout = qobject_cast<QHBoxLayout*>(container->layout());

    auto* resetSize = new QAction(tr("Reset Size"), this);
    connect(resetSize, &QAction::triggered, this, [this]() {
        if (m_currentEditor)
            m_currentEditor->resetImageSize();
    });

    // ---- Image ----
    auto* imageGroup = buildGroup(page, tr("Image"));
    auto* imageLayout = new QVBoxLayout(imageGroup);
    imageLayout->setContentsMargins(4, 4, 4, 4);
    imageLayout->setSpacing(4);

    // Reset Size button.
    imageLayout->addWidget(makeToolButton(resetSize));

    // Size controls: width/height spinboxes in cm.
    auto* sizeRow = new QHBoxLayout();
    sizeRow->setSpacing(4);

    auto* widthLabel = new QLabel(tr("W:"));
    widthLabel->setFixedSize(14, 14);
    sizeRow->addWidget(widthLabel);

    auto* widthSpin = new QDoubleSpinBox();
    widthSpin->setRange(0, 200);
    widthSpin->setDecimals(1);
    widthSpin->setSuffix(QStringLiteral(" cm"));
    widthSpin->setFixedWidth(70);
    connect(widthSpin, qOverload<double>(&QDoubleSpinBox::valueChanged), this, [this](double val) {
        if (m_currentEditor)
            m_currentEditor->setObjectSize(val, -1);
    });
    sizeRow->addWidget(widthSpin);

    auto* heightLabel = new QLabel(tr("H:"));
    heightLabel->setFixedSize(14, 14);
    sizeRow->addWidget(heightLabel);

    auto* heightSpin = new QDoubleSpinBox();
    heightSpin->setRange(0, 200);
    heightSpin->setDecimals(1);
    heightSpin->setSuffix(QStringLiteral(" cm"));
    heightSpin->setFixedWidth(70);
    connect(heightSpin, qOverload<double>(&QDoubleSpinBox::valueChanged), this, [this](double val) {
        if (m_currentEditor)
            m_currentEditor->setObjectSize(-1, val);
    });
    sizeRow->addWidget(heightSpin);

    imageLayout->addLayout(sizeRow);

    groupsLayout->addWidget(imageGroup);

    // ---- Image Properties ----
    auto* propsGroup = buildGroup(page, tr("Image Properties"));
    auto* propsLayout = new QVBoxLayout(propsGroup);
    propsLayout->setContentsMargins(4, 4, 4, 4);
    propsLayout->setSpacing(4);

    propsLayout->addWidget(makeToolButton(m_actionManager->imageWrapTextAction(), false, tr("Wrap Text")));
    propsLayout->addWidget(makeToolButton(m_actionManager->imageAltTextAction(), false, tr("Alt Text")));
    propsLayout->addWidget(makeToolButton(m_actionManager->imagePositionAction(), false, tr("Position")));

    groupsLayout->addWidget(propsGroup);

    // ---- Picture Styles gallery ----
    auto buildPicStyle = [this](const QString& name, const QColor& fill, const QColor& accent) {
        ObjectStyleGallery::StyleDef def;
        def.name = name;
        def.preview = renderStylePreview(fill, accent, 44);
        def.apply = [this, name]() {
            if (m_currentEditor)
            {
                // Apply a simple border/shadow style via a named property
                // that future rendering/export can read.
                QTextCursor cursor = m_currentEditor->textCursor();
                if (cursor.charFormat().isImageFormat())
                {
                    QTextImageFormat fmt = cursor.charFormat().toImageFormat();
                    fmt.setProperty(QTextFormat::UserProperty + 10, name);
                    m_currentEditor->textCursor().mergeCharFormat(fmt);
                    m_currentEditor->setTextCursor(m_currentEditor->textCursor());
                }
            }
        };
        return def;
    };

    QList<ObjectStyleGallery::StyleDef> picStyles = {
        buildPicStyle(tr("Simple Frame"), QColor(0xFF, 0xFF, 0xFF), QColor(0x80, 0x80, 0x80)),
        buildPicStyle(tr("Soft Edge"), QColor(0xF2, 0xF2, 0xF2), QColor(0x2E, 0x74, 0xB5)),
        buildPicStyle(tr("Bordered"), QColor(0xFF, 0xFF, 0xFF), QColor(0xC0, 0x00, 0x00)),
        buildPicStyle(tr("Reflection"), QColor(0xF7, 0xF9, 0xFC), QColor(0x1F, 0x49, 0x7D)),
    };

    auto* picStyleGallery = new ObjectStyleGallery(picStyles, page);
    auto* galleryGroup = buildGroup(page, tr("Picture Styles"));
    auto* galleryLayout = new QVBoxLayout(galleryGroup);
    galleryLayout->setContentsMargins(4, 4, 4, 4);
    galleryLayout->setSpacing(4);
    galleryLayout->addWidget(picStyleGallery);
    groupsLayout->addWidget(galleryGroup);

    finishTabPage(groupsLayout);
    return page;
}

// ====================================================================
// Contextual tab: Shape
// ====================================================================
QWidget* RibbonBar::buildShapeTab()
{
    auto* page = buildTabPage();
    auto* container = page->findChild<QWidget*>(QStringLiteral("RibbonGroupsContainer"));
    auto* groupsLayout = qobject_cast<QHBoxLayout*>(container->layout());

    auto* resetSize = new QAction(tr("Reset Size"), this);
    connect(resetSize, &QAction::triggered, this, [this]() {
        if (m_currentEditor)
            m_currentEditor->resetImageSize();
    });

    // ---- Shape ----
    auto* shapeGroup = buildGroup(page, tr("Shape"));
    auto* shapeLayout = new QVBoxLayout(shapeGroup);
    shapeLayout->setContentsMargins(4, 4, 4, 4);
    shapeLayout->setSpacing(4);

    shapeLayout->addWidget(makeToolButton(resetSize));

    // Size controls.
    auto* sizeRow = new QHBoxLayout();
    sizeRow->setSpacing(4);

    auto* widthLabel = new QLabel(tr("W:"));
    widthLabel->setFixedSize(14, 14);
    sizeRow->addWidget(widthLabel);

    auto* widthSpin = new QDoubleSpinBox();
    widthSpin->setRange(0, 200);
    widthSpin->setDecimals(1);
    widthSpin->setSuffix(QStringLiteral(" cm"));
    widthSpin->setFixedWidth(70);
    connect(widthSpin, qOverload<double>(&QDoubleSpinBox::valueChanged), this, [this](double val) {
        if (m_currentEditor)
            m_currentEditor->setObjectSize(val, -1);
    });
    sizeRow->addWidget(widthSpin);

    auto* heightLabel = new QLabel(tr("H:"));
    heightLabel->setFixedSize(14, 14);
    sizeRow->addWidget(heightLabel);

    auto* heightSpin = new QDoubleSpinBox();
    heightSpin->setRange(0, 200);
    heightSpin->setDecimals(1);
    heightSpin->setSuffix(QStringLiteral(" cm"));
    heightSpin->setFixedWidth(70);
    connect(heightSpin, qOverload<double>(&QDoubleSpinBox::valueChanged), this, [this](double val) {
        if (m_currentEditor)
            m_currentEditor->setObjectSize(-1, val);
    });
    sizeRow->addWidget(heightSpin);

    shapeLayout->addLayout(sizeRow);

    groupsLayout->addWidget(shapeGroup);

    // ---- Shape Properties ----
    auto* propsGroup = buildGroup(page, tr("Shape Properties"));
    auto* propsLayout = new QVBoxLayout(propsGroup);
    propsLayout->setContentsMargins(4, 4, 4, 4);
    propsLayout->setSpacing(4);

    propsLayout->addWidget(makeToolButton(m_actionManager->shapeFillAction(), false, tr("Fill")));
    propsLayout->addWidget(makeToolButton(m_actionManager->shapeOutlineAction(), false, tr("Outline")));

    groupsLayout->addWidget(propsGroup);

    // ---- Shape Styles gallery ----
    auto buildShapeStyle = [this](const QString& name, const QColor& fill, const QColor& accent) {
        ObjectStyleGallery::StyleDef def;
        def.name = name;
        def.preview = renderStylePreview(fill, accent, 44);
        def.apply = [this, name]() {
            if (m_currentEditor)
            {
                QTextCursor cursor = m_currentEditor->textCursor();
                if (cursor.charFormat().isImageFormat())
                {
                    const QString userProp =
                        cursor.charFormat().property(QTextFormat::UserProperty).toString();
                    if (userProp != QStringLiteral("shape"))
                        return;
                    QTextImageFormat fmt = cursor.charFormat().toImageFormat();
                    fmt.setProperty(QTextFormat::UserProperty + 10, name);
                    cursor.mergeCharFormat(fmt);
                    m_currentEditor->setTextCursor(cursor);
                }
            }
        };
        return def;
    };

    QList<ObjectStyleGallery::StyleDef> shapeStyles = {
        buildShapeStyle(tr("Simple Shape"), QColor(0xFF, 0xFF, 0xFF), QColor(0x00, 0x00, 0x00)),
        buildShapeStyle(tr("Colored Shape"), QColor(0x2E, 0x74, 0xB5), QColor(0x1F, 0x49, 0x7D)),
        buildShapeStyle(tr("Outlined Shape"), QColor(0xFF, 0xFF, 0xFF), QColor(0xC0, 0x00, 0x00)),
        buildShapeStyle(tr("Subtle Shape"), QColor(0xF2, 0xF2, 0xF2), QColor(0x80, 0x80, 0x80)),
    };

    auto* shapeStyleGallery = new ObjectStyleGallery(shapeStyles, page);
    auto* galleryGroup = buildGroup(page, tr("Shape Styles"));
    auto* galleryLayout = new QVBoxLayout(galleryGroup);
    galleryLayout->setContentsMargins(4, 4, 4, 4);
    galleryLayout->setSpacing(4);
    galleryLayout->addWidget(shapeStyleGallery);
    groupsLayout->addWidget(galleryGroup);

    finishTabPage(groupsLayout);
    return page;
}

// ====================================================================
// Contextual tab: Chart
// ====================================================================
QWidget* RibbonBar::buildChartTab()
{
    auto* page = buildTabPage();
    auto* container = page->findChild<QWidget*>(QStringLiteral("RibbonGroupsContainer"));
    auto* groupsLayout = qobject_cast<QHBoxLayout*>(container->layout());

    auto* resetSize = new QAction(tr("Reset Size"), this);
    connect(resetSize, &QAction::triggered, this, [this]() {
        if (m_currentEditor)
            m_currentEditor->resetImageSize();
    });

    // ---- Chart ----
    auto* chartGroup = buildGroup(page, tr("Chart"));
    auto* chartLayout = new QVBoxLayout(chartGroup);
    chartLayout->setContentsMargins(4, 4, 4, 4);
    chartLayout->setSpacing(4);

    chartLayout->addWidget(makeToolButton(resetSize));

    // Size controls.
    auto* sizeRow = new QHBoxLayout();
    sizeRow->setSpacing(4);

    auto* widthLabel = new QLabel(tr("W:"));
    widthLabel->setFixedSize(14, 14);
    sizeRow->addWidget(widthLabel);

    auto* widthSpin = new QDoubleSpinBox();
    widthSpin->setRange(0, 200);
    widthSpin->setDecimals(1);
    widthSpin->setSuffix(QStringLiteral(" cm"));
    widthSpin->setFixedWidth(70);
    connect(widthSpin, qOverload<double>(&QDoubleSpinBox::valueChanged), this, [this](double val) {
        if (m_currentEditor)
            m_currentEditor->setObjectSize(val, -1);
    });
    sizeRow->addWidget(widthSpin);

    auto* heightLabel = new QLabel(tr("H:"));
    heightLabel->setFixedSize(14, 14);
    sizeRow->addWidget(heightLabel);

    auto* heightSpin = new QDoubleSpinBox();
    heightSpin->setRange(0, 200);
    heightSpin->setDecimals(1);
    heightSpin->setSuffix(QStringLiteral(" cm"));
    heightSpin->setFixedWidth(70);
    connect(heightSpin, qOverload<double>(&QDoubleSpinBox::valueChanged), this, [this](double val) {
        if (m_currentEditor)
            m_currentEditor->setObjectSize(-1, val);
    });
    sizeRow->addWidget(heightSpin);

    chartLayout->addLayout(sizeRow);

    groupsLayout->addWidget(chartGroup);

    // ---- Chart Properties ----
    auto* propsGroup = buildGroup(page, tr("Chart Properties"));
    auto* propsLayout = new QVBoxLayout(propsGroup);
    propsLayout->setContentsMargins(4, 4, 4, 4);
    propsLayout->setSpacing(4);

    propsLayout->addWidget(makeToolButton(m_actionManager->chartTypeAction(), false, tr("Chart Type")));

    groupsLayout->addWidget(propsGroup);

    // ---- Chart Styles gallery ----
    auto buildChartStyle = [this](const QString& name, const QColor& fill, const QColor& accent) {
        ObjectStyleGallery::StyleDef def;
        def.name = name;
        def.preview = renderStylePreview(fill, accent, 44);
        def.apply = [this, name]() {
            if (m_currentEditor)
            {
                QTextCursor cursor = m_currentEditor->textCursor();
                if (cursor.charFormat().isImageFormat())
                {
                    const QTextImageFormat fmt = cursor.charFormat().toImageFormat();
                    const QString nameStr = fmt.name();
                    if (!nameStr.startsWith(QStringLiteral("chart_")))
                        return;
                    QTextImageFormat newFmt = fmt;
                    newFmt.setProperty(QTextFormat::UserProperty + 10, name);
                    cursor.mergeCharFormat(newFmt);
                    m_currentEditor->setTextCursor(cursor);
                }
            }
        };
        return def;
    };

    QList<ObjectStyleGallery::StyleDef> chartStyles = {
        buildChartStyle(tr("Colorful"), QColor(0x2E, 0x74, 0xB5), QColor(0x1F, 0x49, 0x7D)),
        buildChartStyle(tr("Monochrome"), QColor(0xF2, 0xF2, 0xF2), QColor(0x40, 0x40, 0x40)),
        buildChartStyle(tr("Pastel"), QColor(0xE7, 0xE6, 0xE6), QColor(0xBF, 0xBF, 0xBF)),
        buildChartStyle(tr("Classic"), Qt::white, QColor(0xC0, 0x00, 0x00)),
    };

    auto* chartStyleGallery = new ObjectStyleGallery(chartStyles, page);
    auto* galleryGroup = buildGroup(page, tr("Chart Styles"));
    auto* galleryLayout = new QVBoxLayout(galleryGroup);
    galleryLayout->setContentsMargins(4, 4, 4, 4);
    galleryLayout->setSpacing(4);
    galleryLayout->addWidget(chartStyleGallery);
    groupsLayout->addWidget(galleryGroup);

    finishTabPage(groupsLayout);
    return page;
}

void RibbonBar::setupContextualTabBar()
{
    // Build the contextual pages but do NOT add them to the main tab widget.
    m_tablePage = buildTableTab();
    m_imagePage = buildImageTab();
    m_shapePage = buildShapeTab();
    m_chartPage = buildChartTab();

    // Contextual tab bar sits in the top-right of the main tab bar's row,
    // overlaid via the body grid (no absolute positioning).
    m_contextTabBar = new QTabBar(m_bodyHost);
    m_contextTabBar->setObjectName(QStringLiteral("RibbonContextualTabBar"));
    m_tableTabIndex = m_contextTabBar->addTab(tr("Table"));
    m_imageTabIndex = m_contextTabBar->addTab(tr("Image"));
    m_shapeTabIndex = m_contextTabBar->addTab(tr("Shape"));
    m_chartTabIndex = m_contextTabBar->addTab(tr("Chart"));
    m_contextTabBar->hide();
    m_bodyLayout->addWidget(m_contextTabBar, 0, 0, Qt::AlignTop | Qt::AlignRight);

    // Stacked widget holds the four contextual pages and covers only the
    // main content pane (grid row 1), leaving the main tab bar visible.
    m_contextStack = new QStackedWidget(m_bodyHost);
    m_contextStack->setObjectName(QStringLiteral("RibbonContextualStack"));
    m_tablePage->setObjectName(QStringLiteral("RibbonContextualPageTable"));
    m_imagePage->setObjectName(QStringLiteral("RibbonContextualPageImage"));
    m_shapePage->setObjectName(QStringLiteral("RibbonContextualPageShape"));
    m_chartPage->setObjectName(QStringLiteral("RibbonContextualPageChart"));
    m_contextStack->addWidget(m_tablePage);
    m_contextStack->addWidget(m_imagePage);
    m_contextStack->addWidget(m_shapePage);
    m_contextStack->addWidget(m_chartPage);
    m_contextStack->hide();
    m_bodyLayout->addWidget(m_contextStack, 1, 0);

    connect(m_contextTabBar,
        &QTabBar::currentChanged,
        m_contextStack,
        qOverload<int>(&QStackedWidget::setCurrentIndex));
    connect(
        m_contextStack, &QStackedWidget::currentChanged, this, [this](int) { applyCollapse(); });
}

void RibbonBar::setTableTabVisible(bool visible)
{
    m_tableContextActive = visible;
    updateContextualVisibility();
}

void RibbonBar::setImageTabVisible(bool visible)
{
    m_imageContextActive = visible;
    updateContextualVisibility();
}

void RibbonBar::setShapeTabVisible(bool visible)
{
    m_shapeContextActive = visible;
    updateContextualVisibility();
}

void RibbonBar::setChartTabVisible(bool visible)
{
    m_chartContextActive = visible;
    updateContextualVisibility();
}

void RibbonBar::updateContextualVisibility()
{
    if (!m_contextTabBar || !m_contextStack)
        return;

    // Table takes precedence, then shape, chart, image. All tabs stay
    // registered; only the active header shows via setTabVisible.
    QWidget* targetPage = nullptr;
    int targetIndex = -1;
    QString contextType;
    if (m_tableContextActive)
    {
        targetPage = m_tablePage;
        targetIndex = m_tableTabIndex;
        contextType = QStringLiteral("table");
    }
    else if (m_shapeContextActive)
    {
        targetPage = m_shapePage;
        targetIndex = m_shapeTabIndex;
        contextType = QStringLiteral("shape");
    }
    else if (m_chartContextActive)
    {
        targetPage = m_chartPage;
        targetIndex = m_chartTabIndex;
        contextType = QStringLiteral("chart");
    }
    else if (m_imageContextActive)
    {
        targetPage = m_imagePage;
        targetIndex = m_imageTabIndex;
        contextType = QStringLiteral("image");
    }

    // A dismissal (user clicked a main tab) suppresses only the dismissed
    // target; any change of context — leaving it entirely or switching to
    // a different type — clears the dismissal and may show a tab again.
    if (m_contextDismissed && targetIndex != m_dismissedTabIndex)
        m_contextDismissed = false;

    if (!targetPage || m_contextDismissed)
    {
        // No contextual tab shown: restore the main tabs' selection.
        setMainTabsDeselected(false);
        if (!targetPage)
        {
            m_contextTabBar->setProperty("contextType", QString());
            m_contextTabBar->style()->unpolish(m_contextTabBar);
            m_contextTabBar->style()->polish(m_contextTabBar);
        }
        m_contextTabBar->hide();
        m_contextStack->hide();
        return;
    }

    // If the ribbon is collapsed, expand it first so the contextual tab
    // content is visible.
    if (m_ribbonCollapsed)
        setRibbonCollapsed(false);

    // The contextual tab is the only selected ribbon tab.
    setMainTabsDeselected(true);
    // Reveal and select the target first, so hiding the other tabs
    // cannot leave the bar with no current tab.
    if (targetIndex >= 0)
    {
        m_contextTabBar->setTabVisible(targetIndex, true);
        m_contextTabBar->setCurrentIndex(targetIndex);
    }
    // Hide every non-target contextual tab.
    for (int i = 0; i < m_contextTabBar->count(); ++i)
    {
        if (i != targetIndex)
            m_contextTabBar->setTabVisible(i, false);
    }
    // Tag the bar with the active context type so the theme QSS can
    // paint each contextual tab with its own color.
    m_contextTabBar->setProperty("contextType", contextType);
    m_contextTabBar->style()->unpolish(m_contextTabBar);
    m_contextTabBar->style()->polish(m_contextTabBar);
    m_contextTabBar->show();
    m_contextTabBar->raise();
    m_contextStack->show();
    m_contextStack->raise();
    m_contextStack->setCurrentWidget(targetPage);
    if (m_bodyLayout)
        m_bodyLayout->activate();
    // The contextual page's container width settles after layout
    // activation; collapse it once the layout pass has run.
    QTimer::singleShot(0, this, &RibbonBar::applyCollapse);
}

bool RibbonBar::isContextualShown() const
{
    return m_contextStack && m_contextStack->isVisible();
}

void RibbonBar::dismissContextualTab()
{
    if (!isContextualShown())
        return;
    m_dismissedTabIndex = m_contextTabBar ? m_contextTabBar->currentIndex() : -1;
    m_contextDismissed = true;
    updateContextualVisibility();
}

void RibbonBar::refreshContextualState()
{
    // Pull the editor's current context (rather than trusting edge signals
    // from a previous document) and clear any dismissal.
    m_contextDismissed = false;
    m_dismissedTabIndex = -1;
    m_tableContextActive = m_currentEditor && m_currentEditor->inTable();
    m_imageContextActive = m_currentEditor && m_currentEditor->onImage();
    m_shapeContextActive = m_currentEditor && m_currentEditor->onShape();
    m_chartContextActive = m_currentEditor && m_currentEditor->onChart();
    updateContextualVisibility();
}

void RibbonBar::setMainTabsDeselected(bool deselected)
{
    if (!m_tabWidget)
        return;
    // QTabWidget/QTabBar ignore setCurrentIndex(-1) while tabs exist, so
    // the main selection is only suppressed visually: the dynamic property
    // lets the theme QSS drop the :selected highlight (see
    // QTabWidget[contextualActive="true"] ... in resources/styles/*.qss).
    // The internal current page is preserved, so restoring is just
    // clearing the property, and applyCollapse() state stays valid.
    if (m_tabWidget->property("contextualActive").toBool() == deselected)
        return;
    m_tabWidget->setProperty("contextualActive", deselected);
    m_tabWidget->style()->unpolish(m_tabWidget);
    m_tabWidget->style()->polish(m_tabWidget);
    if (QTabBar* bar = m_tabWidget->tabBar())
    {
        bar->style()->unpolish(bar);
        bar->style()->polish(bar);
        bar->update();
    }
    m_tabWidget->update();
}

void RibbonBar::setCurrentEditor(DocumentEditor* editor)
{
    m_currentEditor = editor;
    refreshContextualState();
}

void RibbonBar::setRibbonCollapsed(bool collapsed)
{
    if (m_ribbonCollapsed == collapsed)
        return;
    m_ribbonCollapsed = collapsed;

    if (collapsed)
    {
        // Dismiss any active contextual tab before collapsing.
        dismissContextualTab();

        // Hide the body pane: shrink the tab widget to just the tab bar row,
        // and shrink the ribbon to top strip + tab bar.
        m_tabWidget->setFixedHeight(m_tabBarHeight);
        setFixedHeight(40 + m_tabBarHeight);
        m_collapseButton->setArrowType(Qt::DownArrow);
        m_collapseButton->setToolTip(tr("Expand the Ribbon"));
    }
    else
    {
        // Restore the full ribbon: tab bar + body pane.
        m_tabWidget->setFixedHeight(m_tabBarHeight + kRibbonBodyHeight + 12);
        setFixedHeight(m_ribbonExpandedHeight);
        m_collapseButton->setArrowType(Qt::UpArrow);
        m_collapseButton->setToolTip(tr("Minimize the Ribbon"));
    }

    // Re-run staged collapse/expand for whichever page is visible.
    applyCollapse();
}

void RibbonBar::toggleRibbonCollapsed()
{
    setRibbonCollapsed(!m_ribbonCollapsed);
}

void RibbonBar::onTabBarDoubleClicked(int /*index*/)
{
    toggleRibbonCollapsed();
}
