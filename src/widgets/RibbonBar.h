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

#include <QAction>
#include <QHash>
#include <QList>
#include <QString>
#include <QWidget>
class ActionManager;
class QDoubleSpinBox;
class QHBoxLayout;
class QGridLayout;
class QTabBar;
class QStackedWidget;
class QTabWidget;
class QToolBar;
class QToolButton;
class QGroupBox;
class QComboBox;
class QSlider;
class QLabel;
class QMenu;
class QWidget;
class StyleGallery;
class ObjectStyleGallery;
class DocumentEditor;

// RibbonBar replaces the traditional menu bar + toolbars with an Office-style
// ribbon: an application button (File), a quick access toolbar, and tabbed
// command groups. All commands are sourced from ActionManager's existing QAction
// objects — no new actions are created here.
class RibbonBar : public QWidget
{
    Q_OBJECT

public:
    explicit RibbonBar(ActionManager* actionManager, QWidget* parent = nullptr);
    ~RibbonBar() override;

    // Contextual tab visibility (called by MainWindow when the active editor
    // enters/leaves a table or image context).
    void setTableTabVisible(bool visible);
    void setImageTabVisible(bool visible);
    void setShapeTabVisible(bool visible);
    void setChartTabVisible(bool visible);
    void setCurrentEditor(DocumentEditor* editor);

    // Ribbon collapse / expand (public API).
    void setRibbonCollapsed(bool collapsed);
    bool isRibbonCollapsed() const { return m_ribbonCollapsed; }
    void toggleRibbonCollapsed();

private:
    // Per-button data captured at creation, used by staged collapsing.
    struct ButtonInfo
    {
        QAction* action = nullptr;
        QString label;
        bool large = false;
        bool iconOnlyBase = false;
        int fullWidth = 0;
    };
    // One ribbon group plus its collapsed-state flyout button.
    struct GroupInfo
    {
        QWidget* page = nullptr;
        QWidget* container = nullptr;
        QHBoxLayout* groupsLayout = nullptr;
        QGroupBox* group = nullptr;
        QToolButton* collapseButton = nullptr;
        QMenu* flyoutMenu = nullptr;
        QWidget* flyoutHolder = nullptr;
        QList<QToolButton*> buttons;
        bool collapsed = false;
    };

    ActionManager* m_actionManager = nullptr;
    QTabWidget* m_tabWidget = nullptr;
    StyleGallery* m_styleGallery = nullptr;
    QToolButton* m_appButton = nullptr;
    QToolButton* m_collapseButton = nullptr;
    QToolBar* m_quickAccessToolbar = nullptr;
    QHash<QToolButton*, ButtonInfo> m_buttonInfo;
    QList<GroupInfo> m_groups;

    // Contextual tabs: shown only when the cursor is in a table or on an
    // image/shape/chart. Both widgets live in m_bodyLayout overlaid on the
    // main tab widget: the tab bar in the main tab bar's row (top-right),
    // the stack over the main content pane only, so the main tab headers
    // stay visible/clickable while a contextual tab is active.
    QTabBar* m_contextTabBar = nullptr;
    QStackedWidget* m_contextStack = nullptr;
    QWidget* m_bodyHost = nullptr;
    QGridLayout* m_bodyLayout = nullptr;
    QWidget* m_tablePage = nullptr;
    QWidget* m_imagePage = nullptr;
    QWidget* m_shapePage = nullptr;
    QWidget* m_chartPage = nullptr;
    int m_tableTabIndex = -1;
    int m_imageTabIndex = -1;
    int m_shapeTabIndex = -1;
    int m_chartTabIndex = -1;
    bool m_tableContextActive = false;
    bool m_imageContextActive = false;
    bool m_shapeContextActive = false;
    bool m_chartContextActive = false;
    // Set when the user clicks a main tab while a contextual tab is shown:
    // suppresses re-showing that same context until the context changes
    // (leaves/re-enters, or switches to a different type).
    bool m_contextDismissed = false;
    int m_dismissedTabIndex = -1;

    // Ribbon collapse state. When collapsed, only the top strip and tab
    // bar row are visible; the body pane (groups) is hidden. Double-clicking
    // a tab header or clicking the collapse button toggles this state.
    bool m_ribbonCollapsed = false;
    int m_ribbonExpandedHeight = 0;
    int m_tabBarHeight = 0;

    DocumentEditor* m_currentEditor = nullptr;

    void resizeEvent(QResizeEvent* event) override;
    void applyCollapse();
    void setGroupIconOnly(const GroupInfo& info, bool iconOnly);
    int pageGroupsWidth(const QList<GroupInfo*>& groups) const;
    QMenu* buildFlyoutMenu(GroupInfo* info);

    void buildRibbon();
    void buildAppButton();
    void setupContextualTabBar();
    void updateContextualVisibility();
    void refreshContextualState();
    void dismissContextualTab();
    bool isContextualShown() const;
    void setMainTabsDeselected(bool deselected);

    // Ribbon collapse / expand
    void onTabBarDoubleClicked(int index);

    QWidget* buildTabPage();
    QGroupBox* buildGroup(QWidget* parent, const QString& title);

    QToolButton* makeToolButton(QAction* action,
        bool large = false,
        const QString& shortText = QString(),
        bool iconOnly = false);
    void finishTabPage(QHBoxLayout* groupsLayout);
    void addCommand(QGroupBox* group, QAction* action, bool large = false);
    void addCommandToLayout(QHBoxLayout* layout, QAction* action);
    void addWidgetToGroup(QGroupBox* group, QWidget* widget);

    void buildHomeTab();
    void buildStylesGroup(QWidget* page, QHBoxLayout* groupsLayout);
    void buildInsertTab();
    void buildPageLayoutTab();
    void buildReviewTab();
    void buildViewTab();
    void buildHelpTab();

    // Contextual tabs (shown only when the relevant object is selected).
    QWidget* buildTableTab();
    QWidget* buildImageTab();
    QWidget* buildShapeTab();
    QWidget* buildChartTab();
};
