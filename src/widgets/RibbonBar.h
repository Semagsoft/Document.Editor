#pragma once

#include <QAction>
#include <QWidget>
class ActionManager;
class QHBoxLayout;
class QTabWidget;
class QToolBar;
class QToolButton;
class QGroupBox;
class QComboBox;
class QSlider;
class QLabel;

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

private:
    ActionManager* m_actionManager = nullptr;
    QTabWidget* m_tabWidget = nullptr;
    QToolButton* m_appButton = nullptr;
    QToolBar* m_quickAccessToolbar = nullptr;

    void buildRibbon();
    void buildAppButton();

    QWidget* buildTabPage();
    QGroupBox* buildGroup(QWidget* parent, const QString& title);

    QToolButton* makeToolButton(QAction* action, bool large = false);
    void addCommand(QGroupBox* group, QAction* action, bool large = false);
    void addCommandToLayout(QHBoxLayout* layout, QAction* action);
    void addWidgetToGroup(QGroupBox* group, QWidget* widget);

    void buildHomeTab();
    void buildInsertTab();
    void buildPageLayoutTab();
    void buildReviewTab();
    void buildViewTab();
    void buildHelpTab();
};
