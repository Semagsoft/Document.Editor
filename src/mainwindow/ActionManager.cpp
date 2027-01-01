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
#include "ActionManager.h"
#include "editor/DocumentEditor.h"
#include "editor/DocumentManager.h"
#include "mainwindow/StatusBarManager.h"

#include <QComboBox>
#include <QFile>
#include <QFileInfo>
#include <QFontDatabase>
#include <QIcon>
#include <QLabel>
#include <QMainWindow>
#include <QMenu>
#include <QMenuBar>
#include <QSlider>
#include <QStyle>
#include <QToolBar>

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

ActionManager::ActionManager(QObject* parent) : QObject(parent) { }

// ============================================================
// Getter implementations
// ============================================================

// File actions
QAction* ActionManager::newAction() const
{
    return m_newAction;
}
QAction* ActionManager::openAction() const
{
    return m_openAction;
}
QAction* ActionManager::closeAction() const
{
    return m_closeAction;
}
QAction* ActionManager::closeAllAction() const
{
    return m_closeAllAction;
}
QAction* ActionManager::closeAllButThisAction() const
{
    return m_closeAllButThisAction;
}
QAction* ActionManager::saveAction() const
{
    return m_saveAction;
}
QAction* ActionManager::saveAsAction() const
{
    return m_saveAsAction;
}
QAction* ActionManager::saveCopyAction() const
{
    return m_saveCopyAction;
}
QAction* ActionManager::saveAllAction() const
{
    return m_saveAllAction;
}
QAction* ActionManager::revertAction() const
{
    return m_revertAction;
}
QAction* ActionManager::printAction() const
{
    return m_printAction;
}
QAction* ActionManager::pageSetupAction() const
{
    return m_pageSetupAction;
}
QAction* ActionManager::exitAction() const
{
    return m_exitAction;
}

// Import/Export actions
QAction* ActionManager::importFtpAction() const
{
    return m_importFtpAction;
}
QAction* ActionManager::importArchiveAction() const
{
    return m_importArchiveAction;
}
QAction* ActionManager::importImageAction() const
{
    return m_importImageAction;
}
QAction* ActionManager::exportHtmlAction() const
{
    return m_exportHtmlAction;
}
QAction* ActionManager::exportEmailAction() const
{
    return m_exportEmailAction;
}
QAction* ActionManager::exportFtpAction() const
{
    return m_exportFtpAction;
}
QAction* ActionManager::exportPdfAction() const
{
    return m_exportPdfAction;
}
QAction* ActionManager::exportArchiveAction() const
{
    return m_exportArchiveAction;
}
QAction* ActionManager::exportImageAction() const
{
    return m_exportImageAction;
}
QAction* ActionManager::exportSoundAction() const
{
    return m_exportSoundAction;
}

// Edit actions
QAction* ActionManager::undoAction() const
{
    return m_undoAction;
}
QAction* ActionManager::redoAction() const
{
    return m_redoAction;
}
QAction* ActionManager::cutAction() const
{
    return m_cutAction;
}
QAction* ActionManager::copyAction() const
{
    return m_copyAction;
}
QAction* ActionManager::pasteAction() const
{
    return m_pasteAction;
}
QAction* ActionManager::pasteTextAction() const
{
    return m_pasteTextAction;
}
QAction* ActionManager::pasteMergeFormattingAction() const
{
    return m_pasteMergeFormattingAction;
}
QAction* ActionManager::pasteMarkdownAction() const
{
    return m_pasteMarkdownAction;
}
QAction* ActionManager::pasteImageAction() const
{
    return m_pasteImageAction;
}
QAction* ActionManager::deleteAction() const
{
    return m_deleteAction;
}
QAction* ActionManager::selectAllAction() const
{
    return m_selectAllAction;
}
QAction* ActionManager::findAction() const
{
    return m_findAction;
}
QAction* ActionManager::replaceAction() const
{
    return m_replaceAction;
}
QAction* ActionManager::goToAction() const
{
    return m_goToAction;
}
QAction* ActionManager::goToPageAction() const
{
    return m_goToPageAction;
}

// Font actions
QAction* ActionManager::boldAction() const
{
    return m_boldAction;
}
QAction* ActionManager::italicAction() const
{
    return m_italicAction;
}
QAction* ActionManager::underlineAction() const
{
    return m_underlineAction;
}
QAction* ActionManager::strikethroughAction() const
{
    return m_strikethroughAction;
}
QAction* ActionManager::subscriptAction() const
{
    return m_subscriptAction;
}
QAction* ActionManager::superscriptAction() const
{
    return m_superscriptAction;
}
QAction* ActionManager::clearFormattingAction() const
{
    return m_clearFormattingAction;
}
QAction* ActionManager::fontFaceAction() const
{
    return m_fontFaceAction;
}
QAction* ActionManager::fontSizeAction() const
{
    return m_fontSizeAction;
}
QAction* ActionManager::fontColorAction() const
{
    return m_fontColorAction;
}
QAction* ActionManager::highlightColorAction() const
{
    return m_highlightColorAction;
}
QComboBox* ActionManager::fontCombo() const
{
    return m_fontCombo;
}
QComboBox* ActionManager::fontSizeCombo() const
{
    return m_fontSizeCombo;
}

// Paragraph actions
QAction* ActionManager::alignLeftAction() const
{
    return m_alignLeftAction;
}
QAction* ActionManager::alignCenterAction() const
{
    return m_alignCenterAction;
}
QAction* ActionManager::alignRightAction() const
{
    return m_alignRightAction;
}
QAction* ActionManager::alignJustifyAction() const
{
    return m_alignJustifyAction;
}
QAction* ActionManager::bulletListAction() const
{
    return m_bulletListAction;
}
QAction* ActionManager::numberListAction() const
{
    return m_numberListAction;
}
QAction* ActionManager::indentMoreAction() const
{
    return m_indentMoreAction;
}
QAction* ActionManager::indentLessAction() const
{
    return m_indentLessAction;
}
QAction* ActionManager::lineSpacingAction() const
{
    return m_lineSpacingAction;
}
QAction* ActionManager::leftToRightAction() const
{
    return m_leftToRightAction;
}
QAction* ActionManager::rightToLeftAction() const
{
    return m_rightToLeftAction;
}

// Insert actions
QAction* ActionManager::insertTableAction() const
{
    return m_insertTableAction;
}
QAction* ActionManager::insertImageAction() const
{
    return m_insertImageAction;
}
QAction* ActionManager::insertShapeAction() const
{
    return m_insertShapeAction;
}
QAction* ActionManager::insertChartAction() const
{
    return m_insertChartAction;
}
QAction* ActionManager::insertLinkAction() const
{
    return m_insertLinkAction;
}
QAction* ActionManager::insertSymbolAction() const
{
    return m_insertSymbolAction;
}
QAction* ActionManager::insertHorizontalLineAction() const
{
    return m_insertHorizontalLineAction;
}
QAction* ActionManager::insertDateAction() const
{
    return m_insertDateAction;
}
QAction* ActionManager::insertTimeAction() const
{
    return m_insertTimeAction;
}
QAction* ActionManager::insertVideoAction() const
{
    return m_insertVideoAction;
}
QAction* ActionManager::insertHeaderAction() const
{
    return m_insertHeaderAction;
}
QAction* ActionManager::insertFooterAction() const
{
    return m_insertFooterAction;
}
QAction* ActionManager::insertPageBreakAction() const
{
    return m_insertPageBreakAction;
}

// Table formatting actions (contextual tab)
QAction* ActionManager::tableBordersAction() const { return m_tableBordersAction; }
QAction* ActionManager::tableShadingAction() const { return m_tableShadingAction; }
QAction* ActionManager::tableAlignLeftAction() const { return m_tableAlignLeftAction; }
QAction* ActionManager::tableAlignCenterAction() const { return m_tableAlignCenterAction; }
QAction* ActionManager::tableAlignRightAction() const { return m_tableAlignRightAction; }
QAction* ActionManager::tableAlignJustifyAction() const { return m_tableAlignJustifyAction; }

// Image formatting actions (contextual tab)
QAction* ActionManager::imageWrapTextAction() const { return m_imageWrapTextAction; }
QAction* ActionManager::imageAltTextAction() const { return m_imageAltTextAction; }
QAction* ActionManager::imagePositionAction() const { return m_imagePositionAction; }

// Shape formatting actions (contextual tab)
QAction* ActionManager::shapeFillAction() const { return m_shapeFillAction; }
QAction* ActionManager::shapeOutlineAction() const { return m_shapeOutlineAction; }

// Chart formatting actions (contextual tab)
QAction* ActionManager::chartTypeAction() const { return m_chartTypeAction; }

// Page Layout actions
QAction* ActionManager::pageSizeAction() const
{
    return m_pageSizeAction;
}
QAction* ActionManager::pageMarginsAction() const
{
    return m_pageMarginsAction;
}
QAction* ActionManager::pageOrientationAction() const
{
    return m_pageOrientationAction;
}
QAction* ActionManager::pageBackgroundAction() const
{
    return m_pageBackgroundAction;
}

// Review actions
QAction* ActionManager::spellCheckAction() const
{
    return m_spellCheckAction;
}
QAction* ActionManager::translateAction() const
{
    return m_translateAction;
}
QAction* ActionManager::wordCountAction() const
{
    return m_wordCountAction;
}
QAction* ActionManager::ttsAction() const
{
    return m_ttsAction;
}

// Case actions
QAction* ActionManager::changeCaseToUpperAction() const
{
    return m_changeCaseToUpperAction;
}
QAction* ActionManager::changeCaseToLowerAction() const
{
    return m_changeCaseToLowerAction;
}
QAction* ActionManager::changeCaseToTitleAction() const
{
    return m_changeCaseToTitleAction;
}
QAction* ActionManager::changeCaseToSentenceAction() const
{
    return m_changeCaseToSentenceAction;
}
QAction* ActionManager::changeCaseToggleAction() const
{
    return m_changeCaseToggleAction;
}

// Paragraph styles (Styles gallery on the Home tab)
QAction* ActionManager::styleNormalAction() const { return m_styleNormalAction; }
QAction* ActionManager::styleNoSpacingAction() const { return m_styleNoSpacingAction; }
QAction* ActionManager::styleHeading1Action() const { return m_styleHeading1Action; }
QAction* ActionManager::styleHeading2Action() const { return m_styleHeading2Action; }
QAction* ActionManager::styleHeading3Action() const { return m_styleHeading3Action; }
QAction* ActionManager::styleTitleAction() const { return m_styleTitleAction; }
QAction* ActionManager::styleSubtitleAction() const { return m_styleSubtitleAction; }
QAction* ActionManager::styleStrongAction() const { return m_styleStrongAction; }
QAction* ActionManager::styleEmphasisAction() const { return m_styleEmphasisAction; }
QAction* ActionManager::styleSubtleEmphasisAction() const { return m_styleSubtleEmphasisAction; }
QAction* ActionManager::styleIntenseEmphasisAction() const { return m_styleIntenseEmphasisAction; }
QAction* ActionManager::styleQuoteAction() const { return m_styleQuoteAction; }
QAction* ActionManager::styleIntenseQuoteAction() const { return m_styleIntenseQuoteAction; }

// Options action
QAction* ActionManager::optionsAction() const
{
    return m_optionsAction;
}

// View actions
QAction* ActionManager::zoomInAction() const
{
    return m_zoomInAction;
}
QAction* ActionManager::zoomOutAction() const
{
    return m_zoomOutAction;
}
QAction* ActionManager::zoomResetAction() const
{
    return m_zoomResetAction;
}
QSlider* ActionManager::zoomSlider() const
{
    return m_zoomSlider;
}
QAction* ActionManager::showRulerAction() const
{
    return m_showRulerAction;
}
QAction* ActionManager::showStatusBarAction() const
{
    return m_showStatusBarAction;
}

QAction* ActionManager::splitPaneAction() const
{
    return m_splitPaneAction;
}

// Help actions
QAction* ActionManager::aboutAction() const
{
    return m_aboutAction;
}
QAction* ActionManager::checkUpdatesAction() const
{
    return m_checkUpdatesAction;
}
QAction* ActionManager::onlineHelpAction() const
{
    return m_onlineHelpAction;
}
QAction* ActionManager::websiteAction() const
{
    return m_websiteAction;
}
QAction* ActionManager::pluginsAction() const
{
    return m_pluginsAction;
}
QAction* ActionManager::keyboardShortcutsAction() const
{
    return m_keyboardShortcutsAction;
}

// Theme actions
QAction* ActionManager::themeOffice2010Action() const
{
    return m_themeOffice2010Action;
}
QAction* ActionManager::themeOffice2010SilverAction() const
{
    return m_themeOffice2010SilverAction;
}
QAction* ActionManager::themeOffice2010BlackAction() const
{
    return m_themeOffice2010BlackAction;
}
QAction* ActionManager::themeOffice2013Action() const
{
    return m_themeOffice2013Action;
}
QAction* ActionManager::themeWindows8Action() const
{
    return m_themeWindows8Action;
}
QAction* ActionManager::themeDarkAction() const
{
    return m_themeDarkAction;
}

QAction* ActionManager::themeSystemAction() const
{
    return m_themeSystemAction;
}

// Menus
QMenu* ActionManager::fileMenu() const
{
    return m_fileMenu;
}
QMenu* ActionManager::editMenu() const
{
    return m_editMenu;
}
QMenu* ActionManager::insertMenu() const
{
    return m_insertMenu;
}
QMenu* ActionManager::formatMenu() const
{
    return m_formatMenu;
}
QMenu* ActionManager::viewMenu() const
{
    return m_viewMenu;
}
QMenu* ActionManager::helpMenu() const
{
    return m_helpMenu;
}
QMenu* ActionManager::recentFilesMenu() const
{
    return m_recentFilesMenu;
}
QMenu* ActionManager::themeMenu() const
{
    return m_themeMenu;
}
QMenu* ActionManager::importMenu() const
{
    return m_importMenu;
}
QMenu* ActionManager::exportMenu() const
{
    return m_exportMenu;
}

// Toolbars
QToolBar* ActionManager::quickAccessToolBar() const
{
    return m_quickAccessToolBar;
}
QToolBar* ActionManager::clipboardToolBar() const
{
    return m_clipboardToolBar;
}
QToolBar* ActionManager::fontToolBar() const
{
    return m_fontToolBar;
}
QToolBar* ActionManager::paragraphToolBar() const
{
    return m_paragraphToolBar;
}
QToolBar* ActionManager::editingToolBar() const
{
    return m_editingToolBar;
}
QToolBar* ActionManager::insertToolBar() const
{
    return m_insertToolBar;
}
QToolBar* ActionManager::pageLayoutToolBar() const
{
    return m_pageLayoutToolBar;
}
QToolBar* ActionManager::reviewToolBar() const
{
    return m_reviewToolBar;
}
QToolBar* ActionManager::zoomToolBar() const
{
    return m_zoomToolBar;
}

bool ActionManager::isUpdatingFont() const
{
    return m_updatingFont;
}
void ActionManager::setUpdatingFont(bool updating)
{
    m_updatingFont = updating;
}

void ActionManager::setupActions(QMainWindow* mainWindow)
{
    QMenuBar* mb = mainWindow->menuBar();

    // File menu
    m_fileMenu = mb->addMenu(QObject::tr("&File"));

    m_newAction = m_fileMenu->addAction(QObject::tr("&New"));
    m_newAction->setShortcut(QKeySequence::New);
    m_newAction->setIcon(mainWindow->style()->standardIcon(QStyle::SP_FileIcon));

    m_openAction = m_fileMenu->addAction(QObject::tr("&Open..."));
    m_openAction->setShortcut(QKeySequence::Open);
    m_openAction->setIcon(mainWindow->style()->standardIcon(QStyle::SP_DialogOpenButton));

    m_fileMenu->addSeparator();

    m_closeAction = m_fileMenu->addAction(QObject::tr("&Close"));
    m_closeAction->setShortcut(QKeySequence(Qt::CTRL | Qt::Key_W));
    m_closeAllButThisAction = m_fileMenu->addAction(QObject::tr("Close All But This"));
    m_closeAllAction = m_fileMenu->addAction(QObject::tr("Close All"));

    m_fileMenu->addSeparator();

    m_saveAction = m_fileMenu->addAction(QObject::tr("&Save"));
    m_saveAction->setShortcut(QKeySequence::Save);
    m_saveAction->setIcon(mainWindow->style()->standardIcon(QStyle::SP_DialogSaveButton));
    m_saveAsAction = m_fileMenu->addAction(QObject::tr("Save &As..."));
    m_saveAsAction->setShortcut(QKeySequence(Qt::CTRL | Qt::SHIFT | Qt::Key_S));
    m_saveCopyAction = m_fileMenu->addAction(QObject::tr("Save Cop&y..."));
    m_saveAllAction = m_fileMenu->addAction(QObject::tr("Save A&ll"));
    m_revertAction = m_fileMenu->addAction(QObject::tr("Re&vert"));

    m_fileMenu->addSeparator();

    m_importMenu = m_fileMenu->addMenu(QObject::tr("&Import"));
    m_importFtpAction = m_importMenu->addAction(QObject::tr("From &FTP..."));
    m_importArchiveAction = m_importMenu->addAction(QObject::tr("From &Archive..."));
    m_importImageAction = m_importMenu->addAction(QObject::tr("&Image..."));

    m_exportMenu = m_fileMenu->addMenu(QObject::tr("E&xport"));
    m_exportHtmlAction = m_exportMenu->addAction(QObject::tr("&HTML..."));
    m_exportEmailAction = m_exportMenu->addAction(QObject::tr("To &Email..."));
    m_exportFtpAction = m_exportMenu->addAction(QObject::tr("To &FTP..."));
    m_exportMenu->addSeparator();
    m_exportPdfAction = m_exportMenu->addAction(QObject::tr("To &PDF..."));
    m_exportArchiveAction = m_exportMenu->addAction(QObject::tr("To &Archive..."));
    m_exportImageAction = m_exportMenu->addAction(QObject::tr("To &Image..."));
    m_exportSoundAction = m_exportMenu->addAction(QObject::tr("To &Sound..."));

    m_fileMenu->addSeparator();

    m_recentFilesMenu = m_fileMenu->addMenu(QObject::tr("&Recent Files"));

    m_fileMenu->addSeparator();

    m_optionsAction = m_fileMenu->addAction(QObject::tr("&Options..."));
    m_optionsAction->setMenuRole(QAction::PreferencesRole);

    m_fileMenu->addSeparator();

    m_printAction = m_fileMenu->addAction(QObject::tr("&Print..."));
    m_printAction->setShortcut(QKeySequence::Print);
    m_pageSetupAction = m_fileMenu->addAction(QObject::tr("Page Set&up..."));

    m_fileMenu->addSeparator();

    m_exitAction = m_fileMenu->addAction(QObject::tr("E&xit"));
    m_exitAction->setShortcut(QKeySequence::Quit);

    // Edit menu
    m_editMenu = mb->addMenu(QObject::tr("&Edit"));

    m_undoAction = m_editMenu->addAction(QObject::tr("&Undo"));
    m_undoAction->setShortcut(QKeySequence::Undo);
    m_redoAction = m_editMenu->addAction(QObject::tr("&Redo"));
    m_redoAction->setShortcut(QKeySequence::Redo);

    m_editMenu->addSeparator();

    m_cutAction = m_editMenu->addAction(QObject::tr("Cu&t"));
    m_cutAction->setShortcut(QKeySequence::Cut);
    m_copyAction = m_editMenu->addAction(QObject::tr("&Copy"));
    m_copyAction->setShortcut(QKeySequence::Copy);
    m_pasteAction = m_editMenu->addAction(QObject::tr("&Paste"));
    m_pasteAction->setShortcut(QKeySequence::Paste);
    m_pasteTextAction = m_editMenu->addAction(QObject::tr("Paste Text &Only"));
    m_pasteTextAction->setShortcut(QKeySequence(Qt::CTRL | Qt::SHIFT | Qt::Key_V));
    m_pasteMergeFormattingAction =
        m_editMenu->addAction(QObject::tr("Paste With &Merge Formatting"));
    m_pasteMarkdownAction = m_editMenu->addAction(QObject::tr("Paste from &Markdown"));
    m_pasteImageAction = m_editMenu->addAction(QObject::tr("Paste &Image"));
    m_deleteAction = m_editMenu->addAction(QObject::tr("&Delete"));
    m_deleteAction->setShortcut(QKeySequence::Delete);

    m_editMenu->addSeparator();

    m_selectAllAction = m_editMenu->addAction(QObject::tr("Select &All"));
    m_selectAllAction->setShortcut(QKeySequence::SelectAll);

    m_editMenu->addSeparator();

    m_findAction = m_editMenu->addAction(QObject::tr("&Find..."));
    m_findAction->setShortcut(QKeySequence::Find);
    m_replaceAction = m_editMenu->addAction(QObject::tr("&Replace..."));
    m_replaceAction->setShortcut(QKeySequence::Replace);
    m_goToAction = m_editMenu->addAction(QObject::tr("&Go To..."));
    m_goToAction->setShortcut(QKeySequence(Qt::CTRL | Qt::Key_G));
    m_goToPageAction = m_editMenu->addAction(QObject::tr("Go To &Page..."));
    m_goToPageAction->setShortcut(QKeySequence(Qt::CTRL | Qt::SHIFT | Qt::Key_G));

    // Insert menu
    m_insertMenu = mb->addMenu(QObject::tr("&Insert"));

    m_insertTableAction = m_insertMenu->addAction(QObject::tr("&Table..."));
    m_insertMenu->addSeparator();
    m_insertImageAction = m_insertMenu->addAction(QObject::tr("&Image..."));
    m_insertShapeAction = m_insertMenu->addAction(QObject::tr("S&hape..."));
    m_insertChartAction = m_insertMenu->addAction(QObject::tr("&Chart..."));
    m_insertMenu->addSeparator();
    m_insertLinkAction = m_insertMenu->addAction(QObject::tr("&Link..."));
    m_insertSymbolAction = m_insertMenu->addAction(QObject::tr("S&ymbol..."));
    m_insertHorizontalLineAction = m_insertMenu->addAction(QObject::tr("Horizontal &Line..."));
    m_insertDateAction = m_insertMenu->addAction(QObject::tr("&Date..."));
    m_insertTimeAction = m_insertMenu->addAction(QObject::tr("&Time..."));
    m_insertVideoAction = m_insertMenu->addAction(QObject::tr("&Video..."));
    m_insertHeaderAction = m_insertMenu->addAction(QObject::tr("&Header..."));
    m_insertFooterAction = m_insertMenu->addAction(QObject::tr("&Footer..."));
    m_insertMenu->addSeparator();
    m_insertPageBreakAction = m_insertMenu->addAction(QObject::tr("Page &Break"));
    m_insertPageBreakAction->setShortcut(QKeySequence(Qt::CTRL | Qt::Key_Return));

    // Table formatting actions (contextual tab). These are not added to any
    // menu; they are exposed solely for the RibbonBar's Table contextual tab.
    m_tableBordersAction = new QAction(QObject::tr("&Borders"), this);
    m_tableBordersAction->setCheckable(true);
    m_tableBordersAction->setIcon(icon(QStringLiteral("table")));
    m_tableShadingAction = new QAction(QObject::tr("&Shading..."), this);
    m_tableShadingAction->setIcon(icon(QStringLiteral("table")));
    m_tableAlignLeftAction = new QAction(QObject::tr("&Left"), this);
    m_tableAlignLeftAction->setCheckable(true);
    m_tableAlignLeftAction->setIcon(icon(QStringLiteral("alignleft")));
    m_tableAlignCenterAction = new QAction(QObject::tr("&Center"), this);
    m_tableAlignCenterAction->setCheckable(true);
    m_tableAlignCenterAction->setIcon(icon(QStringLiteral("aligncenter")));
    m_tableAlignRightAction = new QAction(QObject::tr("&Right"), this);
    m_tableAlignRightAction->setCheckable(true);
    m_tableAlignRightAction->setIcon(icon(QStringLiteral("alignright")));
    m_tableAlignJustifyAction = new QAction(QObject::tr("&Justify"), this);
    m_tableAlignJustifyAction->setCheckable(true);
    m_tableAlignJustifyAction->setIcon(icon(QStringLiteral("alignjustify")));

    // Image formatting actions (contextual tab)
    m_imageWrapTextAction = new QAction(QObject::tr("&Wrap Text..."), this);
    m_imageWrapTextAction->setIcon(icon(QStringLiteral("image")));
    m_imageAltTextAction = new QAction(QObject::tr("&Alt Text..."), this);
    m_imageAltTextAction->setIcon(icon(QStringLiteral("image")));
    m_imagePositionAction = new QAction(QObject::tr("&Position..."), this);
    m_imagePositionAction->setIcon(icon(QStringLiteral("image")));

    // Shape formatting actions (contextual tab)
    m_shapeFillAction = new QAction(QObject::tr("Shape &Fill..."), this);
    m_shapeFillAction->setIcon(icon(QStringLiteral("shape")));
    m_shapeOutlineAction = new QAction(QObject::tr("Shape &Outline..."), this);
    m_shapeOutlineAction->setIcon(icon(QStringLiteral("shape")));

    // Chart formatting actions (contextual tab)
    m_chartTypeAction = new QAction(QObject::tr("&Chart Type..."), this);
    m_chartTypeAction->setIcon(icon(QStringLiteral("chart")));

    // Format menu
    m_formatMenu = mb->addMenu(QObject::tr("F&ormat"));

    m_clearFormattingAction = m_formatMenu->addAction(QObject::tr("&Clear Formatting"));

    QMenu* fontSubMenu = m_formatMenu->addMenu(QObject::tr("&Font"));
    m_fontFaceAction = fontSubMenu->addAction(QObject::tr("Font &Face..."));
    m_fontSizeAction = fontSubMenu->addAction(QObject::tr("Font &Size..."));
    m_fontColorAction = fontSubMenu->addAction(QObject::tr("Font &Color..."));
    m_highlightColorAction = fontSubMenu->addAction(QObject::tr("&Highlight Color..."));

    QMenu* styleSubMenu = m_formatMenu->addMenu(QObject::tr("S&tyle"));
    m_boldAction = styleSubMenu->addAction(QObject::tr("&Bold"));
    m_boldAction->setShortcut(QKeySequence::Bold);
    m_boldAction->setCheckable(true);
    m_italicAction = styleSubMenu->addAction(QObject::tr("&Italic"));
    m_italicAction->setShortcut(QKeySequence::Italic);
    m_italicAction->setCheckable(true);
    m_underlineAction = styleSubMenu->addAction(QObject::tr("&Underline"));
    m_underlineAction->setShortcut(QKeySequence::Underline);
    m_underlineAction->setCheckable(true);
    m_strikethroughAction = styleSubMenu->addAction(QObject::tr("&Strikethrough"));
    m_strikethroughAction->setCheckable(true);

    styleSubMenu->addSeparator();

    // Paragraph styles exposed to the Styles gallery on the Home tab. Each
    // action carries the style name in its data() so MainWindow can route it
    // to DocumentEditor::applyParagraphStyle().
    auto addStyleAction = [&](const char* text, QAction*& slot, const char* iconName) {
        slot = styleSubMenu->addAction(QObject::tr(text));
        slot->setData(QLatin1String(text));
        if (iconName && *iconName)
            slot->setIcon(icon(QLatin1String(iconName)));
        return slot;
    };
    m_styleNormalAction = addStyleAction("&Normal", m_styleNormalAction, "clearformat");
    m_styleNoSpacingAction = addStyleAction("&No Spacing", m_styleNoSpacingAction, "clearformat");
    m_styleHeading1Action = addStyleAction("&Heading 1", m_styleHeading1Action, "header");
    m_styleHeading2Action = addStyleAction("Heading &2", m_styleHeading2Action, "header");
    m_styleHeading3Action = addStyleAction("Heading &3", m_styleHeading3Action, "header");
    m_styleTitleAction = addStyleAction("&Title", m_styleTitleAction, "header");
    m_styleSubtitleAction = addStyleAction("&Subtitle", m_styleSubtitleAction, "title");
    m_styleStrongAction = addStyleAction("&Strong", m_styleStrongAction, "bold");
    m_styleEmphasisAction = addStyleAction("&Emphasis", m_styleEmphasisAction, "italic");
    m_styleSubtleEmphasisAction = addStyleAction("S&ubtle Emphasis", m_styleSubtleEmphasisAction, "fontcolor");
    m_styleIntenseEmphasisAction = addStyleAction("&Intense Emphasis", m_styleIntenseEmphasisAction, "italic");
    m_styleQuoteAction = addStyleAction("&Quote", m_styleQuoteAction, "footer");
    m_styleIntenseQuoteAction = addStyleAction("&Intense Quote", m_styleIntenseQuoteAction, "footer");

    m_subscriptAction = m_formatMenu->addAction(QObject::tr("&Subscript"));
    m_superscriptAction = m_formatMenu->addAction(QObject::tr("Su&perscript"));
    m_formatMenu->addSeparator();
    m_indentMoreAction = m_formatMenu->addAction(QObject::tr("Indent &More"));
    m_indentLessAction = m_formatMenu->addAction(QObject::tr("Indent &Less"));

    QMenu* listSubMenu = m_formatMenu->addMenu(QObject::tr("&List"));
    m_bulletListAction = listSubMenu->addAction(QObject::tr("&Bullet List"));
    m_numberListAction = listSubMenu->addAction(QObject::tr("&Number List"));

    QMenu* alignSubMenu = m_formatMenu->addMenu(QObject::tr("Ali&gn"));
    m_alignLeftAction = alignSubMenu->addAction(QObject::tr("&Left"));
    m_alignCenterAction = alignSubMenu->addAction(QObject::tr("&Center"));
    m_alignRightAction = alignSubMenu->addAction(QObject::tr("&Right"));
    m_alignJustifyAction = alignSubMenu->addAction(QObject::tr("&Justify"));

    m_lineSpacingAction = m_formatMenu->addAction(QObject::tr("&Line Spacing..."));
    m_formatMenu->addSeparator();

    QMenu* caseSubMenu = m_formatMenu->addMenu(QObject::tr("Change &Case"));
    m_changeCaseToUpperAction = caseSubMenu->addAction(QObject::tr("&UPPERCASE"));
    m_changeCaseToLowerAction = caseSubMenu->addAction(QObject::tr("&lowercase"));
    m_changeCaseToTitleAction = caseSubMenu->addAction(QObject::tr("&Title Case"));
    m_changeCaseToSentenceAction = caseSubMenu->addAction(QObject::tr("&Sentence case"));
    m_changeCaseToggleAction = caseSubMenu->addAction(QObject::tr("&TOGGLE CASE"));

    m_formatMenu->addSeparator();
    m_leftToRightAction = m_formatMenu->addAction(QObject::tr("&Left to Right"));
    m_rightToLeftAction = m_formatMenu->addAction(QObject::tr("&Right to Left"));

    QMenu* pageLayoutMenu = m_formatMenu->addMenu(QObject::tr("&Page Layout"));
    m_pageSizeAction = pageLayoutMenu->addAction(QObject::tr("Page &Size..."));
    m_pageMarginsAction = pageLayoutMenu->addAction(QObject::tr("&Margins..."));
    m_pageOrientationAction = pageLayoutMenu->addAction(QObject::tr("&Orientation"));
    m_pageBackgroundAction = pageLayoutMenu->addAction(QObject::tr("&Background..."));

    // View menu
    m_viewMenu = mb->addMenu(QObject::tr("&View"));

    m_zoomInAction = m_viewMenu->addAction(QObject::tr("Zoom &In"));
    m_zoomInAction->setShortcut(QKeySequence::ZoomIn);
    m_zoomOutAction = m_viewMenu->addAction(QObject::tr("Zoom &Out"));
    m_zoomOutAction->setShortcut(QKeySequence::ZoomOut);
    m_zoomResetAction = m_viewMenu->addAction(QObject::tr("&Zoom Reset"));
    m_zoomResetAction->setShortcut(QKeySequence(Qt::CTRL | Qt::Key_0));
    m_viewMenu->addSeparator();
    m_showRulerAction = m_viewMenu->addAction(QObject::tr("Show &Ruler"));
    m_showRulerAction->setCheckable(true);
    m_showRulerAction->setChecked(true);
    m_showStatusBarAction = m_viewMenu->addAction(QObject::tr("Show &Status Bar"));
    m_showStatusBarAction->setCheckable(true);
    m_showStatusBarAction->setChecked(true);
    m_splitPaneAction = m_viewMenu->addAction(QObject::tr("&Split Pane"));
    m_splitPaneAction->setCheckable(true);
    m_splitPaneAction->setChecked(false);
    m_splitPaneAction->setEnabled(true);
    m_viewMenu->addSeparator();

    // Review actions. These were previously created in setupToolBars() on the
    // Review toolbar, but setupToolBars() is no longer called because the ribbon
    // replaces the traditional toolbars. The actions themselves are still
    // referenced by updateEditorActions() and connectReviewActions(), so they
    // must exist or the app crashes with a null QAction dereference.
    m_spellCheckAction = new QAction(QObject::tr("Spell Check..."), this);
    m_spellCheckAction->setIcon(icon(QStringLiteral("spellcheck")));
    m_translateAction = new QAction(QObject::tr("Translate..."), this);
    m_translateAction->setIcon(icon(QStringLiteral("translate")));
    m_wordCountAction = new QAction(QObject::tr("Word Count"), this);
    m_wordCountAction->setIcon(icon(QStringLiteral("wordcount")));
    m_ttsAction = new QAction(QObject::tr("Speak"), this);
    m_ttsAction->setIcon(icon(QStringLiteral("sound")));

    m_themeMenu = m_viewMenu->addMenu(QObject::tr("&Theme"));
    m_themeOffice2010Action = m_themeMenu->addAction(QObject::tr("Office 2010 &Blue"));
    m_themeOffice2010Action->setCheckable(true);
    m_themeOffice2010SilverAction = m_themeMenu->addAction(QObject::tr("Office 2010 &Silver"));
    m_themeOffice2010SilverAction->setCheckable(true);
    m_themeOffice2010BlackAction = m_themeMenu->addAction(QObject::tr("Office 2010 &Black"));
    m_themeOffice2010BlackAction->setCheckable(true);
    m_themeOffice2013Action = m_themeMenu->addAction(QObject::tr("Office &2013"));
    m_themeOffice2013Action->setCheckable(true);
    m_themeWindows8Action = m_themeMenu->addAction(QObject::tr("&Windows 8"));
    m_themeWindows8Action->setCheckable(true);
    m_themeDarkAction = m_themeMenu->addAction(QObject::tr("&Dark"));
    m_themeDarkAction->setCheckable(true);
    m_themeSystemAction = m_themeMenu->addAction(QObject::tr("&System"));
    m_themeSystemAction->setCheckable(true);

    // Help menu
    m_helpMenu = mb->addMenu(QObject::tr("&Help"));

    m_onlineHelpAction = m_helpMenu->addAction(QObject::tr("&Online Help..."));
    m_websiteAction = m_helpMenu->addAction(QObject::tr("&Website..."));
    m_helpMenu->addSeparator();
    m_checkUpdatesAction = m_helpMenu->addAction(QObject::tr("&Check for Updates..."));
    m_helpMenu->addSeparator();
    m_pluginsAction = m_helpMenu->addAction(QObject::tr("&Plugins..."));
    m_keyboardShortcutsAction = m_helpMenu->addAction(QObject::tr("&Keyboard Shortcuts..."));
    m_keyboardShortcutsAction->setIcon(icon(QStringLiteral("help")));
    m_helpMenu->addSeparator();
    m_aboutAction = m_helpMenu->addAction(QObject::tr("&About Document.Editor..."));

    setupIcons();

    // Widgets that were previously created in setupToolBars() (now unused
    // because the ribbon replaces the toolbars). They are owned by
    // ActionManager and referenced by updateEditorActions() and the RibbonBar.
    m_fontCombo = new QComboBox();
    m_fontCombo->setMinimumWidth(150);
    m_fontCombo->setEditable(false);
    const QStringList families = QFontDatabase::families();
    for (const QString& family : families)
        m_fontCombo->addItem(family);

    m_fontSizeCombo = new QComboBox();
    m_fontSizeCombo->setEditable(true);
    m_fontSizeCombo->setMinimumWidth(60);
    const int sizes[] = {8, 9, 10, 11, 12, 14, 16, 18, 20, 22, 24, 26, 28, 36, 48, 72};
    for (int size : sizes)
        m_fontSizeCombo->addItem(QString::number(size));

    m_zoomSlider = new QSlider(Qt::Horizontal);
    m_zoomSlider->setRange(10, 500);
    m_zoomSlider->setValue(100);
    m_zoomSlider->setFixedWidth(120);
}

void ActionManager::setupIcons()
{
    m_newAction->setIcon(icon(QStringLiteral("new")));
    m_closeAction->setIcon(icon(QStringLiteral("close")));
    m_closeAllAction->setIcon(icon(QStringLiteral("close")));
    m_closeAllButThisAction->setIcon(icon(QStringLiteral("close")));
    m_saveAction->setIcon(icon(QStringLiteral("save")));
    m_saveAsAction->setIcon(icon(QStringLiteral("saveas")));
    m_saveCopyAction->setIcon(icon(QStringLiteral("saveas")));
    m_saveAllAction->setIcon(icon(QStringLiteral("save")));
    m_revertAction->setIcon(icon(QStringLiteral("undo")));
    m_printAction->setIcon(icon(QStringLiteral("print")));
    m_pageSetupAction->setIcon(icon(QStringLiteral("pagesize")));
    m_exitAction->setIcon(icon(QStringLiteral("export")));
    m_optionsAction->setIcon(icon(QStringLiteral("options")));
    m_importFtpAction->setIcon(icon(QStringLiteral("ftp")));
    m_importArchiveAction->setIcon(icon(QStringLiteral("archive")));
    m_importImageAction->setIcon(icon(QStringLiteral("image")));
    m_exportHtmlAction->setIcon(icon(QStringLiteral("export")));
    m_exportEmailAction->setIcon(icon(QStringLiteral("email")));
    m_exportFtpAction->setIcon(icon(QStringLiteral("ftp")));
    m_exportPdfAction->setIcon(icon(QStringLiteral("xps")));
    m_exportArchiveAction->setIcon(icon(QStringLiteral("archive")));
    m_exportImageAction->setIcon(icon(QStringLiteral("image")));
    m_exportSoundAction->setIcon(icon(QStringLiteral("sound")));

    m_undoAction->setIcon(icon(QStringLiteral("undo")));
    m_redoAction->setIcon(icon(QStringLiteral("redo")));
    m_cutAction->setIcon(icon(QStringLiteral("cut")));
    m_copyAction->setIcon(icon(QStringLiteral("copy")));
    m_pasteAction->setIcon(icon(QStringLiteral("paste")));
    m_pasteTextAction->setIcon(icon(QStringLiteral("paste")));
    m_pasteMergeFormattingAction->setIcon(icon(QStringLiteral("paste")));
    m_pasteMarkdownAction->setIcon(icon(QStringLiteral("paste")));
    m_pasteImageAction->setIcon(icon(QStringLiteral("image")));
    m_deleteAction->setIcon(icon(QStringLiteral("delete")));
    m_selectAllAction->setIcon(icon(QStringLiteral("selectall")));
    m_findAction->setIcon(icon(QStringLiteral("find")));
    m_replaceAction->setIcon(icon(QStringLiteral("replace")));
    m_goToAction->setIcon(icon(QStringLiteral("goto")));

    m_insertTableAction->setIcon(icon(QStringLiteral("table")));
    m_insertImageAction->setIcon(icon(QStringLiteral("image")));
    m_insertShapeAction->setIcon(icon(QStringLiteral("shape")));
    m_insertChartAction->setIcon(icon(QStringLiteral("chart")));
    m_insertLinkAction->setIcon(icon(QStringLiteral("link")));
    m_insertSymbolAction->setIcon(icon(QStringLiteral("symbol")));
    m_insertHorizontalLineAction->setIcon(icon(QStringLiteral("horizontalline")));
    m_insertDateAction->setIcon(icon(QStringLiteral("date")));
    m_insertTimeAction->setIcon(icon(QStringLiteral("time")));
    m_insertVideoAction->setIcon(icon(QStringLiteral("video")));
    m_insertHeaderAction->setIcon(icon(QStringLiteral("header")));
    m_insertFooterAction->setIcon(icon(QStringLiteral("footer")));
    m_insertPageBreakAction->setIcon(icon(QStringLiteral("page-break")));

    m_clearFormattingAction->setIcon(icon(QStringLiteral("clearformat")));
    m_boldAction->setIcon(icon(QStringLiteral("bold")));
    m_italicAction->setIcon(icon(QStringLiteral("italic")));
    m_underlineAction->setIcon(icon(QStringLiteral("underline")));
    m_strikethroughAction->setIcon(icon(QStringLiteral("strikethrough")));
    m_subscriptAction->setIcon(icon(QStringLiteral("subscript")));
    m_superscriptAction->setIcon(icon(QStringLiteral("superscript")));
    m_indentMoreAction->setIcon(icon(QStringLiteral("indentmore")));
    m_indentLessAction->setIcon(icon(QStringLiteral("indentless")));
    m_bulletListAction->setIcon(icon(QStringLiteral("bulletlist")));
    m_numberListAction->setIcon(icon(QStringLiteral("numberlist")));
    m_alignLeftAction->setIcon(icon(QStringLiteral("alignleft")));
    m_alignCenterAction->setIcon(icon(QStringLiteral("aligncenter")));
    m_alignRightAction->setIcon(icon(QStringLiteral("alignright")));
    m_alignJustifyAction->setIcon(icon(QStringLiteral("alignjustify")));
    m_lineSpacingAction->setIcon(icon(QStringLiteral("linespacing")));
    m_leftToRightAction->setIcon(icon(QStringLiteral("ltr")));
    m_rightToLeftAction->setIcon(icon(QStringLiteral("rtl")));
    m_pageSizeAction->setIcon(icon(QStringLiteral("pagesize")));
    m_pageMarginsAction->setIcon(icon(QStringLiteral("pagemargins")));
    m_pageOrientationAction->setIcon(icon(QStringLiteral("pageorientation")));
    m_pageBackgroundAction->setIcon(icon(QStringLiteral("pagebackground")));

    m_zoomInAction->setIcon(icon(QStringLiteral("zoomin")));
    m_zoomOutAction->setIcon(icon(QStringLiteral("zoomout")));
    m_zoomResetAction->setIcon(icon(QStringLiteral("zoomreset")));
    m_showRulerAction->setIcon(icon(QStringLiteral("ruler")));
    m_showStatusBarAction->setIcon(icon(QStringLiteral("statusbar")));

    m_onlineHelpAction->setIcon(icon(QStringLiteral("help")));
    m_websiteAction->setIcon(icon(QStringLiteral("website")));
    m_checkUpdatesAction->setIcon(icon(QStringLiteral("updates")));
    m_aboutAction->setIcon(icon(QStringLiteral("about")));
}

void ActionManager::setupToolBars(QMainWindow* mainWindow)
{
    m_quickAccessToolBar = mainWindow->addToolBar(QObject::tr("Quick Access"));
    m_quickAccessToolBar->setObjectName(QStringLiteral("QuickAccessToolBar"));
    m_quickAccessToolBar->setMovable(false);
    m_quickAccessToolBar->addAction(m_newAction);
    m_quickAccessToolBar->addAction(m_openAction);
    m_quickAccessToolBar->addAction(m_saveAction);
    m_quickAccessToolBar->addSeparator();
    m_quickAccessToolBar->addAction(m_undoAction);
    m_quickAccessToolBar->addAction(m_redoAction);

    m_clipboardToolBar = mainWindow->addToolBar(QObject::tr("Clipboard"));
    m_clipboardToolBar->setObjectName(QStringLiteral("ClipboardToolBar"));
    m_clipboardToolBar->addAction(m_cutAction);
    m_clipboardToolBar->addAction(m_copyAction);
    m_clipboardToolBar->addAction(m_pasteAction);

    m_fontToolBar = mainWindow->addToolBar(QObject::tr("Font"));
    m_fontToolBar->setObjectName(QStringLiteral("FontToolBar"));

    m_fontToolBar->addWidget(m_fontCombo);
    m_fontToolBar->addWidget(m_fontSizeCombo);

    m_fontToolBar->addSeparator();
    m_fontToolBar->addAction(m_boldAction);
    m_fontToolBar->addAction(m_italicAction);
    m_fontToolBar->addAction(m_underlineAction);
    m_fontToolBar->addAction(m_strikethroughAction);
    m_fontToolBar->addSeparator();
    m_fontToolBar->addAction(m_subscriptAction);
    m_fontToolBar->addAction(m_superscriptAction);

    m_paragraphToolBar = mainWindow->addToolBar(QObject::tr("Paragraph"));
    m_paragraphToolBar->setObjectName(QStringLiteral("ParagraphToolBar"));
    m_paragraphToolBar->addAction(m_alignLeftAction);
    m_paragraphToolBar->addAction(m_alignCenterAction);
    m_paragraphToolBar->addAction(m_alignRightAction);
    m_paragraphToolBar->addAction(m_alignJustifyAction);
    m_paragraphToolBar->addSeparator();
    m_paragraphToolBar->addAction(m_bulletListAction);
    m_paragraphToolBar->addAction(m_numberListAction);
    m_paragraphToolBar->addSeparator();
    m_paragraphToolBar->addAction(m_indentMoreAction);
    m_paragraphToolBar->addAction(m_indentLessAction);
    m_paragraphToolBar->addSeparator();
    m_paragraphToolBar->addAction(m_lineSpacingAction);

    m_editingToolBar = mainWindow->addToolBar(QObject::tr("Editing"));
    m_editingToolBar->setObjectName(QStringLiteral("EditingToolBar"));
    m_editingToolBar->addAction(m_findAction);
    m_editingToolBar->addAction(m_replaceAction);
    m_editingToolBar->addAction(m_goToAction);

    m_insertToolBar = mainWindow->addToolBar(QObject::tr("Insert"));
    m_insertToolBar->setObjectName(QStringLiteral("InsertToolBar"));
    m_insertToolBar->addAction(m_insertTableAction);
    m_insertToolBar->addAction(m_insertImageAction);
    m_insertToolBar->addAction(m_insertShapeAction);
    m_insertToolBar->addAction(m_insertChartAction);
    m_insertToolBar->addSeparator();
    m_insertToolBar->addAction(m_insertLinkAction);
    m_insertToolBar->addAction(m_insertSymbolAction);
    m_insertToolBar->addAction(m_insertHorizontalLineAction);
    m_insertToolBar->addSeparator();
    m_insertToolBar->addAction(m_insertDateAction);
    m_insertToolBar->addAction(m_insertTimeAction);
    m_insertToolBar->addAction(m_insertVideoAction);

    m_pageLayoutToolBar = mainWindow->addToolBar(QObject::tr("Page Layout"));
    m_pageLayoutToolBar->setObjectName(QStringLiteral("PageLayoutToolBar"));
    m_pageLayoutToolBar->addAction(m_pageSizeAction);
    m_pageLayoutToolBar->addAction(m_pageMarginsAction);
    m_pageLayoutToolBar->addAction(m_pageOrientationAction);
    m_pageLayoutToolBar->addAction(m_pageBackgroundAction);

    m_reviewToolBar = mainWindow->addToolBar(QObject::tr("Review"));
    m_reviewToolBar->setObjectName(QStringLiteral("ReviewToolBar"));
    m_spellCheckAction = m_reviewToolBar->addAction(QObject::tr("Spell Check..."));
    m_spellCheckAction->setIcon(icon(QStringLiteral("spellcheck")));
    m_translateAction = m_reviewToolBar->addAction(QObject::tr("Translate..."));
    m_translateAction->setIcon(icon(QStringLiteral("translate")));
    m_wordCountAction = m_reviewToolBar->addAction(QObject::tr("Word Count"));
    m_wordCountAction->setIcon(icon(QStringLiteral("wordcount")));
    m_reviewToolBar->addSeparator();
    m_ttsAction = m_reviewToolBar->addAction(QObject::tr("Speak"));
    m_ttsAction->setIcon(icon(QStringLiteral("sound")));

    m_zoomToolBar = mainWindow->addToolBar(QObject::tr("Zoom"));
    m_zoomToolBar->setObjectName(QStringLiteral("ZoomToolBar"));
    m_zoomToolBar->addAction(m_zoomOutAction);
    m_zoomToolBar->addAction(m_zoomResetAction);

    m_zoomToolBar->addWidget(m_zoomSlider);

    m_zoomToolBar->addAction(m_zoomInAction);
}

void ActionManager::updateEditorActions(
    DocumentEditor* editor, DocumentManager* docManager, StatusBarManager* statusBarManager)
{
    bool hasDoc = editor != nullptr;

    m_saveAction->setEnabled(hasDoc && !editor->isReadOnlyFile());
    m_saveAsAction->setEnabled(hasDoc);
    m_saveCopyAction->setEnabled(hasDoc);
    m_saveAllAction->setEnabled(hasDoc && docManager->tabCount() > 1);
    m_closeAction->setEnabled(hasDoc);
    m_closeAllAction->setEnabled(hasDoc && docManager->tabCount() > 1);
    m_closeAllButThisAction->setEnabled(hasDoc && docManager->tabCount() > 1);
    m_optionsAction->setEnabled(true);
    m_revertAction->setEnabled(hasDoc && !editor->documentName().isEmpty());
    m_printAction->setEnabled(hasDoc);
    m_pageSetupAction->setEnabled(hasDoc);

    m_undoAction->setEnabled(hasDoc && editor->document()->isUndoAvailable());
    m_redoAction->setEnabled(hasDoc && editor->document()->isRedoAvailable());
    m_cutAction->setEnabled(hasDoc && editor->textCursor().hasSelection());
    m_copyAction->setEnabled(hasDoc && editor->textCursor().hasSelection());
    m_pasteAction->setEnabled(hasDoc);
    m_pasteTextAction->setEnabled(hasDoc);
    m_pasteMergeFormattingAction->setEnabled(hasDoc);
    m_pasteMarkdownAction->setEnabled(hasDoc);
    m_pasteImageAction->setEnabled(hasDoc);
    m_deleteAction->setEnabled(hasDoc && editor->textCursor().hasSelection());
    m_selectAllAction->setEnabled(hasDoc);
    m_findAction->setEnabled(hasDoc);
    m_replaceAction->setEnabled(hasDoc);
    m_goToAction->setEnabled(hasDoc);
    m_goToPageAction->setEnabled(hasDoc);

    m_boldAction->setEnabled(hasDoc);
    m_italicAction->setEnabled(hasDoc);
    m_underlineAction->setEnabled(hasDoc);
    m_strikethroughAction->setEnabled(hasDoc);
    m_subscriptAction->setEnabled(hasDoc);
    m_superscriptAction->setEnabled(hasDoc);
    m_clearFormattingAction->setEnabled(hasDoc);
    m_fontCombo->setEnabled(hasDoc);
    m_fontSizeCombo->setEnabled(hasDoc);

    m_alignLeftAction->setEnabled(hasDoc);
    m_alignCenterAction->setEnabled(hasDoc);
    m_alignRightAction->setEnabled(hasDoc);
    m_alignJustifyAction->setEnabled(hasDoc);
    m_bulletListAction->setEnabled(hasDoc);
    m_numberListAction->setEnabled(hasDoc);
    m_indentMoreAction->setEnabled(hasDoc);
    m_indentLessAction->setEnabled(hasDoc);
    m_lineSpacingAction->setEnabled(hasDoc);
    m_leftToRightAction->setEnabled(hasDoc);
    m_rightToLeftAction->setEnabled(hasDoc);

    m_changeCaseToUpperAction->setEnabled(hasDoc);
    m_changeCaseToLowerAction->setEnabled(hasDoc);
    m_changeCaseToTitleAction->setEnabled(hasDoc);
    m_changeCaseToSentenceAction->setEnabled(hasDoc);
    m_changeCaseToggleAction->setEnabled(hasDoc);

    m_insertTableAction->setEnabled(hasDoc);
    m_insertImageAction->setEnabled(hasDoc);
    m_insertShapeAction->setEnabled(hasDoc);
    m_insertChartAction->setEnabled(hasDoc);
    m_insertLinkAction->setEnabled(hasDoc);
    m_insertSymbolAction->setEnabled(hasDoc);
    m_insertHorizontalLineAction->setEnabled(hasDoc);
    m_insertDateAction->setEnabled(hasDoc);
    m_insertTimeAction->setEnabled(hasDoc);
    m_insertVideoAction->setEnabled(hasDoc);
    m_insertHeaderAction->setEnabled(hasDoc);
    m_insertFooterAction->setEnabled(hasDoc);
    m_insertPageBreakAction->setEnabled(hasDoc);

    // Contextual tab formatting actions: enabled whenever a document is open.
    // The RibbonBar further refines enabled state based on the active context.
    m_tableBordersAction->setEnabled(hasDoc);
    m_tableShadingAction->setEnabled(hasDoc);
    m_tableAlignLeftAction->setEnabled(hasDoc);
    m_tableAlignCenterAction->setEnabled(hasDoc);
    m_tableAlignRightAction->setEnabled(hasDoc);
    m_tableAlignJustifyAction->setEnabled(hasDoc);
    m_imageWrapTextAction->setEnabled(hasDoc);
    m_imageAltTextAction->setEnabled(hasDoc);
    m_imagePositionAction->setEnabled(hasDoc);
    m_shapeFillAction->setEnabled(hasDoc);
    m_shapeOutlineAction->setEnabled(hasDoc);
    m_chartTypeAction->setEnabled(hasDoc);

    m_pageSizeAction->setEnabled(hasDoc);
    m_pageMarginsAction->setEnabled(hasDoc);
    m_pageOrientationAction->setEnabled(hasDoc);
    m_pageBackgroundAction->setEnabled(hasDoc);

    m_spellCheckAction->setEnabled(hasDoc);
    m_translateAction->setEnabled(hasDoc);
    m_wordCountAction->setEnabled(hasDoc);
    m_ttsAction->setEnabled(hasDoc);

    m_zoomSlider->setEnabled(hasDoc);
    m_zoomInAction->setEnabled(hasDoc);
    m_zoomOutAction->setEnabled(hasDoc);
    m_zoomResetAction->setEnabled(hasDoc);

    if (hasDoc)
    {
        QTextCharFormat fmt = editor->textCursor().charFormat();

        m_updatingFont = true;
        const QFont& f = fmt.font();
        int idx = m_fontCombo->findText(f.family());
        if (idx >= 0)
            m_fontCombo->setCurrentIndex(idx);
        m_fontSizeCombo->setCurrentText(QString::number(qRound(f.pointSizeF())));
        m_updatingFont = false;

        m_boldAction->setChecked(fmt.fontWeight() >= QFont::Bold);
        m_italicAction->setChecked(fmt.fontItalic());
        m_underlineAction->setChecked(fmt.fontUnderline());
        m_strikethroughAction->setChecked(fmt.fontStrikeOut());

        const int pct = qRound(editor->zoomLevel() * 100.0);
        // Block signals so the slider's valueChanged handler doesn't re-trigger
        // a zoom pass on every action-state refresh.
        m_zoomSlider->blockSignals(true);
        m_zoomSlider->setValue(pct);
        m_zoomSlider->blockSignals(false);
        statusBarManager->setZoomLevel(pct);

        const QString name = editor->documentName();
        if (name.isEmpty())
        {
            statusBarManager->setFileSize(QStringLiteral("Unsaved"));
        }
        else
        {
            const qint64 bytes = QFileInfo(name).size();
            if (bytes >= 1024)
                statusBarManager->setFileSize(tr("%1 KB").arg(bytes / 1024));
            else
                statusBarManager->setFileSize(tr("%1 B").arg(bytes));
        }

        // Keep the word count live while the user types.
        statusBarManager->setWordCount(editor->wordCount());
        statusBarManager->setPage(editor->currentPage(), editor->pageCount());
    }
    else
    {
        statusBarManager->setLineColumn(0, 0, 0, 0);
        statusBarManager->setPage(0, 0);
        statusBarManager->setWordCount(0);
        statusBarManager->setFileSize(QString());

        m_boldAction->setChecked(false);
        m_italicAction->setChecked(false);
        m_underlineAction->setChecked(false);
        m_strikethroughAction->setChecked(false);

        m_updatingFont = true;
        m_fontCombo->setCurrentIndex(-1);
        m_fontSizeCombo->clearEditText();
        m_updatingFont = false;

        m_zoomSlider->blockSignals(true);
        m_zoomSlider->setValue(100);
        m_zoomSlider->blockSignals(false);
        statusBarManager->setZoomLevel(100);
    }
}
