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
#include "DocumentTab.h"
#include "DocumentEditor.h"
#include "services/InsertService.h"
#include "widgets/RulerWidget.h"

#include <QAction>
#include <QApplication>
#include <QColorDialog>
#include <QDate>
#include <QFileInfo>
#include <QFontDialog>
#include <QInputDialog>
#include <QMenu>
#include <QResizeEvent>
#include <QScrollArea>
#include <QScrollBar>
#include <QTextCursor>
#include <QTime>
#include <QUuid>
#include <QVBoxLayout>

DocumentTab::DocumentTab(const QString& title, QWidget* parent)
    : QWidget(parent),
      m_tabTitle(title.isEmpty() ? tr("Untitled") : title),
      m_recoveryId(QUuid::createUuid().toString(QUuid::WithoutBraces))
{
    // Theme-colored background (with glass enabled, unpainted surfaces
    // would show through as black/wallpaper instead of the theme).
    setAutoFillBackground(true);

    QVBoxLayout* layout = new QVBoxLayout(this);
    layout->setContentsMargins(0, 0, 0, 0);
    // Gap between the pinned ruler strip and the scroll area so the
    // ruler doesn't sit flush against the page.
    layout->setSpacing(12);

    m_scrollArea = new QScrollArea(this);
    m_scrollArea->setWidgetResizable(false);
    m_scrollArea->setHorizontalScrollBarPolicy(Qt::ScrollBarAsNeeded);
    m_scrollArea->setVerticalScrollBarPolicy(Qt::ScrollBarAsNeeded);
    m_scrollArea->setFrameShape(QFrame::NoFrame);
    m_scrollArea->setAlignment(Qt::AlignCenter);
    // Page surround (the "desk" around the sheet of paper).
    QPalette vp = m_scrollArea->viewport()->palette();
    vp.setColor(QPalette::Window, QColor(230, 230, 230));
    m_scrollArea->viewport()->setPalette(vp);
    m_scrollArea->viewport()->setAutoFillBackground(true);

    m_editor = new DocumentEditor(this);

    // The ruler lives in a strip pinned above the scroll viewport (not in
    // the scrolling page container), so it stays visible at all times while
    // the pages scroll beneath it. positionRuler() keeps its left edge
    // aligned with the page's left edge.
    m_rulerStrip = new QWidget(this);
    m_rulerStrip->setVisible(false);
    m_ruler = new RulerWidget(m_rulerStrip);
    m_rulerStrip->setFixedHeight(m_ruler->height());
    layout->addWidget(m_rulerStrip, 0);

    // Page container: just the editor, sized to the (multipage) sheet stack.
    // The container is centered inside the scroll area viewport so the pages
    // stay centered at all times.
    m_pageContainer = new QWidget(this);
    auto* pageLayout = new QVBoxLayout(m_pageContainer);
    pageLayout->setContentsMargins(0, 0, 0, 0);
    pageLayout->setSpacing(0);
    pageLayout->addWidget(m_editor);

    m_scrollArea->setWidget(m_pageContainer);
    layout->addWidget(m_scrollArea);

    // Re-align the pinned ruler whenever scrolling or scrollbar visibility
    // (which changes the viewport width and thus page centering) changes.
    auto repositionRuler = [this]() {
        positionRuler();
    };
    connect(m_scrollArea->horizontalScrollBar(),
        &QScrollBar::valueChanged,
        this,
        [repositionRuler](int) { repositionRuler(); });
    connect(m_scrollArea->horizontalScrollBar(),
        &QScrollBar::rangeChanged,
        this,
        [repositionRuler](int, int) { repositionRuler(); });
    connect(
        m_scrollArea->verticalScrollBar(), &QScrollBar::valueChanged, this, [repositionRuler](int) {
            repositionRuler();
        });
    connect(m_scrollArea->verticalScrollBar(),
        &QScrollBar::rangeChanged,
        this,
        [repositionRuler](int, int) { repositionRuler(); });

    // Initial page container size will be set on first show/resize.
    updatePageContainerSize();

    createContextMenu();
    updateTitle();

    connect(m_editor, &DocumentEditor::modifiedChanged, this, [this]() { updateTitle(); });

    connect(m_editor, &DocumentEditor::cursorPositionUpdated, this, [this]() {
        updateTitle();
        updateRulerChip();
        ensureCursorVisible();
        if (m_editor)
        {
            emit cursorPositionChanged(m_editor->selectedLineNumber(),
                m_editor->selectedColumnNumber(),
                m_editor->lineCount(),
                m_editor->columnCount());
            emit pageChanged(m_editor->currentPage(), m_editor->pageCount());
        }
    });

    connect(m_editor, &DocumentEditor::pageLayoutChanged, this, [this](int count) {
        updatePageContainerSize();
        if (m_editor)
            emit pageChanged(m_editor->currentPage(), count);
    });

    // Zoom rescales the editor widget even when the page count is
    // unchanged, so the fixed-size scroll container must follow.
    connect(m_editor, &DocumentEditor::zoomChanged, this, [this]() {
        updatePageContainerSize();
        syncRuler();
    });

    connect(
        m_editor, &DocumentEditor::tableContextChanged, this, &DocumentTab::tableContextChanged);
    connect(
        m_editor, &DocumentEditor::imageContextChanged, this, &DocumentTab::imageContextChanged);
    connect(
        m_editor, &DocumentEditor::shapeContextChanged, this, &DocumentTab::shapeContextChanged);
    connect(
        m_editor, &DocumentEditor::chartContextChanged, this, &DocumentTab::chartContextChanged);
}

void DocumentTab::updatePageContainerSize()
{
    if (!m_pageContainer || !m_editor)
        return;

    const int pageW = m_editor->width();
    const int pageH = m_editor->height();
    m_pageContainer->setFixedSize(pageW, pageH);
    positionRuler();
}

void DocumentTab::positionRuler()
{
    if (!m_ruler || !m_rulerStrip || !m_scrollArea || !m_editor || !m_ruler->isVisible())
        return;
    const int viewportW = m_scrollArea->viewport()->width();
    const int pageW = m_editor->width();
    // Mirror QScrollArea's alignment of the fixed-size container: centered
    // when it fits, scrolled otherwise. The strip spans the same width and
    // left edge as the scroll area, so viewport coordinates map 1:1.
    const int x = (pageW <= viewportW) ? (viewportW - pageW) / 2
                                       : -m_scrollArea->horizontalScrollBar()->value();
    m_ruler->move(x, 0);
}

void DocumentTab::resizeEvent(QResizeEvent* event)
{
    QWidget::resizeEvent(event);
    positionRuler();
}

void DocumentTab::ensureCursorVisible()
{
    // The editor's own scrollbars are disabled (the outer QScrollArea owns
    // scrolling), so QTextEdit::ensureCursorVisible() cannot scroll a
    // multipage document. Scroll the area ourselves when the cursor leaves
    // the visible viewport.
    if (!m_scrollArea || !m_editor || !m_pageContainer)
        return;
    const QRect cursor = m_editor->cursorRect();
    const QPoint editorPos = m_editor->mapTo(m_pageContainer, QPoint(0, 0));
    const int cursorTop = editorPos.y() + cursor.top();
    const int cursorBottom = editorPos.y() + cursor.bottom();
    QScrollBar* vBar = m_scrollArea->verticalScrollBar();
    const int viewTop = vBar->value();
    const int viewBottom = viewTop + m_scrollArea->viewport()->height();
    if (cursorTop < viewTop)
        vBar->setValue(qMax(vBar->minimum(), cursorTop));
    else if (cursorBottom > viewBottom)
        vBar->setValue(cursorTop - m_scrollArea->viewport()->height() / 2);
}

DocumentEditor* DocumentTab::editor() const
{
    return m_editor;
}

QString DocumentTab::tabTitle() const
{
    return m_tabTitle;
}

void DocumentTab::setTabTitle(const QString& title)
{
    m_tabTitle = title;
    updateTitle();
}

QString DocumentTab::documentName() const
{
    return m_documentName;
}

void DocumentTab::setDocumentName(const QString& name)
{
    m_documentName = name;
    m_editor->setDocumentName(name);
    QFileInfo fi(name);
    setTabTitle(fi.fileName());
}

QString DocumentTab::recoveryId() const
{
    return m_recoveryId;
}

void DocumentTab::setPageSize(qreal width, qreal height)
{
    m_editor->setPageWidth(width);
    m_editor->setPageHeight(height);
    syncRuler();
    updatePageContainerSize();
}

void DocumentTab::updateTitle()
{
    QString title = m_tabTitle;
    if (m_editor && m_editor->isModified())
        title += QStringLiteral(" *");
    else if (m_editor && m_editor->isReadOnlyFile())
        title += QStringLiteral(" [Read Only]");
    emit titleChanged(title);
}

void DocumentTab::createContextMenu()
{
    m_contextMenu = new QMenu(this);

    // Insert submenu (shows dialogs directly to avoid MainWindow coupling)
    QMenu* insertMenu = m_contextMenu->addMenu(tr("Insert"));
    connect(insertMenu->addAction(tr("Table...")), &QAction::triggered, this, [this]() {
        InsertService::insertTableInteractive(this, m_editor);
    });
    insertMenu->addSeparator();
    connect(insertMenu->addAction(tr("Image...")), &QAction::triggered, this, [this]() {
        InsertService::insertImageInteractive(this, m_editor);
    });
    connect(insertMenu->addAction(tr("Shape...")), &QAction::triggered, this, [this]() {
        InsertService::insertShapeInteractive(this, m_editor);
    });
    connect(insertMenu->addAction(tr("Chart...")), &QAction::triggered, this, [this]() {
        InsertService::insertChartInteractive(this, m_editor);
    });
    insertMenu->addSeparator();
    connect(insertMenu->addAction(tr("Link...")), &QAction::triggered, this, [this]() {
        InsertService::insertLinkInteractive(this, m_editor);
    });
    connect(insertMenu->addAction(tr("Symbol...")), &QAction::triggered, this, [this]() {
        InsertService::insertSymbolInteractive(this, m_editor);
    });
    connect(insertMenu->addAction(tr("Horizontal Line...")), &QAction::triggered, this, [this]() {
        InsertService::insertHorizontalLineInteractive(m_editor);
    });
    connect(insertMenu->addAction(tr("Page Break")), &QAction::triggered, this, [this]() {
        m_editor->insertPageBreak();
    });
    connect(insertMenu->addAction(tr("Date...")), &QAction::triggered, this, [this]() {
        InsertService::insertDateInteractive(this, m_editor);
    });
    connect(insertMenu->addAction(tr("Time...")), &QAction::triggered, this, [this]() {
        InsertService::insertTimeInteractive(this, m_editor);
    });
    connect(insertMenu->addAction(tr("Video...")), &QAction::triggered, this, [this]() {
        InsertService::insertVideoInteractive(this, m_editor);
    });
    insertMenu->addSeparator();
    connect(insertMenu->addAction(tr("Header...")), &QAction::triggered, this, [this]() {
        InsertService::insertHeader(m_editor);
    });
    connect(insertMenu->addAction(tr("Footer...")), &QAction::triggered, this, [this]() {
        InsertService::insertFooter(m_editor);
    });

    // Format submenu
    QMenu* formatMenu = m_contextMenu->addMenu(tr("Format"));
    connect(formatMenu->addAction(tr("Clear Formatting")),
        &QAction::triggered,
        m_editor,
        &DocumentEditor::clearFormatting);

    QMenu* fontMenu = formatMenu->addMenu(tr("Font"));
    connect(fontMenu->addAction(tr("Font Face...")), &QAction::triggered, this, [this]() {
        bool ok;
        QFont font = QFontDialog::getFont(&ok, m_editor->currentFont(), this);
        if (ok)
        {
            QTextCharFormat fmt;
            fmt.setFont(font);
            QTextCursor cursor = m_editor->textCursor();
            cursor.mergeCharFormat(fmt);
            m_editor->setTextCursor(cursor);
        }
    });
    connect(fontMenu->addAction(tr("Font Size...")), &QAction::triggered, this, [this]() {
        bool ok;
        int size = QInputDialog::getInt(this,
            tr("Font Size"),
            tr("Size:"),
            qRound(m_editor->currentFont().pointSizeF()),
            1,
            999,
            1,
            &ok);
        if (ok)
        {
            QTextCharFormat fmt;
            fmt.setFontPointSize(size);
            QTextCursor cursor = m_editor->textCursor();
            cursor.mergeCharFormat(fmt);
            m_editor->setTextCursor(cursor);
        }
    });
    connect(fontMenu->addAction(tr("Font Color...")), &QAction::triggered, this, [this]() {
        QColor color = QColorDialog::getColor(m_editor->textColor(), this, tr("Font Color"));
        if (color.isValid())
        {
            QTextCharFormat fmt;
            fmt.setForeground(color);
            QTextCursor cursor = m_editor->textCursor();
            cursor.mergeCharFormat(fmt);
            m_editor->setTextCursor(cursor);
        }
    });
    connect(fontMenu->addAction(tr("Highlight Color...")), &QAction::triggered, this, [this]() {
        QColor color =
            QColorDialog::getColor(m_editor->textBackgroundColor(), this, tr("Highlight Color"));
        if (color.isValid())
        {
            QTextCharFormat fmt;
            fmt.setBackground(color);
            QTextCursor cursor = m_editor->textCursor();
            cursor.mergeCharFormat(fmt);
            m_editor->setTextCursor(cursor);
        }
    });

    QMenu* styleMenu = formatMenu->addMenu(tr("Style"));
    QAction* boldAction = styleMenu->addAction(tr("Bold"));
    boldAction->setCheckable(true);
    QAction* italicAction = styleMenu->addAction(tr("Italic"));
    italicAction->setCheckable(true);
    QAction* underlineAction = styleMenu->addAction(tr("Underline"));
    underlineAction->setCheckable(true);
    QAction* strikeAction = styleMenu->addAction(tr("Strikethrough"));
    strikeAction->setCheckable(true);

    QAction* subAction = formatMenu->addAction(tr("Subscript"));
    QAction* superAction = formatMenu->addAction(tr("Superscript"));
    formatMenu->addSeparator();
    QAction* indentMoreAction = formatMenu->addAction(tr("Indent More"));
    QAction* indentLessAction = formatMenu->addAction(tr("Indent Less"));

    QMenu* listMenu = formatMenu->addMenu(tr("List"));
    QAction* bulletListAction = listMenu->addAction(tr("Bullet List"));
    QAction* numberListAction = listMenu->addAction(tr("Number List"));

    QMenu* alignMenu = formatMenu->addMenu(tr("Align"));
    QAction* alignLeftAction = alignMenu->addAction(tr("Left"));
    QAction* alignCenterAction = alignMenu->addAction(tr("Center"));
    QAction* alignRightAction = alignMenu->addAction(tr("Right"));
    QAction* alignJustifyAction = alignMenu->addAction(tr("Justify"));

    QAction* lineSpacingAction = formatMenu->addAction(tr("Line Spacing..."));
    formatMenu->addSeparator();
    QAction* ltrAction = formatMenu->addAction(tr("Left to Right"));
    QAction* rtlAction = formatMenu->addAction(tr("Right to Left"));

    QMenu* pageMenu = m_contextMenu->addMenu(tr("Page"));
    QAction* pageSizeAction = pageMenu->addAction(tr("Page Size..."));
    QAction* pageMarginsAction = pageMenu->addAction(tr("Page Margins..."));
    QAction* pageOrientationAction = pageMenu->addAction(tr("Orientation"));

    m_contextMenu->addSeparator();

    // Edit actions
    QAction* undoAction = m_contextMenu->addAction(tr("Undo"));
    undoAction->setShortcut(QKeySequence::Undo);
    QAction* redoAction = m_contextMenu->addAction(tr("Redo"));
    redoAction->setShortcut(QKeySequence::Redo);

    m_contextMenu->addSeparator();

    QAction* cutAction = m_contextMenu->addAction(tr("Cut"));
    cutAction->setShortcut(QKeySequence::Cut);
    QAction* copyAction = m_contextMenu->addAction(tr("Copy"));
    copyAction->setShortcut(QKeySequence::Copy);
    QAction* pasteAction = m_contextMenu->addAction(tr("Paste"));
    pasteAction->setShortcut(QKeySequence::Paste);
    QAction* deleteAction = m_contextMenu->addAction(tr("Delete"));
    deleteAction->setShortcut(QKeySequence::Delete);

    m_contextMenu->addSeparator();

    QAction* selectAllAction = m_contextMenu->addAction(tr("Select All"));
    m_contextMenu->addSeparator();
    connect(m_contextMenu->addAction(tr("Find...")), &QAction::triggered, this, [this]() {
        bool ok;
        QString text =
            QInputDialog::getText(this, tr("Find"), tr("Find:"), QLineEdit::Normal, QString(), &ok);
        if (ok && !text.isEmpty())
            m_editor->find(text);
    });
    connect(m_contextMenu->addAction(tr("Go To...")), &QAction::triggered, this, [this]() {
        bool ok;
        int line = QInputDialog::getInt(
            this, tr("Go To Line"), tr("Line number:"), 1, 1, m_editor->lineCount(), 1, &ok);
        if (ok)
            m_editor->goToLine(line);
    });
    connect(m_contextMenu->addAction(tr("Go To Page...")), &QAction::triggered, this, [this]() {
        bool ok;
        int page = QInputDialog::getInt(this,
            tr("Go To Page"),
            tr("Page number:"),
            m_editor->currentPage(),
            1,
            m_editor->pageCount(),
            1,
            &ok);
        if (ok)
            m_editor->goToPage(page);
    });

    // Connect format actions
    connect(boldAction, &QAction::triggered, m_editor, &DocumentEditor::toggleBold);
    connect(italicAction, &QAction::triggered, m_editor, &DocumentEditor::toggleItalic);
    connect(underlineAction, &QAction::triggered, m_editor, &DocumentEditor::toggleUnderline);
    connect(strikeAction, &QAction::triggered, m_editor, &DocumentEditor::toggleStrikethrough);
    connect(subAction, &QAction::triggered, m_editor, &DocumentEditor::toggleSubscript);
    connect(superAction, &QAction::triggered, m_editor, &DocumentEditor::toggleSuperscript);
    connect(indentMoreAction, &QAction::triggered, m_editor, &DocumentEditor::indentMore);
    connect(indentLessAction, &QAction::triggered, m_editor, &DocumentEditor::indentLess);
    connect(bulletListAction, &QAction::triggered, m_editor, &DocumentEditor::toggleBulletList);
    connect(numberListAction, &QAction::triggered, m_editor, &DocumentEditor::toggleNumberList);
    connect(alignLeftAction, &QAction::triggered, this, [this]() {
        m_editor->setParagraphAlignment(Qt::AlignLeft);
    });
    connect(alignCenterAction, &QAction::triggered, this, [this]() {
        m_editor->setParagraphAlignment(Qt::AlignCenter);
    });
    connect(alignRightAction, &QAction::triggered, this, [this]() {
        m_editor->setParagraphAlignment(Qt::AlignRight);
    });
    connect(alignJustifyAction, &QAction::triggered, this, [this]() {
        m_editor->setParagraphAlignment(Qt::AlignJustify);
    });
    connect(lineSpacingAction, &QAction::triggered, this, [this]() {
        const auto blockFmt = m_editor->textCursor().blockFormat();
        const qreal lh = blockFmt.lineHeight();
        // Qt reports an unset line height as 0, not 100 (single spacing).
        const double current =
            (lh > 0 && blockFmt.lineHeightType() == QTextBlockFormat::ProportionalHeight)
            ? lh / 100.0
            : 1.0;
        QInputDialog dlg;
        bool ok;
        double spacing = QInputDialog::getDouble(
            this, tr("Line Spacing"), tr("Spacing (0.5 - 10.0):"), current, 0.5, 10.0, 1, &ok);
        if (ok)
            m_editor->setLineSpacing(spacing);
    });
    connect(ltrAction, &QAction::triggered, this, [this]() {
        m_editor->setTextDirection(Qt::LeftToRight);
    });
    connect(rtlAction, &QAction::triggered, this, [this]() {
        m_editor->setTextDirection(Qt::RightToLeft);
    });
    connect(pageSizeAction, &QAction::triggered, this, [this]() {
        bool ok;
        QString result = QInputDialog::getText(this,
            tr("Page Size"),
            tr("Width x Height (points):"),
            QLineEdit::Normal,
            QStringLiteral("%1 x %2").arg(m_editor->pageWidth()).arg(m_editor->pageHeight()),
            &ok);
        if (!ok)
            return;
        QStringList parts = result.split(QStringLiteral("x"), Qt::SkipEmptyParts);
        if (parts.size() != 2)
            return;
        bool wOk = false, hOk = false;
        qreal w = parts[0].trimmed().toDouble(&wOk);
        qreal h = parts[1].trimmed().toDouble(&hOk);
        if (wOk && hOk && w > 0 && h > 0)
            m_editor->setPageWidth(w), m_editor->setPageHeight(h);
    });
    connect(pageMarginsAction, &QAction::triggered, this, [this]() {
        QMarginsF m = m_editor->pageMargins();
        QInputDialog dlg;
        bool ok;
        QString text = QInputDialog::getText(this,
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
        const QStringList parts = text.split(QLatin1Char(','), Qt::SkipEmptyParts);
        if (parts.size() != 4)
            return;
        QVector<qreal> vals;
        for (const QString& p : parts)
        {
            bool vOk = false;
            qreal v = p.trimmed().toDouble(&vOk);
            if (!vOk || v < 0)
                return;
            vals.append(v);
        }
        m_editor->setPageMargins(QMarginsF(vals[0], vals[1], vals[2], vals[3]));
    });
    connect(pageOrientationAction, &QAction::triggered, this, [this]() {
        bool ok;
        int cur = m_editor->pageWidth() >= m_editor->pageHeight() ? 1 : 0;
        int idx = QInputDialog::getInt(
            this, tr("Orientation"), tr("0 = Portrait, 1 = Landscape"), cur, 0, 1, 1, &ok);
        if (!ok)
            return;
        qreal w = m_editor->pageWidth();
        qreal h = m_editor->pageHeight();
        if ((idx == 1 && w < h) || (idx == 0 && w > h))
        {
            m_editor->setPageWidth(h);
            m_editor->setPageHeight(w);
        }
    });

    // Connect edit actions
    connect(undoAction, &QAction::triggered, m_editor, &QTextEdit::undo);
    connect(redoAction, &QAction::triggered, m_editor, &QTextEdit::redo);
    connect(cutAction, &QAction::triggered, m_editor, &QTextEdit::cut);
    connect(copyAction, &QAction::triggered, m_editor, &QTextEdit::copy);
    connect(pasteAction, &QAction::triggered, m_editor, &QTextEdit::paste);
    connect(deleteAction, &QAction::triggered, m_editor, [this]() {
        QTextCursor cursor = m_editor->textCursor();
        cursor.removeSelectedText();
        m_editor->setTextCursor(cursor);
    });
    connect(selectAllAction, &QAction::triggered, m_editor, &QTextEdit::selectAll);

    m_editor->setContextMenuPolicy(Qt::CustomContextMenu);
    connect(m_editor, &QWidget::customContextMenuRequested, this, [this](const QPoint& pos) {
        m_contextMenu->exec(m_editor->mapToGlobal(pos));
    });
}

RulerWidget* DocumentTab::ruler() const
{
    return m_ruler;
}

void DocumentTab::syncRuler()
{
    // The editor's page width is stored in 96-DPI pixels; convert it to the
    // ruler's unit so the ruler reflects the actual page width.
    const qreal pageWidthPx = m_editor->pageWidth();
    const qreal widthInUnits = (m_ruler->unit() == RulerWidget::Centimeters)
        ? pageWidthPx * 2.54 / 96.0
        : pageWidthPx / 96.0;
    m_ruler->setLength(widthInUnits);
    m_ruler->setZoom(m_editor->zoomLevel());
    positionRuler();
}

void DocumentTab::updateRulerChip()
{
    if (!m_ruler->isVisible())
        return;
    const QRect cursorRect = m_editor->cursorRect();
    // Route through global screen coordinates: mapTo() between the editor's
    // viewport and the ruler can fail with "parent must be in parent
    // hierarchy" when the MDI subwindow is activating or tearing down.
    const QPoint topLeft =
        m_ruler->mapFromGlobal(m_editor->viewport()->mapToGlobal(cursorRect.topLeft()));
    const QPoint bottomRight =
        m_ruler->mapFromGlobal(m_editor->viewport()->mapToGlobal(cursorRect.bottomRight()));
    m_ruler->setChipPosition((topLeft.x() + bottomRight.x()) / 2.0);
}

void DocumentTab::setRulerVisible(bool visible)
{
    if (m_rulerStrip)
        m_rulerStrip->setVisible(visible);
    m_ruler->setVisible(visible);
    updatePageContainerSize();
    if (visible)
    {
        syncRuler();
        positionRuler();
    }
}

void DocumentTab::setRulerUnit(RulerWidget::Unit unit)
{
    m_ruler->setUnit(unit);
}
