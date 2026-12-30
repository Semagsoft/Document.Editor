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
#include "DocumentEditor.h"
#include "converters/DocxConverter.h"
#include "converters/OdtConverter.h"
#include "converters/RtfConverter.h"
#include "converters/XamlConverter.h"
#include "services/SpellCheckHighlighter.h"
#include "utils/SpellChecker.h"
#include "utils/TextUtils.h"

#include <QAction>
#include <QApplication>
#include <QBuffer>
#include <QClipboard>
#include <QDir>
#include <QFile>
#include <QFileInfo>
#include <QFontDatabase>
#include <QKeyEvent>
#include <QMimeData>
#include <QPaintEvent>
#include <QPainter>
#include <QPrinter>
#include <QRegularExpression>
#include <QSaveFile>
#include <QTextBlock>
#include <QTextCursor>
#include <QTextDocumentFragment>
#include <QTextFragment>
#include <QTextFrame>
#include <QTextList>
#include <QTextTable>

// QTextDocumentFragment does not carry document-level image resources, so a
// plain insertFragment() of a freshly-parsed document drops every embedded
// image on the floor (and the next save loses them silently). Walk the
// source document's frames — tables included — and copy the resources it
// registered into the destination document.
static void copyImageResourcesFromFrame(
    const QTextFrame* srcFrame, const QTextDocument* srcDoc, QTextDocument* dst)
{
    for (QTextFrame::iterator it = srcFrame->begin(); !it.atEnd(); ++it)
    {
        if (const QTextFrame* childFrame = it.currentFrame())
        {
            copyImageResourcesFromFrame(childFrame, srcDoc, dst);
            continue;
        }
        const QTextBlock block = it.currentBlock();
        if (!block.isValid())
            continue;
        for (QTextBlock::iterator fit = block.begin(); !fit.atEnd(); ++fit)
        {
            const QTextFragment frag = fit.fragment();
            if (!frag.isValid())
                continue;
            const QTextCharFormat cf = frag.charFormat();
            if (!cf.isImageFormat())
                continue;
            const QTextImageFormat imgFmt = cf.toImageFormat();
            const QVariant res =
                srcDoc->resource(QTextDocument::ImageResource, QUrl(imgFmt.name()));
            if (res.isValid())
                dst->addResource(QTextDocument::ImageResource, QUrl(imgFmt.name()), res);
        }
    }
}

// Returns true if `path` is safe to open or write. Rejects:
//   * empty names
//   * any ".." path component (directory traversal)
//   * absolute paths that escape the allowed root (documents folder or the
//     current document's directory, whichever applies)
bool DocumentEditor::isSafeFilePath(const QString& path, const QString& allowedRoot)
{
    if (path.isEmpty())
        return false;

    // Reject any ".." component — this is the core traversal guard. Check
    // the raw path first: QDir::cleanPath() would normalize ".." away and
    // defeat the check (e.g. "/tmp/../etc/passwd" would become "/etc/passwd").
    const QStringList rawParts =
        path.split(QRegularExpression(QStringLiteral("[/\\\\]")), Qt::SkipEmptyParts);
    for (const QString& part : rawParts)
    {
        if (part == QLatin1String(".."))
            return false;
    }

    QString cleaned = QDir::cleanPath(path);
    if (cleaned.isEmpty() || cleaned == QLatin1String("."))
        return false;

    // If an allowed root is given, absolute paths must stay within it.
    if (!allowedRoot.isEmpty() && QDir::isAbsolutePath(cleaned))
    {
        QString root = QDir::cleanPath(allowedRoot);
        if (!cleaned.startsWith(root + QLatin1String("/")) && cleaned != root)
            return false;
    }

    return true;
}

DocumentEditor::DocumentEditor(QWidget* parent) : QTextEdit(parent)
{
    setAcceptRichText(true);
    setTabChangesFocus(false);
    setHorizontalScrollBarPolicy(Qt::ScrollBarAlwaysOff);
    setVerticalScrollBarPolicy(Qt::ScrollBarAlwaysOff);
    setLineWrapMode(QTextEdit::WidgetWidth);
    setWordWrapMode(QTextOption::WordWrap);

    // Default page size and margins come from the system default printer so
    // new documents are WYSIWYG from startup (Letter in the US, A4 most
    // elsewhere, with the printer's default margins). Fall back to Letter +
    // 1-inch margins when no default printer is available.
    constexpr QSizeF kLetterSize(816, 1056);
    QSizeF pageSize = kLetterSize;
    QMarginsF pageMargins(96, 96, 96, 96); // 1 inch at 96 DPI
    QPrinter printer(QPrinter::HighResolution);
    if (printer.isValid())
    {
        const QPageSize ps = printer.pageLayout().pageSize();
        const QSizeF printerSize = ps.sizePixels(96);
        if (ps.isValid() && printerSize.width() > 0 && printerSize.height() > 0)
            pageSize = printerSize;
        const QMarginsF pm = printer.pageLayout().marginsPixels(96);
        if (pm.left() >= 0 && pm.top() >= 0 && pm.right() >= 0 && pm.bottom() >= 0)
            pageMargins = pm;
    }
    m_pageSize = pageSize;
    QTextDocument* doc = document();
    doc->setPageSize(pageSize);
    doc->setDocumentMargin(0);
    // Apply margins to the root frame so new documents are WYSIWYG from
    // startup (root frame margins default to 0 otherwise, which would clip
    // content to the page edge despite m_pageMargins holding the right value).
    m_pageMargins = pageMargins;
    QTextFrameFormat frameFmt = doc->rootFrame()->frameFormat();
    frameFmt.setLeftMargin(m_pageMargins.left());
    frameFmt.setRightMargin(m_pageMargins.right());
    frameFmt.setTopMargin(m_pageMargins.top());
    frameFmt.setBottomMargin(m_pageMargins.bottom());
    doc->rootFrame()->setFrameFormat(frameFmt);

    // The editor widget is exactly one sheet of paper: text wraps to the
    // printable page width (WYSIWYG line breaking) instead of the viewport.
    setFixedSize(qRound(pageSize.width()), qRound(pageSize.height()));

    // Apply the default page background (white) to the viewport so the sheet
    // looks like paper on the desk, even with a dark theme.
    setPageBackground(m_pageBackground);

    // Default font
    m_baseFont = QFont(QStringLiteral("Segoe UI"), 12);
    setFont(m_baseFont);
    doc->setDefaultFont(m_baseFont);
    // Default foreground (text) color is black, independent of the theme
    // palette which may tint WindowText (e.g. light gray in the Dark theme).
    setTextColor(Qt::black);

    // Set default paragraph format: 1.15 line spacing
    QTextBlockFormat blockFmt;
    blockFmt.setLineHeight(115, QTextBlockFormat::ProportionalHeight);
    blockFmt.setTopMargin(0);
    blockFmt.setBottomMargin(0);
    QTextCursor cursor(doc);
    cursor.select(QTextCursor::Document);
    cursor.mergeBlockFormat(blockFmt);

    m_baseFontPointSize = m_baseFont.pointSizeF();

    m_statsTimer = new QTimer(this);
    m_statsTimer->setSingleShot(true);
    m_statsTimer->setInterval(200);
    connect(m_statsTimer, &QTimer::timeout, this, &DocumentEditor::updateStats);

    connectDocumentSignals();
    updateStats();
}

void DocumentEditor::paintEvent(QPaintEvent* event)
{
    QTextEdit::paintEvent(event);

    // Draw a subtle page border so the sheet stands out from the desk.
    QPainter p(viewport());
    p.setRenderHint(QPainter::Antialiasing, false);
    p.setPen(QColor(190, 190, 190));
    const QRect r = viewport()->rect();
    p.drawRect(r.adjusted(0, 0, -1, -1));
}

void DocumentEditor::connectDocumentSignals()
{
    connect(this, &QTextEdit::textChanged, this, [this]() {
        if (!m_fileChanged)
        {
            m_fileChanged = true;
            emit modifiedChanged(true);
        }
        scheduleStatsUpdate();
    });

    connect(this, &QTextEdit::cursorPositionChanged, this, [this]() {
        scheduleStatsUpdate();
        emit cursorPositionUpdated();

        // Contextual tab detection: table / shape / chart / image under the cursor.
        QTextCursor cursor = textCursor();
        if (!cursor.hasSelection())
        {
            QTextTable* table = cursor.currentTable();
            bool inTable = (table != nullptr);
            if (inTable != m_inTable)
            {
                m_inTable = inTable;
                emit tableContextChanged(inTable);
            }

            const QTextCharFormat fmt = cursor.charFormat();
            const bool isImage = fmt.isImageFormat();
            const QVariant userProp = fmt.property(QTextFormat::UserProperty);
            const QString userPropStr = userProp.isValid() ? userProp.toString() : QString();

            // Shapes and charts are tagged via UserProperty when inserted
            // (see InsertService). Regular images carry no tag.
            bool onShape = (userPropStr == QStringLiteral("shape"));
            bool onChart = isImage && userProp.isValid() && userPropStr != QStringLiteral("shape");

            if (onShape != m_onShape)
            {
                m_onShape = onShape;
                emit shapeContextChanged(onShape);
            }
            if (onChart != m_onChart)
            {
                m_onChart = onChart;
                emit chartContextChanged(onChart);
            }
            // Regular images only (no shape/chart tag).
            bool onRegularImage = isImage && !onShape && !onChart;
            if (onRegularImage != m_onImage)
            {
                m_onImage = onRegularImage;
                emit imageContextChanged(onRegularImage);
            }
        }
        else
        {
            // A text selection clears contextual state.
            if (m_inTable)
            {
                m_inTable = false;
                emit tableContextChanged(false);
            }
            if (m_onImage)
            {
                m_onImage = false;
                emit imageContextChanged(false);
            }
            if (m_onShape)
            {
                m_onShape = false;
                emit shapeContextChanged(false);
            }
            if (m_onChart)
            {
                m_onChart = false;
                emit chartContextChanged(false);
            }
        }
    });
}

void DocumentEditor::refreshStats()
{
    updateStats();
}

void DocumentEditor::scheduleStatsUpdate()
{
    if (!m_statsTimer->isActive())
        m_statsTimer->start();
}

// ============================================================
// Document State
// ============================================================

QString DocumentEditor::documentName() const
{
    return m_documentName;
}
void DocumentEditor::setDocumentName(const QString& name)
{
    m_documentName = name;
    QFileInfo fi(name);
    m_readOnlyFile = fi.exists() && !fi.isWritable();
    setReadOnly(m_readOnlyFile);
}

bool DocumentEditor::isModified() const
{
    return m_fileChanged;
}

void DocumentEditor::setModified(bool changed)
{
    if (m_fileChanged != changed)
    {
        m_fileChanged = changed;
        emit modifiedChanged(changed);
    }
}

bool DocumentEditor::isReadOnlyFile() const
{
    return m_readOnlyFile;
}

// ============================================================
// Page Setup
// ============================================================

QMarginsF DocumentEditor::pageMargins() const
{
    return m_pageMargins;
}

void DocumentEditor::setPageMargins(const QMarginsF& margins)
{
    m_pageMargins = margins;
    QTextFrameFormat frameFmt = document()->rootFrame()->frameFormat();
    frameFmt.setLeftMargin(margins.left());
    frameFmt.setRightMargin(margins.right());
    frameFmt.setTopMargin(margins.top());
    frameFmt.setBottomMargin(margins.bottom());
    document()->rootFrame()->setFrameFormat(frameFmt);
}

qreal DocumentEditor::pageWidth() const
{
    return m_pageSize.width();
}

void DocumentEditor::setPageWidth(qreal width)
{
    m_pageSize.setWidth(width);
    document()->setPageSize(m_pageSize);
}

qreal DocumentEditor::pageHeight() const
{
    return m_pageSize.height();
}

void DocumentEditor::setPageHeight(qreal height)
{
    m_pageSize.setHeight(height);
    document()->setPageSize(m_pageSize);
}

// ============================================================
// Zoom
// ============================================================

qreal DocumentEditor::zoomLevel() const
{
    return m_zoomLevel;
}

void DocumentEditor::setZoomLevel(qreal level)
{
    level = qBound(0.1, level, 5.0);
    const qreal factor = m_zoomLevel > 0 ? level / m_zoomLevel : 1.0;
    const bool scaleContent = !qFuzzyCompare(m_zoomLevel, level);
    m_zoomLevel = level;

    QFont zoomedFont = m_baseFont;
    zoomedFont.setPointSizeF(m_baseFontPointSize * m_zoomLevel);
    setFont(zoomedFont);

    // setFont() only rescales text that has no explicit char format. Scale
    // runs that carry an explicit font size too, so loaded/formatted documents
    // actually respond to zoom.
    if (!scaleContent)
        return;

    QTextDocument* doc = document();
    QTextCursor editCursor(doc);
    editCursor.beginEditBlock();

    // Walk every frame (root + table cells) so formatted runs inside tables
    // respond to zoom too. A rootFrame()-only iteration skips child frames.
    auto scaleFragments = [factor, doc](auto&& self, QTextFrame* frame) -> void {
        for (QTextFrame::iterator fit = frame->begin(); !fit.atEnd(); ++fit)
        {
            if (QTextFrame* child = fit.currentFrame())
            {
                self(self, child);
                continue;
            }
            const QTextBlock block = fit.currentBlock();
            if (!block.isValid())
                continue;
            for (QTextBlock::iterator bit = block.begin(); !bit.atEnd(); ++bit)
            {
                const QTextFragment fragment = bit.fragment();
                if (!fragment.isValid() || fragment.charFormat().fontPointSize() <= 0)
                    continue;
                QTextCharFormat fmt = fragment.charFormat();
                fmt.setFontPointSize(fmt.fontPointSize() * factor);
                QTextCursor c(doc);
                c.setPosition(fragment.position());
                c.setPosition(fragment.position() + fragment.length(), QTextCursor::KeepAnchor);
                c.setCharFormat(fmt);
            }
        }
    };
    scaleFragments(scaleFragments, doc->rootFrame());

    editCursor.endEditBlock();
}

void DocumentEditor::setBaseFont(const QFont& font)
{
    m_baseFont = font;
    if (m_baseFont.pointSizeF() > 0)
        m_baseFontPointSize = m_baseFont.pointSizeF();
    document()->setDefaultFont(m_baseFont);
    setZoomLevel(m_zoomLevel);
}

void DocumentEditor::setBaseFontPointSize(qreal size)
{
    QFont font = m_baseFont;
    font.setPointSizeF(size);
    setBaseFont(font);
}

// ============================================================
// Statistics
// ============================================================

void DocumentEditor::updateStats()
{
    QTextCursor cursor = textCursor();
    QTextDocument* doc = document();

    // Line count and current line
    int blockNum = cursor.blockNumber() + 1;
    int totalBlocks = doc->blockCount();

    // Column
    int col = cursor.positionInBlock() + 1;
    int maxCol = col;
    QTextBlock block = cursor.block();
    if (block.isValid())
        // QTextBlock::length() counts the paragraph separator — the visible
        // column count is the plain-text width of the line.
        maxCol = block.text().length();

    m_selectedLine = blockNum;
    m_lineCount = totalBlocks;
    m_selectedColumn = col;
    // An empty line still has a column 1 (cursor position), so total
    // columns must be at least 1 — otherwise the status bar would show
    // "Col: 1 of 0" on a fresh/empty document.
    m_columnCount = qMax(1, maxCol);

    // Word count
    QString text = doc->toPlainText();
    text = text.replace(QRegularExpression(QStringLiteral("[\\r\\n]+")), QStringLiteral(" "));
    text = text.trimmed();
    m_wordCount = 0;
    if (!text.isEmpty())
    {
        QStringList words =
            text.split(QRegularExpression(QStringLiteral("\\s+")), Qt::SkipEmptyParts);
        m_wordCount = words.size();
    }
}

// ============================================================
// Table operations (contextual tab)
// ============================================================

void DocumentEditor::insertTableRowAbove()
{
    QTextCursor cursor = textCursor();
    QTextTable* table = cursor.currentTable();
    if (!table)
        return;
    const int row = table->cellAt(cursor).row();
    table->insertRows(row, 1);
    cursor = table->cellAt(row, 0).firstCursorPosition();
    setTextCursor(cursor);
}

void DocumentEditor::insertTableRowBelow()
{
    QTextCursor cursor = textCursor();
    QTextTable* table = cursor.currentTable();
    if (!table)
        return;
    const int row = table->cellAt(cursor).row();
    table->insertRows(row + 1, 1);
    cursor = table->cellAt(row + 1, 0).firstCursorPosition();
    setTextCursor(cursor);
}

void DocumentEditor::deleteTableRow()
{
    QTextCursor cursor = textCursor();
    QTextTable* table = cursor.currentTable();
    if (!table || table->rows() <= 1)
        return;
    const int row = table->cellAt(cursor).row();
    table->removeRows(row, 1);
    const int targetRow = qMin(row, table->rows() - 1);
    cursor = table->cellAt(targetRow, 0).firstCursorPosition();
    setTextCursor(cursor);
}

void DocumentEditor::insertTableColumnLeft()
{
    QTextCursor cursor = textCursor();
    QTextTable* table = cursor.currentTable();
    if (!table)
        return;
    const int col = table->cellAt(cursor).column();
    table->insertColumns(col, 1);
}

void DocumentEditor::insertTableColumnRight()
{
    QTextCursor cursor = textCursor();
    QTextTable* table = cursor.currentTable();
    if (!table)
        return;
    const int col = table->cellAt(cursor).column();
    table->insertColumns(col + 1, 1);
}

void DocumentEditor::deleteTableColumn()
{
    QTextCursor cursor = textCursor();
    QTextTable* table = cursor.currentTable();
    if (!table || table->columns() <= 1)
        return;
    const int col = table->cellAt(cursor).column();
    table->removeColumns(col, 1);
}

// ============================================================
// Image/shape/chart operations (contextual tab).
// resetImageSize() works on images, shapes, and charts: they are all
// stored as QTextImageFormat, so isImageFormat() returns true for each.
// ============================================================

void DocumentEditor::resetImageSize()
{
    QTextCursor cursor = textCursor();
    if (!cursor.charFormat().isImageFormat())
        return;
    QTextImageFormat fmt = cursor.charFormat().toImageFormat();
    // Width/height of 0 lets Qt render the image at its natural size.
    fmt.setWidth(0);
    fmt.setHeight(0);
    cursor.mergeCharFormat(fmt);
}

int DocumentEditor::lineCount() const
{
    return m_lineCount;
}
int DocumentEditor::columnCount() const
{
    return m_columnCount;
}
int DocumentEditor::wordCount() const
{
    return m_wordCount;
}
int DocumentEditor::selectedLineNumber() const
{
    return m_selectedLine;
}
int DocumentEditor::selectedColumnNumber() const
{
    return m_selectedColumn;
}

// ============================================================
// Find
// ============================================================

QTextCursor DocumentEditor::findWord(const QString& word, const QTextCursor& start)
{
    QTextCursor cursor = document()->find(word, start.isNull() ? textCursor() : start);
    if (!cursor.isNull())
    {
        setTextCursor(cursor);
        ensureCursorVisible();
    }
    return cursor;
}

void DocumentEditor::goToLine(int lineNumber)
{
    if (lineNumber < 1)
        lineNumber = 1;
    QTextBlock block = document()->findBlockByNumber(lineNumber - 1);
    if (!block.isValid())
        block = document()->lastBlock();
    QTextCursor cursor(block);
    setTextCursor(cursor);
    ensureCursorVisible();
}

// ============================================================
// Formatting Toggles
// ============================================================

void DocumentEditor::toggleBold()
{
    QTextCursor cursor = textCursor();
    cursor.beginEditBlock();
    QTextCharFormat fmt;
    fmt.setFontWeight(
        cursor.charFormat().fontWeight() == QFont::Bold ? QFont::Normal : QFont::Bold);
    cursor.mergeCharFormat(fmt);
    cursor.endEditBlock();
    setTextCursor(cursor);
}

void DocumentEditor::toggleItalic()
{
    QTextCursor cursor = textCursor();
    cursor.beginEditBlock();
    QTextCharFormat fmt;
    fmt.setFontItalic(!cursor.charFormat().fontItalic());
    cursor.mergeCharFormat(fmt);
    cursor.endEditBlock();
    setTextCursor(cursor);
}

void DocumentEditor::toggleUnderline()
{
    QTextCursor cursor = textCursor();
    cursor.beginEditBlock();
    QTextCharFormat fmt;
    fmt.setFontUnderline(!cursor.charFormat().fontUnderline());
    cursor.mergeCharFormat(fmt);
    cursor.endEditBlock();
    setTextCursor(cursor);
}

void DocumentEditor::toggleStrikethrough()
{
    QTextCursor cursor = textCursor();
    cursor.beginEditBlock();
    QTextCharFormat fmt;
    fmt.setFontStrikeOut(!cursor.charFormat().fontStrikeOut());
    cursor.mergeCharFormat(fmt);
    cursor.endEditBlock();
    setTextCursor(cursor);
}

void DocumentEditor::toggleSubscript()
{
    QTextCursor cursor = textCursor();
    cursor.beginEditBlock();
    QTextCharFormat fmt;
    fmt.setVerticalAlignment(
        cursor.charFormat().verticalAlignment() == QTextCharFormat::AlignSubScript
            ? QTextCharFormat::AlignNormal
            : QTextCharFormat::AlignSubScript);
    cursor.mergeCharFormat(fmt);
    cursor.endEditBlock();
    setTextCursor(cursor);
}

void DocumentEditor::toggleSuperscript()
{
    QTextCursor cursor = textCursor();
    cursor.beginEditBlock();
    QTextCharFormat fmt;
    fmt.setVerticalAlignment(
        cursor.charFormat().verticalAlignment() == QTextCharFormat::AlignSuperScript
            ? QTextCharFormat::AlignNormal
            : QTextCharFormat::AlignSuperScript);
    cursor.mergeCharFormat(fmt);
    cursor.endEditBlock();
    setTextCursor(cursor);
}

void DocumentEditor::clearFormatting()
{
    QTextCursor cursor = textCursor();
    cursor.beginEditBlock();
    QTextCharFormat fmt;
    if (!cursor.hasSelection())
        cursor.select(QTextCursor::WordUnderCursor);
    fmt.setFont(QFont());
    fmt.setFontWeight(QFont::Normal);
    fmt.setFontItalic(false);
    fmt.setFontUnderline(false);
    fmt.setFontStrikeOut(false);
    fmt.setVerticalAlignment(QTextCharFormat::AlignNormal);
    cursor.setCharFormat(fmt);
    cursor.endEditBlock();
    setTextCursor(cursor);
}

// ============================================================
// Alignment
// ============================================================

void DocumentEditor::setParagraphAlignment(Qt::Alignment align)
{
    QTextBlockFormat fmt;
    fmt.setAlignment(align);
    QTextCursor cursor = textCursor();
    cursor.mergeBlockFormat(fmt);
    setTextCursor(cursor);
}

// ============================================================
// Lists
// ============================================================

void DocumentEditor::toggleBulletList()
{
    QTextCursor cursor = textCursor();
    QTextBlock block = cursor.block();
    QTextList* list = block.textList();

    if (list && list->format().style() == QTextListFormat::ListDisc)
    {
        list->remove(block);
        QTextBlockFormat bfmt;
        bfmt.setIndent(0);
        cursor.setBlockFormat(bfmt);
    }
    else
    {
        QTextListFormat listFmt;
        listFmt.setStyle(QTextListFormat::ListDisc);
        listFmt.setIndent(1);
        cursor.createList(listFmt);
    }
    setTextCursor(cursor);
}

void DocumentEditor::toggleNumberList()
{
    QTextCursor cursor = textCursor();
    QTextBlock block = cursor.block();
    QTextList* list = block.textList();

    if (list && list->format().style() == QTextListFormat::ListDecimal)
    {
        list->remove(block);
        QTextBlockFormat bfmt;
        bfmt.setIndent(0);
        cursor.setBlockFormat(bfmt);
    }
    else
    {
        QTextListFormat listFmt;
        listFmt.setStyle(QTextListFormat::ListDecimal);
        listFmt.setIndent(1);
        cursor.createList(listFmt);
    }
    setTextCursor(cursor);
}

// ============================================================
// Indent
// ============================================================

void DocumentEditor::indentMore()
{
    QTextCursor cursor = textCursor();
    QTextBlockFormat fmt;
    fmt.setIndent(cursor.blockFormat().indent() + 1);
    cursor.mergeBlockFormat(fmt);
    setTextCursor(cursor);
}

void DocumentEditor::indentLess()
{
    QTextCursor cursor = textCursor();
    int indent = cursor.blockFormat().indent();
    if (indent > 0)
    {
        QTextBlockFormat fmt;
        fmt.setIndent(indent - 1);
        cursor.mergeBlockFormat(fmt);
        setTextCursor(cursor);
    }
}

// ============================================================
// Line Spacing
// ============================================================

void DocumentEditor::setLineSpacing(qreal spacing)
{
    QTextBlockFormat fmt;
    fmt.setLineHeight(static_cast<int>(spacing * 100), QTextBlockFormat::ProportionalHeight);
    QTextCursor cursor = textCursor();
    cursor.mergeBlockFormat(fmt);
    setTextCursor(cursor);
}

// ============================================================
// Page Orientation
// ============================================================

void DocumentEditor::togglePageOrientation()
{
    const qreal temp = m_pageSize.width();
    m_pageSize.setWidth(m_pageSize.height());
    m_pageSize.setHeight(temp);
    document()->setPageSize(m_pageSize);
    setFixedSize(qRound(m_pageSize.width()), qRound(m_pageSize.height()));
}

// ============================================================
// Page Background
// ============================================================

QColor DocumentEditor::pageBackground() const
{
    return m_pageBackground;
}

void DocumentEditor::setPageBackground(const QColor& color)
{
    m_pageBackground = color;
    QPalette p = viewport()->palette();
    p.setColor(QPalette::Base, color);
    p.setColor(QPalette::Window, color);
    viewport()->setPalette(p);
    viewport()->setAutoFillBackground(true);
    // Force the background via stylesheet so it overrides any global
    // theme stylesheet (e.g. dark.qss sets QTextEdit { background: #333337 }).
    viewport()->setStyleSheet(QStringLiteral("background-color: %1;").arg(color.name()));
}

// ============================================================
// Text Direction
// ============================================================

void DocumentEditor::setTextDirection(Qt::LayoutDirection direction)
{
    QTextBlockFormat fmt;
    fmt.setLayoutDirection(direction);
    QTextCursor cursor = textCursor();
    cursor.mergeBlockFormat(fmt);
    setTextCursor(cursor);
}

// ============================================================
// Case
// ============================================================

void DocumentEditor::toUpperCase()
{
    QTextCursor cursor = textCursor();
    cursor.beginEditBlock();
    if (!cursor.hasSelection())
        cursor.select(QTextCursor::WordUnderCursor);
    cursor.insertText(TextUtils::toUpperCase(cursor.selectedText()));
    cursor.endEditBlock();
    setTextCursor(cursor);
}

void DocumentEditor::toLowerCase()
{
    QTextCursor cursor = textCursor();
    cursor.beginEditBlock();
    if (!cursor.hasSelection())
        cursor.select(QTextCursor::WordUnderCursor);
    cursor.insertText(TextUtils::toLowerCase(cursor.selectedText()));
    cursor.endEditBlock();
    setTextCursor(cursor);
}

void DocumentEditor::toTitleCase()
{
    QTextCursor cursor = textCursor();
    cursor.beginEditBlock();
    if (!cursor.hasSelection())
        cursor.select(QTextCursor::WordUnderCursor);
    cursor.insertText(TextUtils::titleCase(cursor.selectedText()));
    cursor.endEditBlock();
    setTextCursor(cursor);
}

void DocumentEditor::toSentenceCase()
{
    QTextCursor cursor = textCursor();
    cursor.beginEditBlock();
    if (!cursor.hasSelection())
        cursor.select(QTextCursor::WordUnderCursor);
    cursor.insertText(TextUtils::sentenceCase(cursor.selectedText()));
    cursor.endEditBlock();
    setTextCursor(cursor);
}

void DocumentEditor::toToggleCase()
{
    QTextCursor cursor = textCursor();
    cursor.beginEditBlock();
    if (!cursor.hasSelection())
        cursor.select(QTextCursor::WordUnderCursor);
    cursor.insertText(TextUtils::toggleCase(cursor.selectedText()));
    cursor.endEditBlock();
    setTextCursor(cursor);
}

// ============================================================
// Spell Check
// ============================================================

void DocumentEditor::setSpellChecker(std::shared_ptr<SpellChecker> checker)
{
    if (m_spellChecker == checker)
        return;
    m_spellChecker = std::move(checker);
    if (m_spellCheckEnabled)
    {
        if (m_spellHighlighter)
        {
            m_spellHighlighter->setDocument(nullptr);
            delete m_spellHighlighter;
        }
        m_spellHighlighter =
            m_spellChecker ? new SpellCheckHighlighter(document(), m_spellChecker) : nullptr;
    }
}

SpellChecker* DocumentEditor::spellChecker() const
{
    return m_spellChecker.get();
}

void DocumentEditor::setSpellCheckEnabled(bool enabled)
{
    if (m_spellCheckEnabled == enabled)
        return;
    m_spellCheckEnabled = enabled;
    if (enabled && m_spellChecker && !m_spellHighlighter)
    {
        m_spellHighlighter = new SpellCheckHighlighter(document(), m_spellChecker);
    }
    else if (!enabled && m_spellHighlighter)
    {
        m_spellHighlighter->setDocument(nullptr);
        delete m_spellHighlighter;
        m_spellHighlighter = nullptr;
    }
}

// ============================================================
// File I/O
// ============================================================

bool DocumentEditor::loadFromFile(const QString& filename, QString* errorDetail)
{
    // Validate input filename
    if (filename.isEmpty())
    {
        if (errorDetail)
            *errorDetail = tr("Filename cannot be empty.");
        return false;
    }

    // Check for path traversal attempts
    if (!isSafeFilePath(filename))
    {
        if (errorDetail)
            *errorDetail = tr("Invalid file path detected.");
        return false;
    }

    QFileInfo fi(filename);
    QFile file(filename);
    if (!file.open(QIODevice::ReadOnly))
    {
        if (errorDetail)
            *errorDetail = tr("The file could not be read: %1").arg(file.errorString());
        return false;
    }

    constexpr qint64 kMaxFileSize = 50 * 1024 * 1024;
    constexpr qint64 kMaxFileSizeMB = 50;
    if (file.size() > kMaxFileSize)
    {
        file.close();
        if (errorDetail)
            *errorDetail = tr("The file is too large to open (max %1 MB).").arg(kMaxFileSizeMB);
        return false;
    }

    QByteArray data = file.readAll();
    file.close();

    // Load into a temporary document so a failed parse never partially mutates
    // the live editor document.
    QTextDocument tempDoc;
    tempDoc.setPageSize(m_pageSize);
    tempDoc.setDocumentMargin(document()->documentMargin());

    QString ext = fi.suffix().toLower();

    bool ok = false;
    if (ext == QStringLiteral("xaml") || ext == QStringLiteral("dexml"))
    {
        QString xml = QString::fromUtf8(data);
        ok = XamlConverter::loadFromXaml(
            xml, &tempDoc, m_pageMargins, m_pageBackground, fi.absolutePath());
        if (!ok && errorDetail)
            *errorDetail = tr("The file could not be opened as an XAML document.");
    }
    else if (ext == QStringLiteral("odt"))
    {
        ok = OdtConverter::loadFromOdt(data, &tempDoc, m_pageMargins, m_pageBackground);
        if (!ok && errorDetail)
            *errorDetail = tr("The file could not be opened as an OpenDocument (.odt) document.");
    }
    else if (ext == QStringLiteral("html") || ext == QStringLiteral("htm"))
    {
        QString html = QString::fromUtf8(data);
        tempDoc.setHtml(html);
        ok = true;
    }
    else if (ext == QStringLiteral("docx"))
    {
        ok = DocxConverter::loadFromDocx(data, &tempDoc, m_pageMargins, m_pageBackground);
        if (!ok && errorDetail)
            *errorDetail = tr("The file could not be opened as a Word (.docx) document.");
    }
    else if (ext == QStringLiteral("rtf"))
    {
        ok = RtfConverter::loadFromRtf(data, &tempDoc);
        if (!ok && errorDetail)
            *errorDetail =
                tr("The file could not be opened as a Rich Text Format (.rtf) document.");
    }
    else if (ext == QStringLiteral("txt"))
    {
        tempDoc.setPlainText(QString::fromUtf8(data));
        ok = true;
    }
    else if (ext.isEmpty())
    {
        if (isLikelyBinary(data))
        {
            if (errorDetail)
                *errorDetail = tr("The file appears to be a binary format that cannot be opened.");
            return false;
        }
        tempDoc.setPlainText(QString::fromUtf8(data));
        ok = true;
    }
    else
    {
        if (isLikelyBinary(data))
        {
            if (errorDetail)
                *errorDetail = tr("The file format \"%1\" is not supported.").arg(ext);
            return false;
        }
        tempDoc.setPlainText(QString::fromUtf8(data));
        ok = true;
    }

    if (!ok)
    {
        if (errorDetail && errorDetail->isEmpty())
            *errorDetail = tr("The file could not be read.");
        return false;
    }

    // Apply the page margins (the XAML/DOCX loaders updated m_pageMargins as
    // an out-parameter) to the temp document's root frame — page margins live
    // there, and restoreDocument() copies the root frame format into the live
    // document. Without this the margins are silently zeroed on open.
    {
        QTextFrameFormat frameFmt = tempDoc.rootFrame()->frameFormat();
        frameFmt.setLeftMargin(m_pageMargins.left());
        frameFmt.setRightMargin(m_pageMargins.right());
        frameFmt.setTopMargin(m_pageMargins.top());
        frameFmt.setBottomMargin(m_pageMargins.bottom());
        tempDoc.rootFrame()->setFrameFormat(frameFmt);
    }

    // Success: apply the fully-loaded temporary document to the live document.
    restoreDocument(&tempDoc);

    setDocumentName(filename);
    m_fileChanged = false;
    emit modifiedChanged(false);
    document()->setModified(false);
    updateStats();

    return true;
}

void DocumentEditor::restoreDocument(const QTextDocument* source)
{
    QTextDocument* doc = document();
    const QSizeF pageSize = source->pageSize();
    const qreal margin = source->documentMargin();

    QTextCursor cursor(doc);
    cursor.select(QTextCursor::Document);
    cursor.removeSelectedText();
    copyImageResourcesFromFrame(source->rootFrame(), source, doc);
    cursor.insertFragment(QTextDocumentFragment(source));

    // Page margins live on the root frame's format; page size and document
    // margin alone don't round-trip them, so copy the root frame too.
    doc->rootFrame()->setFrameFormat(source->rootFrame()->frameFormat());
    if (pageSize.width() > 0 && pageSize.height() > 0)
        m_pageSize = pageSize;
    doc->setPageSize(m_pageSize);
    doc->setDocumentMargin(margin);
    doc->setModified(false);
}

bool DocumentEditor::isLikelyBinary(const QByteArray& data) const
{
    if (data.isEmpty())
        return false;

    int total = data.size();
    int nullCount = 0;
    int nonPrintableCount = 0;
    int sampleSize = qMin(total, 65536);

    for (int i = 0; i < sampleSize; ++i)
    {
        unsigned char c = static_cast<unsigned char>(data[i]);
        if (c == '\0')
            ++nullCount;
        else if (c < 8 && c != '\t' && c != '\r' && c != '\n')
            ++nonPrintableCount;
    }

    if (nullCount * 100 / sampleSize > 5)
        return true;

    if (nonPrintableCount * 100 / sampleSize > 30)
        return true;

    return false;
}

bool DocumentEditor::saveToFile(
    const QString& filename, bool updateDocumentName, QString* errorDetail)
{
    auto fail = [&errorDetail](const QString& message) {
        if (errorDetail)
            *errorDetail = message;
        return false;
    };

    // Validate input filename
    if (filename.isEmpty())
    {
        qWarning() << "Cannot save to empty filename";
        return fail(tr("Cannot save to an empty filename."));
    }

    // Check for path traversal attempts
    if (!isSafeFilePath(filename))
    {
        qWarning() << "Invalid file path detected in saveToFile:" << filename;
        return fail(tr("The file path is invalid."));
    }

    QFileInfo fi(filename);
    QString ext = fi.suffix().toLower();

    // Serialize to bytes before touching the destination file, so a converter
    // failure never truncates the user's previous file.
    QByteArray payload;
    bool allowEmptyPayload = false;
    if (ext == QStringLiteral("xaml") || ext == QStringLiteral("dexml"))
    {
        payload = XamlConverter::saveToXaml(document(), m_pageMargins, m_pageBackground).toUtf8();
    }
    else if (ext == QStringLiteral("odt"))
    {
        payload = OdtConverter::saveToOdt(document(), m_pageMargins, m_pageBackground);
    }
    else if (ext == QStringLiteral("html") || ext == QStringLiteral("htm"))
    {
        payload = toHtml().toUtf8();
        allowEmptyPayload = true;
    }
    else if (ext == QStringLiteral("docx"))
    {
        payload = DocxConverter::saveToDocx(document(), m_pageMargins, m_pageBackground);
    }
    else if (ext == QStringLiteral("rtf"))
    {
        payload = RtfConverter::saveToRtf(document());
    }
    else
    {
        payload = toPlainText().toUtf8();
        allowEmptyPayload = true;
    }

    if (payload.isEmpty() && !allowEmptyPayload)
    {
        qWarning() << "Converter produced no output for" << filename;
        return fail(tr("The document could not be converted to the requested format."));
    }

    // QSaveFile writes to a sibling temp file and atomically renames on commit(),
    // so the destination is never left half-written.
    QSaveFile file(filename);
    if (!file.open(QIODevice::WriteOnly))
    {
        qWarning() << "Failed to open file for writing:" << filename
                   << "Error:" << file.errorString();
        return fail(tr("Could not open the file for writing:\n%1").arg(file.errorString()));
    }

    if (file.write(payload) != payload.size() || !file.commit())
    {
        qWarning() << "Failed to write file:" << filename << "Error:" << file.errorString();
        return fail(tr("Could not write the file:\n%1").arg(file.errorString()));
    }

    if (updateDocumentName)
    {
        m_documentName = filename;
        m_fileChanged = false;
        emit modifiedChanged(false);
        document()->setModified(false);
        emit saved(filename);
    }

    return true;
}

// ============================================================
// Events
// ============================================================

void DocumentEditor::keyPressEvent(QKeyEvent* event)
{
    if (event->key() == Qt::Key_Tab)
    {
        QTextCursor cursor = textCursor();
        QTextBlock block = cursor.block();

        // Inside a list — increase/decrease list indent
        if (QTextList* list = block.textList())
        {
            if (event->modifiers() & Qt::ShiftModifier)
            {
                indentLess();
            }
            else
            {
                QTextListFormat fmt = list->format();
                fmt.setIndent(fmt.indent() + 1);
                list->setFormat(fmt);
            }
            return;
        }

        // Inside a table — move to next/previous cell
        QTextTable* table = cursor.currentTable();
        if (table)
        {
            if (event->modifiers() & Qt::ShiftModifier)
            {
                QTextCursor prevCursor = cursor;
                prevCursor.movePosition(QTextCursor::PreviousCell);
                if (prevCursor.currentTable() == table)
                    setTextCursor(prevCursor);
                return;
            }
            // If at end of last cell, insert a new row
            int curRow = table->cellAt(cursor).row();
            int curCol = table->cellAt(cursor).column();
            if (curRow == table->rows() - 1 && curCol == table->columns() - 1)
            {
                table->appendRows(1);
                cursor = table->cellAt(curRow + 1, 0).firstCursorPosition();
                setTextCursor(cursor);
                return;
            }
            QTextCursor nextCursor = cursor;
            nextCursor.movePosition(QTextCursor::NextCell);
            if (nextCursor.currentTable() == table)
                setTextCursor(nextCursor);
            return;
        }

        // Default: increase block indent
        if (event->modifiers() & Qt::ShiftModifier)
        {
            indentLess();
        }
        else
        {
            indentMore();
        }
        return;
    }
    QTextEdit::keyPressEvent(event);
}
