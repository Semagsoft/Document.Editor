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

#include <QImage>
#include <QMap>
#include <QMarginsF>
#include <QString>
#include <QTextBlockFormat>
#include <QTextCharFormat>
#include <QTextCursor>
#include <QTextDocument>
#include <QTextEdit>
#include <QVector>

#include <QEvent>
#include <QTextListFormat>
#include <QTimer>
#include <memory>

#include "converters/PageSetup.h"

class SpellChecker;
class SpellCheckHighlighter;
class QPaintEvent;
class QPainter;
class QPrinter;

class DocumentEditor : public QTextEdit
{
    Q_OBJECT

public:
    explicit DocumentEditor(QWidget* parent = nullptr);

    // Returns true if `path` is safe to open or write. See the definition
    // for the exact rejection rules.
    static bool isSafeFilePath(const QString& path, const QString& allowedRoot = QString());

    // Document state
    QString documentName() const;
    void setDocumentName(const QString& name);
    bool isModified() const;
    void setModified(bool changed);
    bool isReadOnlyFile() const;

    // Page setup
    QMarginsF pageMargins() const;
    void setPageMargins(const QMarginsF& margins);
    qreal pageWidth() const;
    void setPageWidth(qreal width);
    qreal pageHeight() const;
    void setPageHeight(qreal height);

    // Dark theme: inverts page colors on screen while keeping print output
    // white. When enabled, the page background is drawn dark and text is
    // light; printDocument() always uses white paper regardless of this flag.
    bool isDarkMode() const;
    void setDarkMode(bool dark);

    // Zoom
    qreal zoomLevel() const;
    void setZoomLevel(qreal level);
    void setBaseFont(const QFont& font);
    void setBaseFontPointSize(qreal size);

    // Statistics
    int lineCount() const;
    int columnCount() const;
    int wordCount() const;
    int selectedLineNumber() const;
    int selectedColumnNumber() const;

    // Find
    QTextCursor findWord(const QString& word, const QTextCursor& start = QTextCursor());
    void goToLine(int lineNumber);

    // Table operations (contextual tab)
    void insertTableRowAbove();
    void insertTableRowBelow();
    void deleteTableRow();
    void insertTableColumnLeft();
    void insertTableColumnRight();
    void deleteTableColumn();

    // Table formatting (contextual tab)
    void setTableBorders(bool enabled);
    void setTableShading(const QColor& color);
    void setTableAlignment(Qt::Alignment alignment);

    // Image/shape/chart operations (contextual tab).
    // resetImageSize() works on images, shapes, and charts: they are all
    // stored as QTextImageFormat, so isImageFormat() returns true for each.
    void resetImageSize();

    // Object sizing (contextual tab) — applies to the image/shape/chart under
    // the cursor via QTextImageFormat width/height.
    void setObjectSize(qreal width, qreal height);

    // Shape formatting (contextual tab) — applies to the shape under the
    // cursor. Shapes are QTextImageFormat tagged with UserProperty "shape".
    void setShapeFill(const QColor& color);
    void setShapeOutline(const QColor& color);

    // Chart formatting (contextual tab) — applies to the chart under the
    // cursor. Charts are QTextImageFormat tagged with a "chart_*" resource
    // name or a UserProperty ending in "Chart".
    void setChartType(const QString& chartType);

    // Current contextual-tab state, so RibbonBar can query it when the
    // active editor changes instead of relying only on edge signals.
    bool inTable() const;
    bool onImage() const;
    bool onShape() const;
    bool onChart() const;

    // Formatting toggles
    void toggleBold();
    void toggleItalic();
    void toggleUnderline();
    void toggleStrikethrough();
    void toggleSubscript();
    void toggleSuperscript();
    void clearFormatting();

    // Paragraph styles (Styles gallery on the Home tab). Applies the named
    // paragraph style's character and block format to the current selection
    // (or the current word/paragraph when nothing is selected).
    void applyParagraphStyle(const QString& styleName);

    // Alignment
    void setParagraphAlignment(Qt::Alignment align);

    // Lists
    void toggleBulletList();
    void toggleNumberList();

    // Indent
    void indentMore();
    void indentLess();

    // Line spacing
    void setLineSpacing(qreal spacing);

    // Page orientation
    void togglePageOrientation();

    // Multi-section page setup. When empty (the common case) the document
    // behaves as a single section using pageWidth()/pageHeight()/
    // pageMargins(). Sections are populated by the DOCX/ODT loaders.
    QVector<PageSection> sections() const;
    void setSections(const QVector<PageSection>& sections);
    QVector<PageGeometry> pagesGeometry() const { return m_pages; }
    int sectionIndexAtCursor() const;

    // Multipage pagination. The editor is a single tall widget holding every
    // page (sheets are ruled at each page-height boundary); page count and
    // the cursor's page are computed from block layout heights + margins +
    // manual page breaks (QTextBlockFormat::PageBreak_AlwaysBefore).
    int pageCount() const;
    int currentPage() const;
    void goToPage(int pageNumber);
    void insertPageBreak();
    // Temporarily removes manual-break top-margin padding (used so HTML
    // export does not inherit huge margins); call applyPageBreakPadding()
    // to restore. No-op when no padding is applied.
    void stripPageBreakPadding();
    void applyPageBreakPadding();
    // Prints one sheet per computed page. QTextDocument::print() repaginates
    // in printer units, which disagrees with this editor's 96-DPI pixel
    // layout (verified: A4 document printed 3 sheets for 2 editor pages);
    // drawing each page's slice ourselves keeps print/PDF WYSIWYG. The
    // caller must set the printer page layout to the editor page size.
    void printDocument(QPrinter* printer);

    // Page background
    QColor pageBackground() const;
    void setPageBackground(const QColor& color);

    // Text direction
    void setTextDirection(Qt::LayoutDirection direction);

    // Paste variants. insertMarkdown parses the given Markdown (GitHub
    // dialect) into rich text at the cursor. insertMergedHtml inserts
    // the given HTML with font family, size, and text color taken from
    // the destination (Word-style merge formatting), preserving other
    // character formatting. Both return false when given empty input.
    bool insertMarkdown(const QString& markdown);
    bool insertMergedHtml(const QString& html);

    // Case
    void toUpperCase();
    void toLowerCase();
    void toTitleCase();
    void toSentenceCase();
    void toToggleCase();

    // Spell check
    void setSpellChecker(std::shared_ptr<SpellChecker> checker);
    SpellChecker* spellChecker() const;
    void setSpellCheckEnabled(bool enabled);

    void refreshStats();

    // File I/O
    bool loadFromFile(const QString& filename, QString* errorDetail = nullptr);
    bool saveToFile(
        const QString& filename, bool updateDocumentName = true, QString* errorDetail = nullptr);

signals:
    void modifiedChanged(bool changed);
    void cursorPositionUpdated();
    // Emitted when the cursor enters or leaves a table.
    // Emitted when the computed page count changes.
    void pageLayoutChanged(int pageCount);
    // Emitted when the zoom level changes and the on-screen page
    // geometry has been rescaled to match.
    void zoomChanged(qreal zoomLevel);
    void tableContextChanged(bool inTable);
    // Emitted when the cursor moves onto or off an image.
    void imageContextChanged(bool onImage);
    // Emitted when the cursor moves onto or off a shape.
    void shapeContextChanged(bool onShape);
    // Emitted when the cursor moves onto or off a chart.
    void chartContextChanged(bool onChart);
    void saved(const QString& fileName);

protected:
    void keyPressEvent(QKeyEvent* event) override;
    void paintEvent(QPaintEvent* event) override;
    void changeEvent(QEvent* event) override;

private:
    void updateStats();
    // Recompute page starts/count from layout and resize the widget to fit
    // all pages. Does not adjust manual-break padding.
    void updatePagination();
    // Recompute and apply top-margin padding that pushes each manual-break
    // block to the top of its sheet. Coalesced into one undo step; guarded
    // by m_applyingPadding so the resulting contentsChanged is ignored.
    void adjustManualBreakPadding();
    void applyPageSize();
    // On-screen page geometry: the logical page size/margins scaled by
    // the zoom level. m_pageSize and m_pageMargins stay logical so
    // print/export and saved documents are unaffected by zoom.
    qreal displayPageWidth() const;
    qreal displayPageHeight() const;
    QMarginsF displayPageMargins() const;
    void applyPageBackground();
    void ensureDefaultTextColor(const QColor& text);
    void connectDocumentSignals();
    void scheduleStatsUpdate();
    bool isLikelyBinary(const QByteArray& data) const;
    void restoreDocument(const QTextDocument* source);
    QVector<PageSection> effectiveSections() const;
    void ensureSections();
    int sectionIndexForBlockNumber(int blockNumber) const;
    PageSection sectionAtCursor() const;
    void updatePageFields();
    std::shared_ptr<QTextDocument> substitutedHeaderFooterDoc(
        const std::shared_ptr<QTextDocument>& src,
        int pageNumber,
        int totalPages,
        const QString& numberFormat) const;
    void drawHeaderFooterText(
        QPainter& painter, const PageGeometry& geo, int totalPages, qreal zoom) const;

    QString m_documentName;
    bool m_fileChanged = false;
    bool m_readOnlyFile = false;
    qreal m_zoomLevel = 1.0;
    qreal m_baseFontPointSize = 12.0;
    QFont m_baseFont;
    QMarginsF m_pageMargins {};
    // The logical page size, tracked independently of QTextDocument::pageSize():
    // QTextEdit in WidgetWidth wrap mode rewrites the document page size on
    // layout (width = viewport width, height = -1), so the document's value is
    // not a reliable source for pageWidth()/pageHeight() after editing.
    QSizeF m_pageSize {816, 1056};
    QColor m_pageBackground {Qt::white};
    // When true, the screen shows inverted page colors (dark background,
    // light text). Print output always uses white paper regardless of this
    // flag.
    bool m_darkMode = false;

    QTimer* m_statsTimer = nullptr;
    QTimer* m_paginationTimer = nullptr;
    // Pagination cache: block number of the first block on each page
    // (index 0 = page 1), total page count, and top-margin padding applied
    // to manual-break blocks (block number -> extra top margin), keyed by
    // block number and rebuilt on every adjust pass.
    QVector<int> m_pageStartBlocks;
    QVector<PageSection> m_sections;
    QVector<PageGeometry> m_pages;
    bool m_hasPageFields = false;
    bool m_updatingFields = false;
    int m_cachedPageCount = 1;
    QMap<int, qreal> m_breakPadding;
    bool m_applyingPadding = false;
    bool m_suppressPagePadding = false; // true while padding is stripped for export
    QMap<int, QImage> m_bgImageCache; // section index -> decoded page background
    bool m_applyingTextColor = false;

    std::shared_ptr<SpellChecker> m_spellChecker;
    SpellCheckHighlighter* m_spellHighlighter = nullptr;
    bool m_spellCheckEnabled = false;

    // Cached stats
    int m_lineCount = 0;
    int m_columnCount = 0;
    int m_wordCount = 0;
    int m_selectedLine = 0;
    int m_selectedColumn = 0;

    // Context state (tracked to avoid redundant signal emissions)
    bool m_inTable = false;
    bool m_onImage = false;
    bool m_onShape = false;
    bool m_onChart = false;
};
