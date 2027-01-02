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

#include <QAbstractTextDocumentLayout>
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
    // FixedPixelWidth at the page width (set in applyPageSize()): text wraps
    // to the printable page width regardless of viewport. QTextEdit still
    // rewrites document()->pageSize().height() to -1, so pagination is
    // computed from m_pageSize + layout heights in updatePagination().
    setLineWrapMode(QTextEdit::FixedPixelWidth);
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

    // Width is exactly one sheet; height grows with the page count (see
    // updatePagination()).
    setFixedWidth(qRound(pageSize.width()));

    // Apply the default page background (white) to the viewport so the sheet
    // looks like paper on the desk, even with a dark theme.
    setPageBackground(m_pageBackground);

    // Auto-detect dark theme from the application palette so pages invert
    // immediately when the app starts in a dark theme.
    setDarkMode(qApp->palette().color(QPalette::Window).lightness() < 128);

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

    // Reflow can move manual-break blocks off their sheet tops; re-adjust
    // padding after edits settle (not on every keystroke).
    m_paginationTimer = new QTimer(this);
    m_paginationTimer->setSingleShot(true);
    m_paginationTimer->setInterval(800);
    connect(m_paginationTimer, &QTimer::timeout, this, [this]() {
        adjustManualBreakPadding();
        updatePagination();
    });
    connect(document(), &QTextDocument::contentsChanged, this, [this]() {
        if (!m_applyingPadding && m_paginationTimer)
            m_paginationTimer->start();
    });

    connectDocumentSignals();
    applyPageSize();
    updateStats();
}

void DocumentEditor::paintEvent(QPaintEvent* event)
{
    QTextEdit::paintEvent(event);

    if (m_pages.isEmpty() && m_pageSize.height() <= 0)
        return;
    QPainter p(viewport());
    p.setRenderHint(QPainter::Antialiasing, false);
    p.setPen(m_darkMode ? QColor(80, 80, 80) : QColor(190, 190, 190));
    const QRect visible = event->rect();
    const int totalPages = m_pages.isEmpty() ? 1 : m_pages.last().pageNumber;
    if (m_pages.isEmpty())
    {
        const int pageH = qRound(displayPageHeight());
        if (pageH > 0)
        {
            const int firstPage = qMax(0, visible.top() / pageH);
            const int lastPage = qMin(m_cachedPageCount - 1, visible.bottom() / pageH);
            for (int page = firstPage; page <= lastPage; ++page)
                p.drawLine(0, page * pageH, width() - 1, page * pageH);
        }
    }
    else
    {
        // Gap bands between sheets (desk color) so pages read as separate
        // sheets even though the underlying layout flow is continuous.
        p.fillRect(0, 0, 0, 0, Qt::transparent);
        const QColor desk = m_darkMode ? QColor(18, 18, 20) : QColor(120, 120, 125);
        for (int i = 1; i < m_pages.size(); ++i)
        {
            const PageGeometry& prev = m_pages.at(i - 1);
            const PageGeometry& geo = m_pages.at(i);
            const int bandTop = qRound(prev.top + prev.size.height() * m_zoomLevel);
            const int bandBottom = qRound(geo.top);
            if (bandBottom > bandTop && bandBottom >= visible.top() && bandTop <= visible.bottom())
                p.fillRect(0, bandTop, width(), bandBottom - bandTop, desk);
        }
        for (const PageGeometry& geo : m_pages)
        {
            const int top = qRound(geo.top);
            const int h = qRound(geo.size.height() * m_zoomLevel);
            if (top + h < visible.top() || top > visible.bottom())
                continue;
            const int sheetW = qMin(width() - 1, qRound(geo.size.width() * m_zoomLevel) - 1);
            p.drawLine(0, top, sheetW, top);
            p.drawLine(0, top + h - 1, sheetW, top + h - 1);
            drawHeaderFooterText(p, geo, totalPages, m_zoomLevel);
        }
        // Per-section sheet backgrounds: repaint differing sheets (fill +
        // redraw their contents) since the base paint used the global
        // page color. Skipped in dark mode, which inverts all sheets.
        if (!m_darkMode)
        {
            const auto eff = effectiveSections();
            for (const PageGeometry& geo : m_pages)
            {
                if (geo.sectionIndex < 0 || geo.sectionIndex >= eff.size())
                    continue;
                const PageSection& sec = eff.at(geo.sectionIndex);
                const bool hasImage = !sec.backgroundImage.isEmpty();
                if (!hasImage && !sec.background.isValid())
                    continue;
                const int top = qRound(geo.top);
                const int h = qRound(geo.size.height() * m_zoomLevel);
                if (top + h < visible.top() || top > visible.bottom())
                    continue;
                const int sheetW = qRound(geo.size.width() * m_zoomLevel);
                const QRectF sheetRect(0, geo.top, sheetW, geo.size.height() * m_zoomLevel);
                p.save();
                if (hasImage)
                {
                    auto it = m_bgImageCache.constFind(geo.sectionIndex);
                    if (it == m_bgImageCache.constEnd())
                    {
                        QImage img = QImage::fromData(sec.backgroundImage);
                        m_bgImageCache.insert(geo.sectionIndex, img);
                        it = m_bgImageCache.constFind(geo.sectionIndex);
                    }
                    if (!it.value().isNull())
                        p.drawImage(sheetRect, it.value());
                    else if (sec.background.isValid())
                        p.fillRect(sheetRect, sec.background);
                }
                else if (sec.background != m_pageBackground)
                {
                    p.fillRect(sheetRect, sec.background);
                }
                else
                {
                    p.restore();
                    continue;
                }
                p.translate(0, -geo.top);
                document()->drawContents(&p,
                    QRectF(0,
                        geo.top,
                        geo.size.width() * m_zoomLevel,
                        geo.size.height() * m_zoomLevel));
                p.restore();
            }
        }
    }
    const QRect r = viewport()->rect();
    p.drawRect(r.adjusted(0, 0, -1, -1));
}

std::shared_ptr<QTextDocument> DocumentEditor::substitutedHeaderFooterDoc(
    const std::shared_ptr<QTextDocument>& src,
    int pageNumber,
    int totalPages,
    const QString& numberFormat) const
{
    if (!src)
        return nullptr;
    auto copy = std::make_shared<QTextDocument>();
    copy->setPageSize(src->pageSize());
    copy->setDocumentMargin(0);
    copyImageResourcesFromFrame(src->rootFrame(), src.get(), copy.get());
    QTextCursor cursor(copy.get());
    cursor.insertFragment(QTextDocumentFragment(src.get()));

    struct FieldRef
    {
        int position;
        int length;
        QString kind;
        QTextCharFormat fmt;
    };
    QVector<FieldRef> fields;
    for (QTextBlock b = copy->begin(); b.isValid(); b = b.next())
        for (auto it = b.begin(); !it.atEnd(); ++it)
        {
            const QTextFragment f = it.fragment();
            const QVariant v = f.charFormat().property(kPageFieldProperty);
            if (v.isValid())
                fields.append({f.position(), f.length(), v.toString(), f.charFormat()});
        }
    for (int i = fields.size() - 1; i >= 0; --i)
    {
        const FieldRef& fr = fields.at(i);
        QTextCharFormat fmt = fr.fmt;
        fmt.clearProperty(kPageFieldProperty);
        QTextCursor c(copy.get());
        c.setPosition(fr.position);
        c.setPosition(fr.position + fr.length, QTextCursor::KeepAnchor);
        c.insertText(formatPageNumber(
                         fr.kind == QLatin1String("PAGE") ? pageNumber : totalPages, numberFormat),
            fmt);
    }
    return copy;
}

void DocumentEditor::drawHeaderFooterText(
    QPainter& painter, const PageGeometry& geo, int totalPages, qreal zoom) const
{
    const auto eff = effectiveSections();
    if (geo.sectionIndex < 0 || geo.sectionIndex >= eff.size())
        return;
    const PageSection& sec = eff.at(geo.sectionIndex);
    const bool firstOfSection = geo.startBlock == sec.startBlock;
    const bool even = (geo.pageNumber % 2 == 0);

    auto pick = [&](bool header) -> std::shared_ptr<QTextDocument> {
        std::shared_ptr<QTextDocument> src = header ? sec.header : sec.footer;
        if (sec.titlePage && firstOfSection)
        {
            auto f = header ? sec.firstHeader : sec.firstFooter;
            if (f)
                src = f;
        }
        else if (even)
        {
            auto e = header ? sec.evenHeader : sec.evenFooter;
            if (e)
                src = e;
        }
        return src;
    };

    const qreal textW = (geo.size.width() - geo.margins.left() - geo.margins.right()) * zoom;
    if (textW <= 0)
        return;
    auto drawOne = [&](bool header) {
        auto copy = substitutedHeaderFooterDoc(
            pick(header), geo.pageNumber, totalPages, sec.pageNumberFormat);
        if (!copy)
            return;
        const qreal bandH = (header ? geo.margins.top() : geo.margins.bottom()) * zoom;
        if (bandH <= 2)
            return;
        copy->setPageSize(QSizeF(textW, bandH));
        const qreal x = geo.margins.left() * zoom;
        const qreal y = header ? geo.top : geo.top + geo.size.height() * zoom - bandH;
        painter.save();
        painter.translate(x, y);
        const QRectF clip(0, 0, textW, bandH);
        painter.setClipRect(clip);
        copy->drawContents(&painter, clip);
        painter.restore();
    };
    drawOne(true);
    drawOne(false);
}

void DocumentEditor::updatePageFields()
{
    if (m_updatingFields || !m_hasPageFields || m_pages.isEmpty())
        return;
    QTextDocument* doc = document();
    struct FieldRef
    {
        int position;
        int length;
        int blockNumber;
        QString kind;
        QString text;
        QTextCharFormat fmt;
    };
    QVector<FieldRef> fields;
    for (QTextBlock b = doc->begin(); b.isValid(); b = b.next())
        for (auto it = b.begin(); !it.atEnd(); ++it)
        {
            const QTextFragment f = it.fragment();
            const QVariant v = f.charFormat().property(kPageFieldProperty);
            if (v.isValid())
                fields.append({f.position(),
                    f.length(),
                    b.blockNumber(),
                    v.toString(),
                    f.text(),
                    f.charFormat()});
        }
    if (fields.isEmpty())
    {
        m_hasPageFields = false;
        return;
    }
    const int totalPages = m_pages.last().pageNumber;
    const auto eff = effectiveSections();
    m_updatingFields = true;
    for (int i = fields.size() - 1; i >= 0; --i)
    {
        const FieldRef& fr = fields.at(i);
        int pageIdx = 0;
        for (int p = 0; p < m_pageStartBlocks.size(); ++p)
        {
            if (m_pageStartBlocks.at(p) <= fr.blockNumber)
                pageIdx = p;
            else
                break;
        }
        const PageGeometry& geo = m_pages.at(qMin(pageIdx, m_pages.size() - 1));
        const QString fmtStr = (geo.sectionIndex >= 0 && geo.sectionIndex < eff.size())
            ? eff.at(geo.sectionIndex).pageNumberFormat
            : QString {};
        const QString replacement = formatPageNumber(
            fr.kind == QLatin1String("PAGE") ? geo.pageNumber : totalPages, fmtStr);
        if (replacement == fr.text)
            continue;
        QTextCharFormat fmt = fr.fmt;
        QTextCursor c(doc);
        c.setPosition(fr.position);
        c.setPosition(fr.position + fr.length, QTextCursor::KeepAnchor);
        c.insertText(replacement, fmt);
    }
    m_updatingFields = false;
}

void DocumentEditor::changeEvent(QEvent* event)
{
    QWidget::changeEvent(event);
    if (event->type() == QEvent::PaletteChange || event->type() == QEvent::ApplicationPaletteChange)
    {
        // Auto-detect dark theme from the application palette's window color.
        bool dark = qApp->palette().color(QPalette::Window).lightness() < 128;
        setDarkMode(dark);
    }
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
        if (!m_applyingTextColor)
        {
            m_applyingTextColor = true;
            ensureDefaultTextColor(m_darkMode ? QColor(230, 230, 230) : Qt::black);
            m_applyingTextColor = false;
        }
    });

    connect(this, &QTextEdit::cursorPositionChanged, this, [this]() {
        scheduleStatsUpdate();
        emit cursorPositionUpdated();

        // Contextual tab detection: table / shape / chart / image under the cursor.
        QTextCursor cursor = textCursor();

        // Table context follows the cursor even with a text selection, so
        // selecting text inside a table keeps the Table tab available.
        const bool inTable = (cursor.currentTable() != nullptr);
        if (inTable != m_inTable)
        {
            m_inTable = inTable;
            emit tableContextChanged(inTable);
        }

        if (!cursor.hasSelection())
        {
            const QTextCharFormat fmt = cursor.charFormat();
            const bool isImage = fmt.isImageFormat();
            const QVariant userProp = fmt.property(QTextFormat::UserProperty);
            const QString userPropStr = userProp.isValid() ? userProp.toString() : QString();
            const QString imageName = isImage ? fmt.toImageFormat().name() : QString();

            // Shapes are tagged via UserProperty when inserted (see
            // InsertService). Charts carry a "chart_<uuid>" resource name
            // and a chart-type UserProperty ("Pie Chart", ...); regular
            // images carry neither. All require an actual image format.
            const bool onShape = isImage && (userPropStr == QStringLiteral("shape"));
            const bool onChart = isImage && !onShape &&
                (imageName.startsWith(QStringLiteral("chart_")) ||
                    userPropStr.endsWith(QStringLiteral("Chart")));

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
            // A text selection clears image/shape/chart context (the cursor
            // is no longer "on" a single object), but not table context.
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

QVector<PageSection> DocumentEditor::effectiveSections() const
{
    if (!m_sections.isEmpty())
        return m_sections;
    PageSection single;
    single.pageSize = m_pageSize;
    single.margins = m_pageMargins;
    return {single};
}

void DocumentEditor::ensureSections()
{
    if (m_sections.isEmpty())
        m_sections = effectiveSections();
}

int DocumentEditor::sectionIndexForBlockNumber(int blockNumber) const
{
    return sectionIndexForBlock(effectiveSections(), blockNumber);
}

PageSection DocumentEditor::sectionAtCursor() const
{
    if (m_sections.isEmpty())
    {
        PageSection single;
        single.pageSize = m_pageSize;
        single.margins = m_pageMargins;
        return single;
    }
    return m_sections.at(sectionIndexForBlock(m_sections, textCursor().block().blockNumber()));
}

int DocumentEditor::sectionIndexAtCursor() const
{
    return sectionIndexForBlockNumber(textCursor().block().blockNumber());
}

QVector<PageSection> DocumentEditor::sections() const
{
    return effectiveSections();
}

void DocumentEditor::setSections(const QVector<PageSection>& sections)
{
    m_sections = sections;
    m_bgImageCache.clear();
    if (!m_sections.isEmpty())
    {
        m_pageSize = m_sections.first().pageSize;
        m_pageMargins = m_sections.first().margins;
        if (m_sections.first().background.isValid())
            m_pageBackground = m_sections.first().background;
    }
    applyPageSize();
    if (!m_sections.isEmpty() && m_sections.first().background.isValid())
        applyPageBackground();
}

QMarginsF DocumentEditor::pageMargins() const
{
    if (m_sections.size() > 1)
        return sectionAtCursor().margins;
    return m_pageMargins;
}

void DocumentEditor::setPageMargins(const QMarginsF& margins)
{
    ensureSections();
    const int idx = sectionIndexAtCursor();
    m_sections[idx].margins = margins;
    if (idx == 0)
        m_pageMargins = margins;
    // Root-frame margins live in on-screen layout coordinates, so they
    // are written scaled by zoom; m_pageMargins remains the logical
    // source of truth for print/export.
    const QMarginsF scaled = displayPageMargins();
    QTextFrameFormat frameFmt = document()->rootFrame()->frameFormat();
    frameFmt.setLeftMargin(scaled.left());
    frameFmt.setRightMargin(scaled.right());
    frameFmt.setTopMargin(scaled.top());
    frameFmt.setBottomMargin(scaled.bottom());
    document()->rootFrame()->setFrameFormat(frameFmt);
    adjustManualBreakPadding();
    updatePagination();
}

qreal DocumentEditor::pageWidth() const
{
    if (m_sections.size() > 1)
        return sectionAtCursor().pageSize.width();
    return m_pageSize.width();
}

void DocumentEditor::setPageWidth(qreal width)
{
    ensureSections();
    const int idx = sectionIndexAtCursor();
    m_sections[idx].pageSize.setWidth(width);
    if (idx == 0)
        m_pageSize.setWidth(width);
    applyPageSize();
}

qreal DocumentEditor::pageHeight() const
{
    if (m_sections.size() > 1)
        return sectionAtCursor().pageSize.height();
    return m_pageSize.height();
}

void DocumentEditor::setPageHeight(qreal height)
{
    ensureSections();
    const int idx = sectionIndexAtCursor();
    m_sections[idx].pageSize.setHeight(height);
    if (idx == 0)
        m_pageSize.setHeight(height);
    applyPageSize();
}

bool DocumentEditor::isDarkMode() const
{
    return m_darkMode;
}

void DocumentEditor::setDarkMode(bool dark)
{
    if (m_darkMode == dark)
        return;
    m_darkMode = dark;
    applyPageBackground();
    update();
}

qreal DocumentEditor::displayPageWidth() const
{
    return m_pageSize.width() * m_zoomLevel;
}

qreal DocumentEditor::displayPageHeight() const
{
    return m_pageSize.height() * m_zoomLevel;
}

QMarginsF DocumentEditor::displayPageMargins() const
{
    return QMarginsF(m_pageMargins.left() * m_zoomLevel,
        m_pageMargins.top() * m_zoomLevel,
        m_pageMargins.right() * m_zoomLevel,
        m_pageMargins.bottom() * m_zoomLevel);
}

void DocumentEditor::applyPageSize()
{
    if (m_pageSize.width() <= 0 || m_pageSize.height() <= 0)
        return;
    // Keep the document's own page size logical: converters read it when
    // saving, and zoom must not change the saved/print page size. Only
    // the on-screen geometry (wrap width, widget width, root margins)
    // is scaled by zoom.
    document()->setPageSize(m_pageSize);
    const QMarginsF scaledMargins = displayPageMargins();
    QTextFrameFormat frameFmt = document()->rootFrame()->frameFormat();
    // Only rewrite the frame format when the scaled margins actually
    // differ: setting it emits textChanged, which would mark a freshly
    // constructed (or loaded) document as modified.
    const auto differs = [](qreal a, qreal b) {
        return qAbs(a - b) > 1e-9;
    };
    if (differs(frameFmt.leftMargin(), scaledMargins.left()) ||
        differs(frameFmt.rightMargin(), scaledMargins.right()) ||
        differs(frameFmt.topMargin(), scaledMargins.top()) ||
        differs(frameFmt.bottomMargin(), scaledMargins.bottom()))
    {
        frameFmt.setLeftMargin(scaledMargins.left());
        frameFmt.setRightMargin(scaledMargins.right());
        frameFmt.setTopMargin(scaledMargins.top());
        frameFmt.setBottomMargin(scaledMargins.bottom());
        document()->rootFrame()->setFrameFormat(frameFmt);
    }
    setLineWrapMode(QTextEdit::FixedPixelWidth);
    // QTextDocument has a single wrap width: use the widest section so no
    // section's text is wrapped narrower than its page allows. Per-section
    // sheet geometry still drives pagination/paint/print below.
    qreal wrapW = displayPageWidth();
    for (const PageSection& sec : effectiveSections())
        wrapW = qMax(wrapW, sec.pageSize.width() * m_zoomLevel);
    setLineWrapColumnOrWidth(qRound(wrapW));
    setFixedWidth(qRound(wrapW));
    updatePagination();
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

    // Rescale the on-screen page geometry (wrap width, widget size,
    // root margins, pagination, sheet rules) to the new zoom so the
    // pages grow/shrink with the text instead of staying at the
    // logical size. Manual-break padding is re-derived in the new
    // layout coordinates (stripPageBreakPadding inside subtracts the
    // padding recorded at the previous zoom).
    applyPageSize();
    adjustManualBreakPadding();
    updatePagination();
    viewport()->update();
    emit zoomChanged(m_zoomLevel);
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
    updatePagination();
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
// Table formatting (contextual tab)
// ============================================================

void DocumentEditor::setTableBorders(bool enabled)
{
    QTextCursor cursor = textCursor();
    QTextTable* table = cursor.currentTable();
    if (!table)
        return;

    QTextTableFormat fmt = table->format();
    if (enabled)
    {
        fmt.setBorderStyle(QTextFrameFormat::BorderStyle_Solid);
        fmt.setBorderBrush(Qt::black);
        fmt.setBorder(1);
    }
    else
    {
        fmt.setBorderStyle(QTextFrameFormat::BorderStyle_None);
        fmt.setBorder(0);
    }
    table->setFormat(fmt);
}

void DocumentEditor::setTableShading(const QColor& color)
{
    QTextCursor cursor = textCursor();
    QTextTable* table = cursor.currentTable();
    if (!table || !color.isValid())
        return;

    // Apply shading to every cell in the table.
    const int rows = table->rows();
    const int cols = table->columns();
    cursor.beginEditBlock();
    for (int r = 0; r < rows; ++r)
    {
        for (int c = 0; c < cols; ++c)
        {
            QTextTableCell cell = table->cellAt(r, c);
            QTextBlockFormat bf = cell.firstCursorPosition().blockFormat();
            bf.setBackground(color);
            cell.firstCursorPosition().mergeBlockFormat(bf);
        }
    }
    cursor.endEditBlock();
}

void DocumentEditor::setTableAlignment(Qt::Alignment alignment)
{
    QTextCursor cursor = textCursor();
    QTextTable* table = cursor.currentTable();
    if (!table)
        return;

    QTextTableFormat fmt = table->format();
    if (alignment & Qt::AlignHCenter)
        fmt.setAlignment(Qt::AlignCenter);
    else if (alignment & Qt::AlignRight)
        fmt.setAlignment(Qt::AlignRight);
    else if (alignment & Qt::AlignJustify)
        fmt.setAlignment(Qt::AlignJustify);
    else
        fmt.setAlignment(Qt::AlignLeft);
    table->setFormat(fmt);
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

void DocumentEditor::setObjectSize(qreal width, qreal height)
{
    QTextCursor cursor = textCursor();
    if (!cursor.charFormat().isImageFormat())
        return;
    QTextImageFormat fmt = cursor.charFormat().toImageFormat();
    // A negative value means "leave unchanged" so a single spinbox can update
    // just width or just height.
    if (width >= 0)
        fmt.setWidth(width);
    if (height >= 0)
        fmt.setHeight(height);
    cursor.mergeCharFormat(fmt);
}

void DocumentEditor::setShapeFill(const QColor& color)
{
    QTextCursor cursor = textCursor();
    if (!cursor.charFormat().isImageFormat())
        return;
    const QString userProp = cursor.charFormat().property(QTextFormat::UserProperty).toString();
    if (userProp != QStringLiteral("shape"))
        return;
    QTextImageFormat fmt = cursor.charFormat().toImageFormat();
    fmt.setBackground(color);
    cursor.mergeCharFormat(fmt);
}

void DocumentEditor::setShapeOutline(const QColor& color)
{
    QTextCursor cursor = textCursor();
    if (!cursor.charFormat().isImageFormat())
        return;
    const QString userProp = cursor.charFormat().property(QTextFormat::UserProperty).toString();
    if (userProp != QStringLiteral("shape"))
        return;
    QTextImageFormat fmt = cursor.charFormat().toImageFormat();
    // QTextImageFormat has no dedicated outline; store the outline color as
    // a named property so rendering code (or future export) can read it.
    fmt.setProperty(QTextFormat::UserProperty + 1, color.name());
    cursor.mergeCharFormat(fmt);
}

void DocumentEditor::setChartType(const QString& chartType)
{
    QTextCursor cursor = textCursor();
    if (!cursor.charFormat().isImageFormat())
        return;
    const QTextImageFormat fmt = cursor.charFormat().toImageFormat();
    const QString name = fmt.name();
    if (!name.startsWith(QStringLiteral("chart_")))
        return;
    QTextImageFormat newFmt = fmt;
    newFmt.setProperty(QTextFormat::UserProperty, chartType);
    cursor.mergeCharFormat(newFmt);
}

bool DocumentEditor::inTable() const
{
    return m_inTable;
}

bool DocumentEditor::onImage() const
{
    return m_onImage;
}

bool DocumentEditor::onShape() const
{
    return m_onShape;
}

bool DocumentEditor::onChart() const
{
    return m_onChart;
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
// Paragraph styles
// ============================================================

// Builds the character and block format for the named paragraph style. These
// definitions mirror StyleGallery::styleDefs(); keep them in sync when styles
// are added or changed.
static void styleFormats(
    const QString& styleName, QTextCharFormat& charFmt, QTextBlockFormat& blockFmt)
{
    const auto pointSizePx = [](qreal points) {
        return qRound(points * 96.0 / 72.0);
    };

    blockFmt.setAlignment(Qt::AlignLeft | Qt::AlignAbsolute);
    blockFmt.setLeftMargin(0);
    blockFmt.setRightMargin(0);
    blockFmt.setTopMargin(0);
    blockFmt.setBottomMargin(pointSizePx(8));

    if (styleName == QLatin1String("Normal"))
    {
        charFmt.setFont(QFont(QLatin1String("Calibri"), 11));
        charFmt.setFontWeight(QFont::Normal);
        charFmt.setFontItalic(false);
        charFmt.setForeground(Qt::black);
    }
    else if (styleName == QLatin1String("No Spacing"))
    {
        charFmt.setFont(QFont(QLatin1String("Calibri"), 11));
        charFmt.setFontWeight(QFont::Normal);
        charFmt.setFontItalic(false);
        charFmt.setForeground(Qt::black);
        blockFmt.setBottomMargin(0);
    }
    else if (styleName == QLatin1String("Heading 1"))
    {
        charFmt.setFont(QFont(QLatin1String("Calibri Light"), 16));
        charFmt.setFontWeight(QFont::Bold);
        charFmt.setFontItalic(false);
        charFmt.setForeground(QColor(0x1F, 0x49, 0x7D));
        blockFmt.setBottomMargin(pointSizePx(0));
    }
    else if (styleName == QLatin1String("Heading 2"))
    {
        charFmt.setFont(QFont(QLatin1String("Calibri Light"), 13));
        charFmt.setFontWeight(QFont::Bold);
        charFmt.setFontItalic(false);
        charFmt.setForeground(QColor(0x1F, 0x49, 0x7D));
        blockFmt.setBottomMargin(pointSizePx(0));
    }
    else if (styleName == QLatin1String("Heading 3"))
    {
        charFmt.setFont(QFont(QLatin1String("Calibri Light"), 12));
        charFmt.setFontWeight(QFont::Bold);
        charFmt.setFontItalic(false);
        charFmt.setForeground(Qt::black);
        blockFmt.setBottomMargin(pointSizePx(0));
    }
    else if (styleName == QLatin1String("Title"))
    {
        charFmt.setFont(QFont(QLatin1String("Calibri Light"), 26));
        charFmt.setFontWeight(QFont::Bold);
        charFmt.setFontItalic(false);
        charFmt.setForeground(QColor(0x1F, 0x49, 0x7D));
        blockFmt.setBottomMargin(pointSizePx(0));
    }
    else if (styleName == QLatin1String("Subtitle"))
    {
        charFmt.setFont(QFont(QLatin1String("Calibri Light"), 14));
        charFmt.setFontWeight(QFont::Normal);
        charFmt.setFontItalic(false);
        charFmt.setForeground(QColor(0x5B, 0x9B, 0xD5));
        blockFmt.setBottomMargin(pointSizePx(0));
    }
    else if (styleName == QLatin1String("Strong"))
    {
        charFmt.setFont(QFont(QLatin1String("Calibri"), 11));
        charFmt.setFontWeight(QFont::Bold);
        charFmt.setFontItalic(false);
        charFmt.setForeground(Qt::black);
    }
    else if (styleName == QLatin1String("Emphasis"))
    {
        charFmt.setFont(QFont(QLatin1String("Calibri"), 11));
        charFmt.setFontWeight(QFont::Normal);
        charFmt.setFontItalic(true);
        charFmt.setForeground(Qt::black);
    }
    else if (styleName == QLatin1String("Subtle Emphasis"))
    {
        charFmt.setFont(QFont(QLatin1String("Calibri"), 11));
        charFmt.setFontWeight(QFont::Normal);
        charFmt.setFontItalic(false);
        charFmt.setForeground(QColor(0x59, 0x59, 0x59));
    }
    else if (styleName == QLatin1String("Intense Emphasis"))
    {
        charFmt.setFont(QFont(QLatin1String("Calibri"), 11));
        charFmt.setFontWeight(QFont::Bold);
        charFmt.setFontItalic(true);
        charFmt.setForeground(QColor(0x59, 0x59, 0x59));
    }
    else if (styleName == QLatin1String("Quote"))
    {
        charFmt.setFont(QFont(QLatin1String("Calibri"), 11));
        charFmt.setFontWeight(QFont::Normal);
        charFmt.setFontItalic(false);
        charFmt.setForeground(QColor(0x40, 0x40, 0x40));
        blockFmt.setLeftMargin(pointSizePx(36)); // 0.5 inch
        blockFmt.setBottomMargin(pointSizePx(8));
    }
    else if (styleName == QLatin1String("Intense Quote"))
    {
        charFmt.setFont(QFont(QLatin1String("Calibri"), 11));
        charFmt.setFontWeight(QFont::Bold);
        charFmt.setFontItalic(true);
        charFmt.setForeground(QColor(0x40, 0x40, 0x40));
        blockFmt.setLeftMargin(pointSizePx(36));
        blockFmt.setBottomMargin(pointSizePx(8));
    }
    else
    {
        // Unknown style: leave default formats (no-op formatting).
        return;
    }

    charFmt.setVerticalAlignment(QTextCharFormat::AlignNormal);
}

void DocumentEditor::applyParagraphStyle(const QString& styleName)
{
    QTextCursor cursor = textCursor();
    cursor.beginEditBlock();

    QTextCharFormat charFmt;
    QTextBlockFormat blockFmt;
    styleFormats(styleName, charFmt, blockFmt);

    if (!cursor.hasSelection())
        cursor.select(QTextCursor::WordUnderCursor);

    // Character format applies to the selected text (or current word). Block
    // format applies to the current paragraph, consistent with
    // setParagraphAlignment().
    cursor.mergeCharFormat(charFmt);
    cursor.mergeBlockFormat(blockFmt);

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
    ensureSections();
    const int idx = sectionIndexAtCursor();
    QSizeF& sz = m_sections[idx].pageSize;
    const qreal temp = sz.width();
    sz.setWidth(sz.height());
    sz.setHeight(temp);
    if (idx == 0)
        m_pageSize = sz;
    applyPageSize();
}

// ============================================================
// Multipage pagination
// ============================================================
//
// Pages are computed, not stored: walk root-level units (blocks and tables)
// accumulating layout heights. A unit starts a new page when it carries
// PageBreak_AlwaysBefore, or when it would overflow the current page's
// usable area (page height minus root-frame top/bottom margins) and is not
// the first unit on the page. A single unit taller than a page straddles
// the boundary (print/PDF still paginate it exactly); the next unit then
// starts on the page containing the overflow end.

int DocumentEditor::pageCount() const
{
    return qMax(1, m_cachedPageCount);
}

int DocumentEditor::currentPage() const
{
    if (m_pageStartBlocks.isEmpty())
        return 1;
    const int blockNumber = textCursor().block().blockNumber();
    int page = 1;
    for (int i = 0; i < m_pageStartBlocks.size(); ++i)
    {
        if (m_pageStartBlocks.at(i) <= blockNumber)
            page = i + 1;
        else
            break;
    }
    return page;
}

void DocumentEditor::goToPage(int pageNumber)
{
    updatePagination();
    const int page = qBound(1, pageNumber, pageCount());
    if (page - 1 >= m_pageStartBlocks.size())
        return;
    const QTextBlock block = document()->findBlockByNumber(m_pageStartBlocks.at(page - 1));
    if (!block.isValid())
        return;
    QTextCursor cursor(block);
    setTextCursor(cursor);
    ensureCursorVisible();
}

void DocumentEditor::insertPageBreak()
{
    if (isReadOnly())
        return;
    QTextCursor cursor = textCursor();
    if (cursor.currentTable())
        return;
    cursor.beginEditBlock();
    cursor.insertBlock();
    QTextBlockFormat fmt = cursor.blockFormat();
    fmt.setPageBreakPolicy(QTextFormat::PageBreak_AlwaysBefore);
    cursor.setBlockFormat(fmt);
    cursor.endEditBlock();
    setTextCursor(cursor);
    adjustManualBreakPadding();
    updatePagination();
}

void DocumentEditor::updatePagination()
{
    QTextDocument* doc = document();
    if (!doc || m_pageSize.height() <= 0)
        return;

    auto* layout = doc->documentLayout();
    if (!layout)
        return;

    if (!m_suppressPagePadding)
    {
        // Padded pagination (the normal on-screen/print path): every
        // page-start block is padded to the top of its sheet (with a gap
        // between sheets), so pages read as separate sheets. Natural unit
        // heights are recovered arithmetically from recorded padding, so
        // an unchanged result leaves the document untouched (no
        // contentsChanged loop via the pagination timer).
        const auto eff = effectiveSections();
        const qreal gap = 16 * m_zoomLevel;
        auto dispH = [&](int si) {
            return eff.at(si).pageSize.height() * m_zoomLevel;
        };
        auto mTop = [&](int si) {
            return eff.at(si).margins.top() * m_zoomLevel;
        };

        struct PUnit
        {
            int block;
            qreal height; // natural (padding subtracted)
            bool manual;
            bool isFrame;
        };
        QVector<PUnit> punits;
        {
            bool prevFlagged = false;
            for (QTextFrame::iterator it = doc->rootFrame()->begin(); !it.atEnd(); ++it)
            {
                if (QTextFrame* child = it.currentFrame())
                {
                    const qreal h = layout->frameBoundingRect(child).height() +
                        child->frameFormat().topMargin() + child->frameFormat().bottomMargin();
                    const QTextBlock first = child->firstCursorPosition().block();
                    if (first.isValid())
                        punits.append({first.blockNumber(), h, false, true});
                    prevFlagged = false;
                }
                else
                {
                    const QTextBlock block = it.currentBlock();
                    if (!block.isValid())
                        continue;
                    const QTextBlockFormat bf = block.blockFormat();
                    qreal h = bf.topMargin() + layout->blockBoundingRect(block).height() +
                        bf.bottomMargin() - m_breakPadding.value(block.blockNumber(), 0);
                    const bool flagged = bf.pageBreakPolicy() & QTextFormat::PageBreak_AlwaysBefore;
                    punits.append({block.blockNumber(), h, flagged && !prevFlagged, false});
                    prevFlagged = flagged;
                }
            }
        }
        if (punits.isEmpty())
            punits.append({0, 0, false, false});

        QVector<PageGeometry> pages;
        QVector<int> starts;
        QSet<int> countedSections;
        int nextLogical = 1;
        auto appendPage = [&](int secIdx, int firstBlock, bool blank) {
            PageGeometry g;
            g.size = eff.at(secIdx).pageSize;
            g.margins = eff.at(secIdx).margins;
            g.top = pages.isEmpty() ? 0 : pages.last().top + dispH(pages.last().sectionIndex) + gap;
            g.startBlock = firstBlock;
            g.sectionIndex = secIdx;
            g.blank = blank;
            if (!blank && !countedSections.contains(secIdx) && eff.at(secIdx).pageNumberStart > 0)
                nextLogical = eff.at(secIdx).pageNumberStart;
            countedSections.insert(secIdx);
            g.pageNumber = nextLogical++;
            pages.append(g);
            starts.append(firstBlock);
        };
        auto contentBottom = [&](int pi) {
            return pages.at(pi).top + dispH(pages.at(pi).sectionIndex) -
                pages.at(pi).margins.bottom() * m_zoomLevel;
        };

        QMap<int, qreal> targets;
        int pendingSec = sectionIndexForBlock(eff, punits.first().block);
        appendPage(pendingSec, punits.first().block, false);
        int curSec = pendingSec;
        qreal y = mTop(curSec);
        for (int i = 0; i < punits.size(); ++i)
        {
            const PUnit& u = punits.at(i);
            if (i > 0)
            {
                const int uSec = sectionIndexForBlock(eff, u.block);
                bool sectionBreak = false;
                bool parity = false;
                if (uSec != curSec && uSec != pendingSec)
                {
                    if (eff.at(uSec).breakType == PageSection::BreakType::Continuous)
                        pendingSec = uSec;
                    else
                    {
                        sectionBreak = true;
                        parity = true;
                    }
                }
                const bool overflow = y + u.height > contentBottom(pages.size() - 1);
                if (u.manual || overflow || sectionBreak)
                {
                    const int targetSec =
                        sectionBreak ? uSec : (uSec != curSec ? uSec : pendingSec);
                    if (parity)
                    {
                        const auto bt = eff.at(uSec).breakType;
                        const int physNext = pages.size() + 1;
                        if ((bt == PageSection::BreakType::EvenPage && physNext % 2 == 1) ||
                            (bt == PageSection::BreakType::OddPage && physNext % 2 == 0))
                            appendPage(targetSec, u.block, true);
                    }
                    appendPage(targetSec, u.block, false);
                    curSec = targetSec;
                    pendingSec = curSec;
                    if (!u.isFrame)
                    {
                        const qreal extra = (pages.last().top + mTop(targetSec)) - y;
                        if (extra > 0.5)
                        {
                            targets.insert(u.block, extra);
                            y += extra;
                        }
                    }
                    while (y > contentBottom(pages.size() - 1))
                    {
                        appendPage(pendingSec, u.block, false);
                        curSec = pendingSec;
                    }
                }
                else
                {
                    while (y > contentBottom(pages.size() - 1))
                    {
                        const int tsec = (uSec != curSec ? uSec : pendingSec);
                        appendPage(tsec, u.block, false);
                        curSec = tsec;
                        pendingSec = tsec;
                    }
                }
            }
            y += u.height;
        }

        if (targets != m_breakPadding)
        {
            m_applyingPadding = true;
            QTextCursor editCursor(doc);
            editCursor.beginEditBlock();
            for (auto it = m_breakPadding.constBegin(); it != m_breakPadding.constEnd(); ++it)
            {
                const QTextBlock block = doc->findBlockByNumber(it.key());
                if (!block.isValid())
                    continue;
                QTextBlockFormat fmt = block.blockFormat();
                fmt.setTopMargin(qMax<qreal>(0, fmt.topMargin() - it.value()));
                QTextCursor c(block);
                c.setBlockFormat(fmt);
            }
            for (auto it = targets.constBegin(); it != targets.constEnd(); ++it)
            {
                const QTextBlock block = doc->findBlockByNumber(it.key());
                if (!block.isValid())
                    continue;
                QTextBlockFormat fmt = block.blockFormat();
                fmt.setTopMargin(fmt.topMargin() + it.value());
                QTextCursor c(block);
                c.setBlockFormat(fmt);
            }
            editCursor.endEditBlock();
            m_applyingPadding = false;
            m_breakPadding = targets;
        }

        m_pages = pages;
        m_pageStartBlocks = starts;
        const int newCount = qMax(1, static_cast<int>(pages.size()));
        const bool countChanged = newCount != m_cachedPageCount;
        m_cachedPageCount = newCount;
        const qreal contentBottomPx =
            qMax(doc->size().height(), pages.last().top + dispH(pages.last().sectionIndex));
        const int totalHeight = qRound(contentBottomPx);
        if (height() != totalHeight)
            setFixedHeight(totalHeight);
        if (countChanged)
        {
            emit pageLayoutChanged(m_cachedPageCount);
            emit cursorPositionUpdated();
        }
        updatePageFields();
        return;
    }

    // Collect root-level units (blocks and tables) with layout heights.
    struct Unit
    {
        int block;
        qreal height;
        bool manual;
    };
    QVector<Unit> units;
    {
        bool prevFlagged = false;
        for (QTextFrame::iterator it = doc->rootFrame()->begin(); !it.atEnd(); ++it)
        {
            if (QTextFrame* child = it.currentFrame())
            {
                const qreal h = layout->frameBoundingRect(child).height() +
                    child->frameFormat().topMargin() + child->frameFormat().bottomMargin();
                const QTextBlock first = child->firstCursorPosition().block();
                if (first.isValid())
                    units.append({first.blockNumber(), h, false});
                prevFlagged = false;
            }
            else
            {
                const QTextBlock block = it.currentBlock();
                if (!block.isValid())
                    continue;
                const QTextBlockFormat bf = block.blockFormat();
                const qreal h =
                    bf.topMargin() + layout->blockBoundingRect(block).height() + bf.bottomMargin();
                const bool flagged = bf.pageBreakPolicy() & QTextFormat::PageBreak_AlwaysBefore;
                units.append({block.blockNumber(), h, flagged && !prevFlagged});
                prevFlagged = flagged;
            }
        }
    }
    if (units.isEmpty())
        units.append({0, 0, false});

    const auto eff = effectiveSections();
    const auto dispH = [&](int si) {
        return eff.at(si).pageSize.height() * m_zoomLevel;
    };

    QVector<PageGeometry> pages;
    QVector<int> starts;
    QSet<int> countedSections;
    int nextLogical = 1;
    auto appendPage = [&](int secIdx, int firstBlock, bool blank) {
        PageGeometry g;
        g.size = eff.at(secIdx).pageSize;
        g.margins = eff.at(secIdx).margins;
        g.top = pages.isEmpty()
            ? 0
            : pages.last().top + dispH(pages.last().sectionIndex) + 16 * m_zoomLevel;
        g.startBlock = firstBlock;
        g.sectionIndex = secIdx;
        g.blank = blank;
        if (!blank && !countedSections.contains(secIdx) && eff.at(secIdx).pageNumberStart > 0)
            nextLogical = eff.at(secIdx).pageNumberStart;
        countedSections.insert(secIdx);
        g.pageNumber = nextLogical++;
        pages.append(g);
        starts.append(firstBlock);
    };
    auto contentTop = [&](int pi) {
        return pages.at(pi).top + pages.at(pi).margins.top() * m_zoomLevel;
    };
    auto contentBottom = [&](int pi) {
        const PageGeometry& g = pages.at(pi);
        return g.top + dispH(g.sectionIndex) - g.margins.bottom() * m_zoomLevel;
    };

    int pendingSec = sectionIndexForBlock(eff, units.first().block);
    appendPage(pendingSec, units.first().block, false);
    int curSec = pendingSec;
    qreal y = contentTop(0);

    for (int i = 0; i < units.size(); ++i)
    {
        const Unit& u = units.at(i);
        if (i > 0)
        {
            const int uSec = sectionIndexForBlock(eff, u.block);
            bool sectionBreak = false;
            bool parity = false;
            if (uSec != curSec && uSec != pendingSec)
            {
                if (eff.at(uSec).breakType == PageSection::BreakType::Continuous)
                {
                    pendingSec = uSec;
                }
                else
                {
                    sectionBreak = true;
                    parity = true;
                }
            }
            const bool overflow = y + u.height > contentBottom(pages.size() - 1);
            if (u.manual || overflow || sectionBreak)
            {
                const int targetSec = sectionBreak ? uSec : (uSec != curSec ? uSec : pendingSec);
                appendPage(targetSec, u.block, false);
                if (parity)
                {
                    const auto bt = eff.at(uSec).breakType;
                    const int phys = pages.size();
                    if ((bt == PageSection::BreakType::EvenPage && phys % 2 == 1) ||
                        (bt == PageSection::BreakType::OddPage && phys % 2 == 0))
                        appendPage(targetSec, u.block, true);
                }
                curSec = pages.last().sectionIndex;
                pendingSec = curSec;
                // Y is NOT reset to the new page's top: layout positions are
                // continuous across sheets (sheet rules overlay the flow),
                // matching the historical pagination this generalizes. The
                // slack on the previous page therefore carries over instead
                // of being wasted, which keeps zoom-invariant page counts.
                while (y > contentBottom(pages.size() - 1))
                {
                    appendPage(pendingSec, u.block, false);
                    curSec = pendingSec;
                }
            }
            else
            {
                while (y > contentBottom(pages.size() - 1))
                {
                    const int tsec = (uSec != curSec ? uSec : pendingSec);
                    appendPage(tsec, u.block, false);
                    curSec = tsec;
                    pendingSec = tsec;
                }
            }
        }
        y += u.height;
    }

    m_pages = pages;
    m_pageStartBlocks = starts;
    const int newCount = qMax(1, static_cast<int>(pages.size()));
    const bool countChanged = newCount != m_cachedPageCount;
    m_cachedPageCount = newCount;

    const qreal contentBottomPx =
        qMax(doc->size().height(), pages.last().top + dispH(pages.last().sectionIndex));
    const int totalHeight = qRound(contentBottomPx);
    if (height() != totalHeight)
        setFixedHeight(totalHeight);

    if (countChanged)
    {
        emit pageLayoutChanged(m_cachedPageCount);
        emit cursorPositionUpdated();
    }
    updatePageFields();
}

void DocumentEditor::stripPageBreakPadding()
{
    if (m_applyingPadding)
        return;
    m_suppressPagePadding = true;
    if (m_breakPadding.isEmpty())
        return;
    m_applyingPadding = true;
    QTextDocument* doc = document();
    for (auto it = m_breakPadding.begin(); it != m_breakPadding.end(); ++it)
    {
        const QTextBlock block = doc->findBlockByNumber(it.key());
        if (!block.isValid())
            continue;
        QTextBlockFormat fmt = block.blockFormat();
        fmt.setTopMargin(qMax<qreal>(0, fmt.topMargin() - it.value()));
        QTextCursor cursor(block);
        cursor.setBlockFormat(fmt);
    }
    m_breakPadding.clear();
    m_applyingPadding = false;
    updatePagination();
}

void DocumentEditor::applyPageBreakPadding()
{
    m_suppressPagePadding = false;
    adjustManualBreakPadding();
    updatePagination();
}

void DocumentEditor::printDocument(QPrinter* printer)
{
    if (!printer)
        return;
    // Print at 100% zoom: the layout is modeled in logical 96-DPI
    // pixels and the per-page clips below use logical page geometry.
    const qreal savedZoom = m_zoomLevel;
    if (!qFuzzyCompare(savedZoom, 1.0))
        setZoomLevel(1.0);
    adjustManualBreakPadding();
    updatePagination();

    QPainter painter(printer);
    // Document layout is modeled in 96-DPI pixels; printer user space is
    // points (1/72").
    const qreal scale = 72.0 / 96.0;
    painter.scale(scale, scale);
    if (m_pages.isEmpty())
    {
        PageGeometry g;
        g.size = m_pageSize;
        g.margins = m_pageMargins;
        g.top = 0;
        g.sectionIndex = 0;
        g.pageNumber = 1;
        m_pages.append(g);
    }
    const int totalPages = m_pages.last().pageNumber;
    for (int i = 0; i < m_pages.size(); ++i)
    {
        const PageGeometry& geo = m_pages.at(i);
        if (i > 0)
            printer->newPage();
        // Per-page layout so mixed-size/orientation sections print correctly.
        {
            const QSizeF ptSize(geo.size.width() * scale, geo.size.height() * scale);
            const QMarginsF ptMargins(geo.margins.left() * scale,
                geo.margins.top() * scale,
                geo.margins.right() * scale,
                geo.margins.bottom() * scale);
            QPageLayout pl(QPageSize(ptSize, QPageSize::Point),
                geo.size.width() > geo.size.height() ? QPageLayout::Landscape
                                                     : QPageLayout::Portrait,
                ptMargins,
                QPageLayout::Point);
            printer->setPageLayout(pl);
        }
        {
            const auto eff = effectiveSections();
            if (geo.sectionIndex >= 0 && geo.sectionIndex < eff.size())
            {
                const PageSection& sec = eff.at(geo.sectionIndex);
                const QRectF sheetRect(0, geo.top, geo.size.width(), geo.size.height());
                if (!sec.backgroundImage.isEmpty())
                {
                    const QImage img = QImage::fromData(sec.backgroundImage);
                    if (!img.isNull())
                        painter.drawImage(sheetRect, img);
                    else if (sec.background.isValid())
                        painter.fillRect(sheetRect, sec.background);
                }
                else if (sec.background.isValid())
                {
                    painter.fillRect(sheetRect, sec.background);
                }
            }
        }
        painter.save();
        painter.translate(0, -geo.top);
        const QRectF clip(0, geo.top, geo.size.width(), geo.size.height());
        document()->drawContents(&painter, clip);
        painter.restore();
        if (!geo.blank)
            drawHeaderFooterText(painter, geo, totalPages, 1.0);
        else
            drawHeaderFooterText(painter, geo, totalPages, 1.0);
    }
    painter.end();
    if (!qFuzzyCompare(savedZoom, 1.0))
        setZoomLevel(savedZoom);
}

void DocumentEditor::adjustManualBreakPadding()
{
    // Padding is computed and applied by the padded pagination walk in
    // updatePagination(); this entry point is kept for existing callers.
    if (m_applyingPadding || m_suppressPagePadding)
        return;
    updatePagination();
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
    applyPageBackground();
}

void DocumentEditor::applyPageBackground()
{
    // In dark theme, invert page colors on screen: dark background, light
    // text. Print output is unaffected and always uses white paper.
    QColor bg = m_darkMode ? QColor(30, 30, 32) : m_pageBackground;
    QColor text = m_darkMode ? QColor(230, 230, 230) : Qt::black;

    // Invert default text color too so plain/default text reads light on
    // dark pages. Rich text with explicit foreground colors keeps its own
    // color (intentional formatting should not be inverted).
    ensureDefaultTextColor(text);

    QPalette p = viewport()->palette();
    p.setColor(QPalette::Base, bg);
    p.setColor(QPalette::Window, bg);
    p.setColor(QPalette::Text, text);
    p.setColor(QPalette::WindowText, text);
    viewport()->setPalette(p);
    viewport()->setAutoFillBackground(true);
    // Force the background via stylesheet so it overrides any global
    // theme stylesheet (e.g. dark.qss sets QTextEdit { background: #333337 }).
    viewport()->setStyleSheet(
        QStringLiteral("background-color: %1; color: %2;").arg(bg.name(), text.name()));
}

// Sets the default text color on all text fragments so default/plain text
// reads correctly against the page background. In dark theme, dark
// foregrounds (e.g. black) are overridden with light text; intentional
// light/colored formatting is preserved.
void DocumentEditor::ensureDefaultTextColor(const QColor& text)
{
    QTextDocument* doc = document();
    const QColor defaultFg = textColor(); // widget default for unformatted runs
    QTextCursor cursor(doc);
    cursor.beginEditBlock();
    for (QTextBlock block = doc->begin(); block.isValid(); block = block.next())
    {
        for (QTextBlock::iterator it = block.begin(); !it.atEnd(); ++it)
        {
            QTextFragment fragment = it.fragment();
            if (!fragment.isValid())
                continue;
            QTextCharFormat fmt = fragment.charFormat();
            const bool hasExplicit = fmt.hasProperty(QTextFormat::ForegroundBrush);
            const QColor color = fmt.foreground().color();
            const bool isDark = color.isValid() && color.lightness() < 128;
            if (!hasExplicit && text == defaultFg)
                continue; // already renders in the default color
            if (!hasExplicit || isDark)
            {
                if (hasExplicit && color == text)
                    continue;
                fmt.setForeground(text);
                cursor.setPosition(fragment.position());
                cursor.setPosition(
                    fragment.position() + fragment.length(), QTextCursor::KeepAnchor);
                cursor.setCharFormat(fmt);
            }
        }
    }
    cursor.endEditBlock();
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
// Paste variants
// ============================================================

bool DocumentEditor::insertMarkdown(const QString& markdown)
{
    if (markdown.isEmpty())
        return false;

    QTextDocument tempDoc;
    tempDoc.setMarkdown(markdown);

    QTextCursor cursor = textCursor();
    cursor.beginEditBlock();
    cursor.insertFragment(QTextDocumentFragment(&tempDoc));
    cursor.endEditBlock();
    setTextCursor(cursor);
    return true;
}

bool DocumentEditor::insertMergedHtml(const QString& html)
{
    if (html.isEmpty())
        return false;

    QTextDocument tempDoc;
    tempDoc.setHtml(html);

    // Replace source font family, size, and text color on every run
    // (root frame and nested frames such as tables) with the
    // destination formatting at the cursor. Explicitly setting (not
    // clearing) is required: QTextCursor::setCharFormat merges the
    // given format over the selection, so cleared properties would
    // keep their source values. Other character formatting (bold,
    // italic, ...) and document structure (lists, tables) survive.
    const QTextCharFormat destFmt = textCursor().charFormat();
    QTextCursor tempCursor(&tempDoc);
    tempCursor.beginEditBlock();
    const auto stripFragments = [&tempCursor, &destFmt](auto&& self, QTextFrame* frame) -> void {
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
                if (!fragment.isValid() || fragment.length() == 0)
                    continue;
                QTextCharFormat fmt = fragment.charFormat();
                fmt.setFontFamilies(destFmt.fontFamilies().toStringList());
                fmt.setFontPointSize(destFmt.fontPointSize());
                fmt.setForeground(destFmt.foreground());
                tempCursor.setPosition(fragment.position());
                tempCursor.setPosition(
                    fragment.position() + fragment.length(), QTextCursor::KeepAnchor);
                tempCursor.setCharFormat(fmt);
            }
        }
    };
    stripFragments(stripFragments, tempDoc.rootFrame());
    tempCursor.endEditBlock();

    QTextCursor cursor = textCursor();
    cursor.beginEditBlock();
    cursor.insertFragment(QTextDocumentFragment(&tempDoc));
    cursor.endEditBlock();
    setTextCursor(cursor);
    return true;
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
    QVector<PageSection> loadedSections;
    m_sections.clear();
    m_hasPageFields = false;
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
        ok = OdtConverter::loadFromOdt(
            data, &tempDoc, m_pageMargins, m_pageBackground, &loadedSections);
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
        ok = DocxConverter::loadFromDocx(
            data, &tempDoc, m_pageMargins, m_pageBackground, &loadedSections);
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
    if (!loadedSections.isEmpty())
        setSections(loadedSections);
    {
        // Detect page-number fields once (updatePageFields maintains them).
        for (QTextBlock b = document()->begin(); b.isValid() && !m_hasPageFields; b = b.next())
            for (auto it = b.begin(); !it.atEnd(); ++it)
                if (it.fragment().charFormat().property(kPageFieldProperty).isValid())
                {
                    m_hasPageFields = true;
                    break;
                }
        if (m_hasPageFields)
            updatePagination();
    }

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
    // Suppress the textChanged handler (ensureDefaultTextColor walks every
    // fragment; running it mid-insert on a widget-attached document is
    // quadratic in layout invalidation). Applied once after the insert.
    const bool wasApplying = m_applyingTextColor;
    m_applyingTextColor = true;
    cursor.insertFragment(QTextDocumentFragment(source));
    m_applyingTextColor = wasApplying;
    if (!m_darkMode)
    {
        // Light theme: fragments without an explicit foreground already
        // render in the document default color (black), so the walk in
        // ensureDefaultTextColor is a no-op -- skip it entirely.
    }
    else
    {
        m_applyingTextColor = true;
        ensureDefaultTextColor(QColor(230, 230, 230));
        m_applyingTextColor = wasApplying;
    }

    // Page margins live on the root frame's format; page size and document
    // margin alone don't round-trip them, so copy the root frame too.
    doc->rootFrame()->setFrameFormat(source->rootFrame()->frameFormat());
    // Keep the logical margins in sync with the loaded ones: applyPageSize()
    // below rewrites the root-frame margins from m_pageMargins (scaled by
    // zoom), so without this it would clobber the loaded margins.
    const QTextFrameFormat sourceFmt = source->rootFrame()->frameFormat();
    m_pageMargins = QMarginsF(sourceFmt.leftMargin(),
        sourceFmt.topMargin(),
        sourceFmt.rightMargin(),
        sourceFmt.bottomMargin());
    if (pageSize.width() > 0 && pageSize.height() > 0)
        m_pageSize = pageSize;
    doc->setPageSize(m_pageSize);
    doc->setDocumentMargin(margin);
    doc->setModified(false);
    // Resize/re-wrap to the loaded sheet (previously the widget kept the
    // old page's fixed size after a load).
    m_breakPadding.clear();
    applyPageSize();
    adjustManualBreakPadding();
    updatePagination();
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
        {
            const QVector<PageSection> eff = effectiveSections();
            payload = OdtConverter::saveToOdt(document(), m_pageMargins, m_pageBackground, &eff);
        }
    }
    else if (ext == QStringLiteral("html") || ext == QStringLiteral("htm"))
    {
        // Qt's toHtml() emits block top margins as CSS; manual-break padding
        // would become a huge margin in the exported file.
        stripPageBreakPadding();
        payload = toHtml().toUtf8();
        allowEmptyPayload = true;
        applyPageBreakPadding();
    }
    else if (ext == QStringLiteral("docx"))
    {
        {
            const QVector<PageSection> eff = effectiveSections();
            payload = DocxConverter::saveToDocx(document(), m_pageMargins, m_pageBackground, &eff);
        }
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
    // In dark mode, set the default foreground on the cursor before typing
    // so new characters use light text on the dark page background.
    if (m_darkMode)
    {
        QTextCursor cursor = textCursor();
        QTextCharFormat fmt = cursor.charFormat();
        const QBrush brush = fmt.foreground();
        const QColor color = brush.color();
        const bool hasExplicit = fmt.hasProperty(QTextFormat::ForegroundBrush);
        const bool isDark = color.isValid() && color.lightness() < 128;
        if (!hasExplicit || isDark)
        {
            fmt.setForeground(QColor(230, 230, 230));
            cursor.setCharFormat(fmt);
            setTextCursor(cursor);
        }
    }

    if ((event->key() == Qt::Key_Return || event->key() == Qt::Key_Enter) &&
        (event->modifiers() & Qt::ControlModifier))
    {
        insertPageBreak();
        return;
    }
    if (event->key() == Qt::Key_Return || event->key() == Qt::Key_Enter)
    {
        QTextEdit::keyPressEvent(event);
        // Qt copies the block format to the new block on Enter, including
        // PageBreak_AlwaysBefore: without clearing it, every following
        // paragraph would also start a new page. Clear the inherited flag
        // (only when the previous block carries it, i.e. it was inherited).
        QTextCursor cursor = textCursor();
        const QTextBlock prev = cursor.block().previous();
        const auto inherited = QTextFormat::PageBreak_AlwaysBefore;
        if (prev.isValid() && (prev.blockFormat().pageBreakPolicy() & inherited) &&
            (cursor.blockFormat().pageBreakPolicy() & inherited))
        {
            QTextBlockFormat fmt;
            fmt.setPageBreakPolicy(QTextFormat::PageBreak_Auto);
            // The split also copied the previous block's manual-break
            // padding (extra top margin); drop the inherited portion.
            const qreal pad = m_breakPadding.value(prev.blockNumber(), 0);
            if (pad > 0)
                fmt.setTopMargin(qMax<qreal>(0, cursor.blockFormat().topMargin() - pad));
            cursor.mergeBlockFormat(fmt);
            setTextCursor(cursor);
        }
        return;
    }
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
