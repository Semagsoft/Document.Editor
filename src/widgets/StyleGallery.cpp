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
#include "StyleGallery.h"

#include "mainwindow/ActionManager.h"

#include <QAction>
#include <QFrame>
#include <QHBoxLayout>
#include <QPainter>
#include <QScrollArea>
#include <QToolButton>
#include <QVBoxLayout>

// ============================================================================
// Style definitions
// ============================================================================

QList<StyleGallery::StyleDef> StyleGallery::styleDefs()
{
    QList<StyleDef> styles;

    auto add = [&](const char* name, const QFont& font, const QColor& color,
                   bool bold, bool italic, qreal indent = 0, qreal spaceAfter = 8) {
        StyleDef def;
        def.name = QLatin1String(name);
        def.charFormat.setFont(font);
        def.charFormat.setFontWeight(bold ? QFont::Bold : QFont::Normal);
        def.charFormat.setFontItalic(italic);
        def.charFormat.setForeground(color);
        def.blockFormat.setAlignment(Qt::AlignLeft | Qt::AlignAbsolute);
        def.blockFormat.setLeftMargin(qRound(indent * 96.0 / 72.0)); // points -> px at 96dpi
        def.blockFormat.setRightMargin(0);
        def.blockFormat.setBottomMargin(qRound(spaceAfter * 96.0 / 72.0));
        def.blockFormat.setTopMargin(0);
        styles.append(def);
    };

    QFont base("Calibri", 11);
    QFont light("Calibri Light", 11);

    add("Normal", base, Qt::black, false, false, 0, 8);
    add("No Spacing", base, Qt::black, false, false, 0, 0);
    add("Heading 1", QFont("Calibri Light", 16), QColor(0x1F, 0x49, 0x7D), true, false, 0, 0);
    add("Heading 2", QFont("Calibri Light", 13), QColor(0x1F, 0x49, 0x7D), true, false, 0, 0);
    add("Heading 3", QFont("Calibri Light", 12), Qt::black, true, false, 0, 0);
    add("Title", QFont("Calibri Light", 26), QColor(0x1F, 0x49, 0x7D), true, false, 0, 0);
    add("Subtitle", QFont("Calibri Light", 14), QColor(0x5B, 0x9B, 0xD5), false, false, 0, 0);
    add("Strong", base, Qt::black, true, false, 0, 0);
    add("Emphasis", base, Qt::black, false, true, 0, 0);
    add("Subtle Emphasis", base, QColor(0x59, 0x59, 0x59), false, false, 0, 0);
    add("Intense Emphasis", base, QColor(0x59, 0x59, 0x59), true, true, 0, 0);
    add("Quote", base, QColor(0x40, 0x40, 0x40), false, false, 0.5, 8);
    add("Intense Quote", base, QColor(0x40, 0x40, 0x40), true, true, 0.5, 8);

    return styles;
}

// Wrap a style name onto multiple lines so long names (e.g. "Intense Emphasis")
// are not elided with "…" under the icon.
static QStringList wrapStyleName(const QString& name, const QFontMetrics& fm, int maxLineWidth)
{
    QStringList lines;
    const QStringList words = name.split(QLatin1Char(' '), Qt::SkipEmptyParts);
    if (words.isEmpty())
        return lines;
    QString current;
    for (const QString& word : words)
    {
        if (current.isEmpty())
            current = word;
        else if (fm.horizontalAdvance(current + QLatin1Char(' ') + word) <= maxLineWidth)
            current += QLatin1Char(' ') + word;
        else
        {
            lines.append(current);
            current = word;
        }
    }
    lines.append(current);
    return lines;
}

// ============================================================================
// StyleGallery
// ============================================================================

StyleGallery::StyleGallery(ActionManager* actionManager, QWidget* parent)
    : QWidget(parent), m_actionManager(actionManager)
{
    setObjectName(QStringLiteral("StyleGallery"));
    setAutoFillBackground(true);

    // Outer layout holds the scroll area; zero margins so the scroll area
    // fills the gallery widget exactly.
    auto* outerLayout = new QVBoxLayout(this);
    outerLayout->setContentsMargins(0, 0, 0, 0);
    outerLayout->setSpacing(0);

    // Scroll area: thumbnails stay in one horizontal row and scroll off-screen
    // when the row is wider than the ribbon group (Word-style gallery).
    auto* scrollArea = new QScrollArea(this);
    scrollArea->setObjectName(QStringLiteral("StyleGalleryScroll"));
    scrollArea->setFrameShape(QFrame::NoFrame);
    scrollArea->setHorizontalScrollBarPolicy(Qt::ScrollBarAsNeeded);
    scrollArea->setVerticalScrollBarPolicy(Qt::ScrollBarAlwaysOff);
    scrollArea->setWidgetResizable(true);

    auto* scrollContent = new QWidget();
    auto* layout = new QHBoxLayout(scrollContent);
    layout->setContentsMargins(6, 6, 6, 6);
    layout->setSpacing(8);

    const QList<StyleDef> styles = styleDefs();
    for (const StyleDef& def : styles)
    {
        // Obtain (or create) the matching action from ActionManager. Actions
        // are named by style; ActionManager exposes one accessor per style.
        QAction* action = nullptr;
        if (def.name == QLatin1String("Normal"))
            action = m_actionManager->styleNormalAction();
        else if (def.name == QLatin1String("No Spacing"))
            action = m_actionManager->styleNoSpacingAction();
        else if (def.name == QLatin1String("Heading 1"))
            action = m_actionManager->styleHeading1Action();
        else if (def.name == QLatin1String("Heading 2"))
            action = m_actionManager->styleHeading2Action();
        else if (def.name == QLatin1String("Heading 3"))
            action = m_actionManager->styleHeading3Action();
        else if (def.name == QLatin1String("Title"))
            action = m_actionManager->styleTitleAction();
        else if (def.name == QLatin1String("Subtitle"))
            action = m_actionManager->styleSubtitleAction();
        else if (def.name == QLatin1String("Strong"))
            action = m_actionManager->styleStrongAction();
        else if (def.name == QLatin1String("Emphasis"))
            action = m_actionManager->styleEmphasisAction();
        else if (def.name == QLatin1String("Subtle Emphasis"))
            action = m_actionManager->styleSubtleEmphasisAction();
        else if (def.name == QLatin1String("Intense Emphasis"))
            action = m_actionManager->styleIntenseEmphasisAction();
        else if (def.name == QLatin1String("Quote"))
            action = m_actionManager->styleQuoteAction();
        else if (def.name == QLatin1String("Intense Quote"))
            action = m_actionManager->styleIntenseQuoteAction();

        if (!action)
            continue;

        // Stamp the style name onto the action so MainWindow's connection can
        // identify which style to apply without coupling to this widget.
        action->setData(def.name);

        auto* button = new QToolButton(scrollContent);
        button->setDefaultAction(action);
        button->setAutoRaise(true);
        button->setToolButtonStyle(Qt::ToolButtonTextUnderIcon);
        button->setIcon(renderPreview(def, 44));
        button->setIconSize(QSize(44, 44));
        // Wrap the style name onto multiple lines instead of letting the
        // fixed-width thumbnail elide it with "…".
        {
            const QFontMetrics fm(button->font());
            QStringList lines = wrapStyleName(def.name, fm, 56);
            button->setText(lines.join(QLatin1Char('\n')));
            int textWidth = 0;
            for (const QString& line : lines)
                textWidth = qMax(textWidth, fm.horizontalAdvance(line));
            const int width = qMax(72, textWidth + 12);
            const int height = 44 + lines.size() * fm.lineSpacing() + 8;
            button->setFixedSize(width, qMax(76, height));
        }
        button->setToolTip(def.name);

        layout->addWidget(button);
    }

    scrollArea->setWidget(scrollContent);
    outerLayout->addWidget(scrollArea);

    // Minimum width wide enough to show at least one full thumbnail so the
    // gallery never collapses to nothing when the ribbon group narrows.
    setMinimumWidth(96);
}

StyleGallery::~StyleGallery() = default;

QPixmap StyleGallery::renderPreview(const StyleDef& def, int size) const
{
    QPixmap pixmap(size, size);
    pixmap.fill(Qt::transparent);
    QPainter painter(&pixmap);
    painter.setRenderHint(QPainter::Antialiasing);
    painter.setRenderHint(QPainter::TextAntialiasing);

    // Sample text: show the style's distinguishing character (heading/title
    // show a capital "A", others show "Ab") in the style's font and color.
    QString sample = (def.name.startsWith(QLatin1String("Heading"))
                          || def.name == QLatin1String("Title")
                          || def.name == QLatin1String("Subtitle"))
                         ? QLatin1String("A")
                         : QLatin1String("Ab");

    QFont font = def.charFormat.font();
    const int maxPoint = qMax(8, size / 3);
    font.setPixelSize(qRound(maxPoint * 0.75));
    painter.setFont(font);
    painter.setPen(def.charFormat.foreground().color());

    QRect textRect = painter.boundingRect(QRect(0, 0, size, size), Qt::AlignCenter, sample);
    if (textRect.width() > size - 4)
        font.setPixelSize(qRound(maxPoint * 0.55));
    painter.setFont(font);
    painter.drawText(pixmap.rect(), Qt::AlignCenter, sample);

    return pixmap;
}
