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
#include "ObjectStyleGallery.h"

#include <QHBoxLayout>
#include <QPainter>
#include <QScrollArea>
#include <QToolButton>
#include <QVBoxLayout>

// Wrap a style name onto multiple lines so long names are not elided.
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

ObjectStyleGallery::ObjectStyleGallery(const QList<StyleDef>& styles, QWidget* parent)
    : QWidget(parent)
{
    setObjectName(QStringLiteral("ObjectStyleGallery"));
    setAutoFillBackground(true);

    auto* outerLayout = new QVBoxLayout(this);
    outerLayout->setContentsMargins(0, 0, 0, 0);
    outerLayout->setSpacing(0);

    auto* scrollArea = new QScrollArea(this);
    scrollArea->setObjectName(QStringLiteral("ObjectStyleGalleryScroll"));
    scrollArea->setFrameShape(QFrame::NoFrame);
    scrollArea->setHorizontalScrollBarPolicy(Qt::ScrollBarAsNeeded);
    scrollArea->setVerticalScrollBarPolicy(Qt::ScrollBarAlwaysOff);
    scrollArea->setWidgetResizable(true);

    auto* scrollContent = new QWidget();
    auto* layout = new QHBoxLayout(scrollContent);
    layout->setContentsMargins(6, 6, 6, 6);
    layout->setSpacing(8);

    for (const StyleDef& def : styles)
    {
        auto* button = new QToolButton(scrollContent);
        button->setAutoRaise(true);
        button->setToolButtonStyle(Qt::ToolButtonTextUnderIcon);
        if (!def.preview.isNull())
            button->setIcon(def.preview);
        button->setIconSize(QSize(44, 44));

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

        // Invoke the style's apply callback when clicked.
        connect(button, &QToolButton::clicked, this, [def]() {
            if (def.apply)
                def.apply();
        });

        layout->addWidget(button);
    }

    scrollArea->setWidget(scrollContent);
    outerLayout->addWidget(scrollArea);

    setMinimumWidth(140);
}

ObjectStyleGallery::~ObjectStyleGallery() = default;
