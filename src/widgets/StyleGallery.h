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
#pragma once

#include <QList>
#include <QTextBlockFormat>
#include <QTextCharFormat>
#include <QWidget>

class ActionManager;
class QToolButton;

// A ribbon "Styles" gallery: a single horizontal row of thumbnail buttons,
// one per paragraph style, inside a scroll area. Each thumbnail renders a
// preview of the style ("Ab" in the style's font/size/color) with the style
// name beneath it. When the row is wider than the ribbon group, thumbnails
// scroll off-screen horizontally (Word-style gallery behavior) rather than
// wrapping to a new row. Clicking a thumbnail triggers its QAction (owned by
// ActionManager), which MainWindow connects to DocumentEditor::applyParagraphStyle().
class StyleGallery : public QWidget
{
    Q_OBJECT

public:
    explicit StyleGallery(ActionManager* actionManager, QWidget* parent = nullptr);
    ~StyleGallery() override;

    // Canonical style definitions: name + the char/block formats used both to
    // render each thumbnail preview and (mirrored in DocumentEditor) to apply
    // the style. Kept here so the gallery is self-contained.
    struct StyleDef
    {
        QString name;
        QTextCharFormat charFormat;
        QTextBlockFormat blockFormat;
    };
    static QList<StyleDef> styleDefs();

private:
    ActionManager* m_actionManager = nullptr;

    void buildGallery();
    QPixmap renderPreview(const StyleDef& def, int size) const;
};
