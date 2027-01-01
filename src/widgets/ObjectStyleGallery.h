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
#include <QPixmap>
#include <QWidget>

#include <functional>

// A ribbon gallery of object styles (table, picture, shape, chart): a single
// horizontal row of thumbnail buttons, each rendering a live preview of the
// style with its name beneath. Clicking a thumbnail invokes its apply
// callback, which formats the object under the cursor in the active editor.
//
// This follows the same pattern as StyleGallery (used for paragraph styles on
// the Home tab) but is parameterized so each contextual tab can supply its own
// style definitions and apply logic.
class ObjectStyleGallery : public QWidget
{
    Q_OBJECT

public:
    struct StyleDef
    {
        QString name;
        QPixmap preview;
        std::function<void()> apply;
    };

    explicit ObjectStyleGallery(const QList<StyleDef>& styles, QWidget* parent = nullptr);
    ~ObjectStyleGallery() override;

private:
    void buildGallery();
};
