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

#include <QSize>
#include <QWidget>

class QGridLayout;

class TableGridPicker : public QWidget
{
    Q_OBJECT

public:
    explicit TableGridPicker(QWidget* parent = nullptr);

    QSize sizeHint() const override;

signals:
    void tableSelected(int rows, int cols);

protected:
    void paintEvent(QPaintEvent* event) override;
    void mouseMoveEvent(QMouseEvent* event) override;
    void leaveEvent(QEvent* event) override;
    void mousePressEvent(QMouseEvent* event) override;

private:
    void updateHighlight(int row, int col);

    static constexpr int m_maxRows = 8;
    static constexpr int m_maxCols = 10;
    static constexpr int m_cellSize = 18;
    static constexpr int m_gap = 2;
    static constexpr int m_margin = 8;

    int m_highlightRow = -1;
    int m_highlightCol = -1;
};
