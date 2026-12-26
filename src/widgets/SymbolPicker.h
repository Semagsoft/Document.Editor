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

#include <QList>
#include <QString>
#include <QWidget>

class SymbolPicker : public QWidget
{
    Q_OBJECT

public:
    explicit SymbolPicker(QWidget* parent = nullptr);

    QSize sizeHint() const override;

signals:
    void symbolSelected(const QString& symbol);

protected:
    void paintEvent(QPaintEvent* event) override;
    void mouseMoveEvent(QMouseEvent* event) override;
    void leaveEvent(QEvent* event) override;
    void mousePressEvent(QMouseEvent* event) override;

private:
    struct Symbol
    {
        QString character;
        QString category;
    };

    QList<Symbol> m_symbols;
    int m_columns = 8;
    int m_hoverIndex = -1;

    static constexpr int m_cellSize = 32;
    static constexpr int m_gap = 2;
    static constexpr int m_margin = 4;
    static constexpr int m_headerHeight = 20;
};
