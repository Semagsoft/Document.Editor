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

#include <QEvent>
#include <QFont>
#include <QPen>
#include <QWidget>

class RulerWidget : public QWidget
{
    Q_OBJECT

public:
    enum Unit
    {
        Inches,
        Centimeters
    };

    explicit RulerWidget(QWidget* parent = nullptr);

    Unit unit() const;
    void setUnit(Unit unit);

    qreal length() const;
    void setLength(qreal length);

    qreal chipPosition() const;
    void setChipPosition(qreal pos);

    bool autoSize() const;
    void setAutoSize(bool autoSize);

    qreal zoom() const;
    void setZoom(qreal zoom);

    QSize sizeHint() const override;

protected:
    void paintEvent(QPaintEvent* event) override;
    void changeEvent(QEvent* event) override;
    void mousePressEvent(QMouseEvent* event) override;
    void mouseMoveEvent(QMouseEvent* event) override;

private:
    void drawTicks(QPainter& painter, const QRectF& rect);
    void drawChip(QPainter& painter, qreal x);

    Unit m_unit = Inches;
    qreal m_length = 8.5;
    qreal m_chipPos = -1000;
    bool m_autoSize = true;
    qreal m_zoom = 1.0;

    static constexpr qreal m_height = 24.0;
    static constexpr qreal m_minorTick = 4.0;
    static constexpr qreal m_midTick = 8.0;
    static constexpr qreal m_majorTick = 14.0;
};
