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
#include "RulerWidget.h"
#include "utils/DpiUtils.h"

#include <QEvent>
#include <QFontMetricsF>
#include <QMouseEvent>
#include <QPainter>
#include <QPen>

RulerWidget::RulerWidget(QWidget* parent) : QWidget(parent)
{
    setFixedHeight(static_cast<int>(m_height));
    setMouseTracking(true);
}

RulerWidget::Unit RulerWidget::unit() const
{
    return m_unit;
}
void RulerWidget::setUnit(Unit unit)
{
    m_unit = unit;
    update();
}

qreal RulerWidget::length() const
{
    return m_length;
}

void RulerWidget::setLength(qreal length)
{
    m_length = length;
    if (m_autoSize)
    {
        qreal dipLength =
            (m_unit == Inches) ? DpiUtils::inchToDip(length) : DpiUtils::cmToDip(length);
        setFixedWidth(static_cast<int>(dipLength * m_zoom));
    }
    update();
}

qreal RulerWidget::chipPosition() const
{
    return m_chipPos;
}

void RulerWidget::setChipPosition(qreal pos)
{
    m_chipPos = pos;
    update();
}

bool RulerWidget::autoSize() const
{
    return m_autoSize;
}

void RulerWidget::setAutoSize(bool autoSize)
{
    m_autoSize = autoSize;
    if (autoSize)
        setLength(m_length);
}

qreal RulerWidget::zoom() const
{
    return m_zoom;
}

void RulerWidget::setZoom(qreal zoom)
{
    m_zoom = qBound(0.1, zoom, 5.0);
    if (m_autoSize)
        setLength(m_length);
    update();
}

QSize RulerWidget::sizeHint() const
{
    constexpr qreal kDpi = 96.0;
    constexpr qreal kCmPerInch = 2.54;
    return QSize(static_cast<int>(m_length * kDpi / kCmPerInch), static_cast<int>(m_height));
}

void RulerWidget::paintEvent(QPaintEvent*)
{
    QPainter painter(this);
    painter.setRenderHint(QPainter::Antialiasing);

    QRectF rect = QRectF(this->rect()).adjusted(0.5, 0.5, -0.5, -0.5);

    // Background: theme-aware window color.
    QColor bg = palette().color(QPalette::Window);
    painter.fillRect(rect, bg);

    // Border: darker than background on light themes, lighter on dark themes.
    QColor border = bg.lightnessF() > 0.5 ? bg.darker(120) : bg.lighter(120);
    painter.setPen(QPen(border, 1));
    painter.drawRect(rect);

    // Ticks
    painter.save();
    drawTicks(painter, rect);
    painter.restore();

    // Chip marker
    if (m_chipPos > -100)
        drawChip(painter, m_chipPos);
}

void RulerWidget::changeEvent(QEvent* event)
{
    QWidget::changeEvent(event);
    if (event->type() == QEvent::PaletteChange || event->type() == QEvent::ApplicationPaletteChange)
        update(); // Repaint so colors adapt to the new palette (e.g. theme change).
}

void RulerWidget::drawTicks(QPainter& painter, const QRectF& rect)
{
    // Tick marks and labels use the palette's window text color so they
    // contrast with the ruler background in both light and dark themes.
    QColor textColor = palette().color(QPalette::WindowText);
    painter.setPen(QPen(textColor, 1));

    if (m_unit == Inches)
    {
        // Major ticks every inch
        qreal inchInPixels = DpiUtils::inchToDip(1.0) * m_zoom;
        qreal totalInches = m_length;
        for (int i = 0; i <= static_cast<int>(totalInches); ++i)
        {
            qreal x = i * inchInPixels;
            if (x > width())
                break;

            // Major tick
            painter.drawLine(QPointF(x, rect.bottom()), QPointF(x, rect.bottom() - m_majorTick));

            // Label
            if (i > 0)
            {
                QFont labelFont = painter.font();
                labelFont.setPixelSize(9);
                painter.setFont(labelFont);
                painter.drawText(
                    QPointF(x + 2, rect.bottom() - m_majorTick - 1), QString::number(i));
            }

            // Minor ticks (quarter and half inches)
            if (i < totalInches)
            {
                // Half inch
                qreal halfX = x + inchInPixels * 0.5;
                if (halfX <= width())
                {
                    painter.drawLine(
                        QPointF(halfX, rect.bottom()), QPointF(halfX, rect.bottom() - m_midTick));
                }

                // Quarter inches
                for (int q = 1; q <= 3; q += 2)
                {
                    qreal quarterX = x + inchInPixels * q * 0.25;
                    if (quarterX <= width())
                    {
                        painter.drawLine(QPointF(quarterX, rect.bottom()),
                            QPointF(quarterX, rect.bottom() - m_minorTick));
                    }
                }
            }
        }
    }
    else
    {
        // Centimeter ticks
        qreal cmInPixels = DpiUtils::cmToDip(1.0) * m_zoom;
        qreal totalCm = m_length;
        for (int i = 0; i <= static_cast<int>(totalCm); ++i)
        {
            qreal x = i * cmInPixels;
            if (x > width())
                break;

            painter.drawLine(QPointF(x, rect.bottom()), QPointF(x, rect.bottom() - m_majorTick));

            if (i > 0 && i % 5 == 0)
            {
                QFont labelFont = painter.font();
                labelFont.setPixelSize(9);
                painter.setFont(labelFont);
                painter.drawText(
                    QPointF(x + 2, rect.bottom() - m_majorTick - 1), QString::number(i));
            }

            // Millimeter ticks
            if (i < totalCm)
            {
                for (int mm = 1; mm < 10; ++mm)
                {
                    qreal mmX = x + cmInPixels * mm / 10.0;
                    if (mmX > width())
                        break;
                    qreal tickH = (mm == 5) ? m_midTick : m_minorTick;
                    painter.drawLine(
                        QPointF(mmX, rect.bottom()), QPointF(mmX, rect.bottom() - tickH));
                }
            }
        }
    }
}

void RulerWidget::drawChip(QPainter& painter, qreal x)
{
    painter.setPen(QPen(palette().color(QPalette::Highlight), 1.5));
    painter.drawLine(QPointF(x, 0), QPointF(x, static_cast<qreal>(height())));
}

void RulerWidget::mousePressEvent(QMouseEvent* event)
{
    m_chipPos = event->position().x();
    update();
}

void RulerWidget::mouseMoveEvent(QMouseEvent* event)
{
    if (event->buttons() & Qt::LeftButton)
    {
        m_chipPos = event->position().x();
        update();
    }
}
