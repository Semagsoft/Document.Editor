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
#include "DpiUtils.h"

#include <QApplication>
#include <QScreen>
#include <QWindow>

qreal DpiUtils::screenDpiX()
{
    QWindow* win = QApplication::focusWindow();
    if (win && win->screen())
        return win->screen()->logicalDotsPerInchX();
    return 96.0;
}

qreal DpiUtils::screenDpiY()
{
    QWindow* win = QApplication::focusWindow();
    if (win && win->screen())
        return win->screen()->logicalDotsPerInchY();
    return 96.0;
}

qreal DpiUtils::mmToDip(qreal mm)
{
    return mm * screenDpiX() / 25.4;
}

qreal DpiUtils::cmToDip(qreal cm)
{
    return cm * screenDpiX() / 2.54;
}

qreal DpiUtils::inchToDip(qreal inches)
{
    return inches * screenDpiX();
}

qreal DpiUtils::ptToDip(qreal pt)
{
    return pt * screenDpiX() / 72.0;
}

qreal DpiUtils::dipToInch(qreal dip)
{
    return dip / screenDpiX();
}

qreal DpiUtils::dipToCm(qreal dip)
{
    return dip * 2.54 / screenDpiX();
}

qreal DpiUtils::dipToMm(qreal dip)
{
    return dip * 25.4 / screenDpiX();
}
