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

#include <QString>
#include <QStringList>
#include <QVariantList>

struct ChartSeriesData
{
    QString name;
    QStringList categories; // for bar/line/pie labels
    QVariantList values; // numeric values
};

struct ChartData
{
    QString type; // "Bar", "Line", "Pie", "Spline", "Scatter", "Area", "Column", "Donut"
    QString title;
    QList<ChartSeriesData> series;
    // Default demo data for quick insertion
    static ChartData defaultData(const QString& type);
};
