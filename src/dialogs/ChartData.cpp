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
#include "ChartData.h"

ChartData ChartData::defaultData(const QString& type)
{
    ChartData data;
    data.type = type;
    data.title = type;

    ChartSeriesData series;
    series.name = QStringLiteral("Values");
    series.categories = {QStringLiteral("Jan"),
        QStringLiteral("Feb"),
        QStringLiteral("Mar"),
        QStringLiteral("Apr"),
        QStringLiteral("May")};
    series.values = {5, 8, 12, 6, 10};
    data.series.append(series);

    if (type.contains(QStringLiteral("Pie"), Qt::CaseInsensitive) ||
        type.contains(QStringLiteral("Donut"), Qt::CaseInsensitive))
    {
        series.categories = {
            QStringLiteral("Q1"), QStringLiteral("Q2"), QStringLiteral("Q3"), QStringLiteral("Q4")};
        series.values = {40, 30, 20, 10};
        data.series.clear();
        data.series.append(series);
    }
    return data;
}
