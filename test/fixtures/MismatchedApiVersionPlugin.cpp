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

#include "MismatchedApiVersionPlugin.h"

#include "plugins/PluginContext.h"

#include <QDebug>

QString MismatchedApiVersionPlugin::name() const
{
    return QStringLiteral("MismatchedApiVersionPlugin");
}

QString MismatchedApiVersionPlugin::version() const
{
    return QStringLiteral("1.0.0");
}

QString MismatchedApiVersionPlugin::description() const
{
    return QStringLiteral("Test plugin declaring a mismatched apiVersion");
}

bool MismatchedApiVersionPlugin::initialize(PluginContext* context)
{
    Q_UNUSED(context)
    qDebug() << "MismatchedApiVersionPlugin: initialize (should never be called)";
    return true;
}

void MismatchedApiVersionPlugin::shutdown()
{
    qDebug() << "MismatchedApiVersionPlugin: shutdown (should never be called)";
}
