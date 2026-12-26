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
#include "Application.h"
#include "Settings.h"

#include <QStyleFactory>

Application::Application(int& argc, char** argv) : QApplication(argc, argv)
{
    setApplicationName(QStringLiteral("Document.Editor"));
    setOrganizationName(QStringLiteral("Semagsoft"));
    setApplicationVersion(QStringLiteral(APP_VERSION));
    setOrganizationDomain(QStringLiteral("github.com"));

    QStyle* style = QStyleFactory::create(QStringLiteral("Fusion"));
    if (style)
        setStyle(style);

    m_settings = new Settings(this);

    for (int i = 1; i < argc; ++i)
        m_startupFiles.append(QString::fromLocal8Bit(argv[i]));
}

Application::~Application()
{
    if (m_settings)
        m_settings->save();
}

Settings* Application::settings() const
{
    return m_settings;
}

QStringList Application::startupFiles() const
{
    return m_startupFiles;
}
