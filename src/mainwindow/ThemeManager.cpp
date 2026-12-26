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
#include "ThemeManager.h"

#include <QApplication>
#include <QFile>
#include <QPalette>
#include <QStyle>
#include <QStyleFactory>
#include <QTextStream>

ThemeManager::ThemeManager(QObject* parent) : QObject(parent)
{
    setTheme(Office2010Blue);
}

ThemeManager::Theme ThemeManager::currentTheme() const
{
    return m_currentTheme;
}

void ThemeManager::setTheme(Theme theme)
{
    m_currentTheme = theme;

    setPalette(theme);

    QString stylesheet = loadStylesheet(theme);
    qApp->setStyleSheet(stylesheet);

    emit themeChanged(theme);
}

void ThemeManager::setPalette(Theme theme) const
{
    QPalette pal;
    switch (theme)
    {
    case Office2010Blue:
        pal.setColor(QPalette::Window, QColor(222, 234, 246));
        pal.setColor(QPalette::WindowText, Qt::black);
        pal.setColor(QPalette::Base, Qt::white);
        pal.setColor(QPalette::AlternateBase, QColor(222, 234, 246));
        pal.setColor(QPalette::ToolTipBase, QColor(255, 255, 220));
        pal.setColor(QPalette::ToolTipText, Qt::black);
        pal.setColor(QPalette::Text, Qt::black);
        pal.setColor(QPalette::Button, QColor(222, 234, 246));
        pal.setColor(QPalette::ButtonText, Qt::black);
        pal.setColor(QPalette::BrightText, Qt::red);
        pal.setColor(QPalette::Link, QColor(0, 102, 204));
        pal.setColor(QPalette::Highlight, QColor(0, 102, 204));
        pal.setColor(QPalette::HighlightedText, Qt::white);
        break;
    case Office2010Black:
        pal.setColor(QPalette::Window, QColor(80, 80, 80));
        pal.setColor(QPalette::WindowText, Qt::white);
        pal.setColor(QPalette::Base, QColor(60, 60, 60));
        pal.setColor(QPalette::AlternateBase, QColor(80, 80, 80));
        pal.setColor(QPalette::ToolTipBase, QColor(255, 255, 220));
        pal.setColor(QPalette::ToolTipText, Qt::black);
        pal.setColor(QPalette::Text, Qt::white);
        pal.setColor(QPalette::Button, QColor(80, 80, 80));
        pal.setColor(QPalette::ButtonText, Qt::white);
        pal.setColor(QPalette::BrightText, Qt::red);
        pal.setColor(QPalette::Link, QColor(102, 153, 255));
        pal.setColor(QPalette::Highlight, QColor(102, 153, 255));
        pal.setColor(QPalette::HighlightedText, Qt::black);
        break;
    case Office2010Silver:
        pal.setColor(QPalette::Window, QColor(196, 199, 207));
        pal.setColor(QPalette::WindowText, Qt::black);
        pal.setColor(QPalette::Base, Qt::white);
        pal.setColor(QPalette::AlternateBase, QColor(196, 199, 207));
        pal.setColor(QPalette::ToolTipBase, QColor(255, 255, 220));
        pal.setColor(QPalette::ToolTipText, Qt::black);
        pal.setColor(QPalette::Text, Qt::black);
        pal.setColor(QPalette::Button, QColor(196, 199, 207));
        pal.setColor(QPalette::ButtonText, Qt::black);
        pal.setColor(QPalette::BrightText, Qt::red);
        pal.setColor(QPalette::Link, QColor(0, 102, 204));
        pal.setColor(QPalette::Highlight, QColor(84, 106, 141));
        pal.setColor(QPalette::HighlightedText, Qt::white);
        break;
    case Office2013:
        pal.setColor(QPalette::Window, QColor(255, 255, 255));
        pal.setColor(QPalette::WindowText, QColor(68, 68, 68));
        pal.setColor(QPalette::Base, Qt::white);
        pal.setColor(QPalette::AlternateBase, QColor(241, 241, 241));
        pal.setColor(QPalette::ToolTipBase, QColor(255, 255, 220));
        pal.setColor(QPalette::ToolTipText, Qt::black);
        pal.setColor(QPalette::Text, QColor(68, 68, 68));
        pal.setColor(QPalette::Button, QColor(225, 225, 225));
        pal.setColor(QPalette::ButtonText, QColor(68, 68, 68));
        pal.setColor(QPalette::BrightText, Qt::red);
        pal.setColor(QPalette::Link, QColor(0, 102, 204));
        pal.setColor(QPalette::Highlight, QColor(0, 114, 198));
        pal.setColor(QPalette::HighlightedText, Qt::white);
        break;
    case Windows8:
        pal.setColor(QPalette::Window, QColor(241, 241, 241));
        pal.setColor(QPalette::WindowText, QColor(30, 30, 30));
        pal.setColor(QPalette::Base, Qt::white);
        pal.setColor(QPalette::AlternateBase, QColor(241, 241, 241));
        pal.setColor(QPalette::ToolTipBase, QColor(255, 255, 220));
        pal.setColor(QPalette::ToolTipText, Qt::black);
        pal.setColor(QPalette::Text, QColor(30, 30, 30));
        pal.setColor(QPalette::Button, QColor(225, 225, 225));
        pal.setColor(QPalette::ButtonText, QColor(30, 30, 30));
        pal.setColor(QPalette::BrightText, Qt::red);
        pal.setColor(QPalette::Link, QColor(0, 102, 204));
        pal.setColor(QPalette::Highlight, QColor(0, 114, 198));
        pal.setColor(QPalette::HighlightedText, Qt::white);
        break;
    case Dark: {
        QColor window(45, 45, 48);
        QColor base(30, 30, 32);
        QColor text(230, 230, 230);
        QColor button(55, 55, 58);
        QColor accent(0, 122, 204);
        pal.setColor(QPalette::Window, window);
        pal.setColor(QPalette::WindowText, text);
        pal.setColor(QPalette::Base, base);
        pal.setColor(QPalette::AlternateBase, window);
        pal.setColor(QPalette::ToolTipBase, QColor(255, 255, 220));
        pal.setColor(QPalette::ToolTipText, Qt::black);
        pal.setColor(QPalette::Text, text);
        pal.setColor(QPalette::Button, button);
        pal.setColor(QPalette::ButtonText, text);
        pal.setColor(QPalette::BrightText, Qt::red);
        pal.setColor(QPalette::Link, accent);
        pal.setColor(QPalette::Highlight, accent);
        pal.setColor(QPalette::HighlightedText, Qt::white);
        break;
    }
    }
    qApp->setPalette(pal);
}

QString ThemeManager::loadStylesheet(Theme theme) const
{
    QString path;
    switch (theme)
    {
    case Office2010Blue:
        path = QStringLiteral(":/styles/office2010blue.qss");
        break;
    case Office2010Silver:
        path = QStringLiteral(":/styles/office2010silver.qss");
        break;
    case Office2010Black:
        path = QStringLiteral(":/styles/office2010black.qss");
        break;
    case Office2013:
        path = QStringLiteral(":/styles/office2013.qss");
        break;
    case Windows8:
        path = QStringLiteral(":/styles/windows8.qss");
        break;
    case Dark:
        path = QStringLiteral(":/styles/dark.qss");
        break;
    }

    QFile file(path);
    if (!file.open(QIODevice::ReadOnly | QIODevice::Text))
        return {};

    QTextStream stream(&file);
    return stream.readAll();
}
