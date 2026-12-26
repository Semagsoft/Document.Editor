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
#include "mainwindow/ThemeManager.h"
#include <QApplication>
#include <QSignalSpy>
#include <QTest>

class TestThemeManager : public QObject
{
    Q_OBJECT

private slots:
    void testDefaultTheme()
    {
        ThemeManager tm;
        QCOMPARE(tm.currentTheme(), ThemeManager::Office2010Blue);
    }

    void testSetTheme()
    {
        ThemeManager tm;
        tm.setTheme(ThemeManager::Windows8);
        QCOMPARE(tm.currentTheme(), ThemeManager::Windows8);

        tm.setTheme(ThemeManager::Office2010Black);
        QCOMPARE(tm.currentTheme(), ThemeManager::Office2010Black);
    }

    void testThemeChangedSignal()
    {
        ThemeManager tm;
        QSignalSpy spy(&tm, &ThemeManager::themeChanged);

        tm.setTheme(ThemeManager::Office2013);
        QCOMPARE(spy.count(), 1);
        QCOMPARE(spy.takeFirst().at(0).value<ThemeManager::Theme>(), ThemeManager::Office2013);

        tm.setTheme(ThemeManager::Office2010Blue);
        QCOMPARE(spy.count(), 1);
    }

    void testStylesheetResetOnMissingResource()
    {
        ThemeManager tm;
        qApp->setStyleSheet(QStringLiteral("QMainWindow { background-color: #ff00ff; }"));
        QVERIFY(!qApp->styleSheet().isEmpty());

        tm.setTheme(ThemeManager::Office2010Blue);
        QVERIFY(qApp->styleSheet().isEmpty());
    }
};

QTEST_MAIN(TestThemeManager)
#include "test_ThemeManager.moc"
