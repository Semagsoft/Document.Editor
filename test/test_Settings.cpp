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
#include "app/Settings.h"
#include <QFont>
#include <QRect>
#include <QSettings>
#include <QSignalSpy>
#include <QTemporaryDir>
#include <QTest>

class TestSettings : public QObject
{
    Q_OBJECT
    QTemporaryDir m_tempDir;

private slots:
    void initTestCase()
    {
        // Redirect QSettings so tests never touch the user's real config.
        QVERIFY(m_tempDir.isValid());
        QSettings::setPath(QSettings::IniFormat, QSettings::UserScope, m_tempDir.path());
        QSettings::setDefaultFormat(QSettings::IniFormat);
    }

    void testDefaults()
    {
        Settings s;
        QCOMPARE(s.startupMode(), 0);
        QCOMPARE(s.showStartupDialog(), true);
        QCOMPARE(s.checkForUpdatesOnStartup(), true);
        QCOMPARE(s.theme(), 0);
        QCOMPARE(s.enableGlass(), false);
        QCOMPARE(s.defaultFontSize(), 12);
        QCOMPARE(s.spellCheckEnabled(), false);
        QCOMPARE(s.tabPlacement(), 0);
        QCOMPARE(s.tabSizeMode(), 0);
        QCOMPARE(s.showRecentDocuments(), true);
        QCOMPARE(s.rulerMeasurement(), 0);
        QCOMPARE(s.ttsVoice(), 0);
        QCOMPARE(s.ttsSpeed(), 0);
        QCOMPARE(s.pluginsEnabled(), false);
        QCOMPARE(s.windowMaximized(), false);
        QVERIFY(s.recentFiles().isEmpty());
    }

    void testSetGet()
    {
        Settings s;
        QSignalSpy spy(&s, &Settings::settingsChanged);

        s.setStartupMode(1);
        QCOMPARE(s.startupMode(), 1);
        QCOMPARE(spy.count(), 1);

        s.setTheme(3);
        QCOMPARE(s.theme(), 3);
        QCOMPARE(spy.count(), 2);

        s.setShowRuler(false);
        QCOMPARE(s.showRuler(), false);
        QCOMPARE(spy.count(), 3);

        s.setDefaultFontSize(14);
        QCOMPARE(s.defaultFontSize(), 14);
        QCOMPARE(spy.count(), 4);

        s.setPluginsEnabled(true);
        QCOMPARE(s.pluginsEnabled(), true);
        QCOMPARE(spy.count(), 5);
    }

    void testRecentFiles()
    {
        Settings s;
        QVERIFY(s.recentFiles().isEmpty());

        s.addRecentFile(QStringLiteral("doc1.xaml"));
        QCOMPARE(s.recentFiles().size(), 1);
        QCOMPARE(s.recentFiles().first(), QStringLiteral("doc1.xaml"));

        s.addRecentFile(QStringLiteral("doc2.xaml"));
        QCOMPARE(s.recentFiles().size(), 2);
        QCOMPARE(s.recentFiles().first(), QStringLiteral("doc2.xaml"));

        s.addRecentFile(QStringLiteral("doc1.xaml"));
        QCOMPARE(s.recentFiles().size(), 2);
        QCOMPARE(s.recentFiles().first(), QStringLiteral("doc1.xaml"));

        s.clearRecentFiles();
        QVERIFY(s.recentFiles().isEmpty());
    }

    void testRecentFilesPersistedImmediately()
    {
        {
            Settings s;
            s.addRecentFile(QStringLiteral("persist_check.xaml"));
        }

        Settings s2;
        QVERIFY(s2.recentFiles().contains(QStringLiteral("persist_check.xaml")));
    }

    void testShowStatusBarDefaultsAndPersistence()
    {
        {
            Settings s;
            QCOMPARE(s.showStatusBar(), true);
            s.setShowStatusBar(false);
            s.save();
        }

        Settings s2;
        QCOMPARE(s2.showStatusBar(), false);
    }

    void testWindowGeometry()
    {
        Settings s;
        QSignalSpy spy(&s, &Settings::settingsChanged);

        QRect geom(50, 50, 800, 600);
        s.setWindowGeometry(geom);
        QCOMPARE(s.windowGeometry(), geom);
        QCOMPARE(spy.count(), 1);

        s.setWindowMaximized(true);
        QCOMPARE(s.windowMaximized(), true);
        QCOMPARE(spy.count(), 2);
    }
};

QTEST_MAIN(TestSettings)
#include "test_Settings.moc"
