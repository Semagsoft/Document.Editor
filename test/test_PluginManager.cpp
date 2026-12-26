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
#include "plugins/IPlugin.h"
#include "plugins/PluginContext.h"
#include "plugins/PluginManager.h"
#include <QDir>
#include <QFile>
#include <QFileInfo>
#include <QLibrary>
#include <QSignalSpy>
#include <QTemporaryDir>
#include <QTest>

class TestPluginManager : public QObject
{
    Q_OBJECT

private:
    PluginManager* m_manager = nullptr;
    PluginContext* m_context = nullptr;

private slots:
    void initTestCase()
    {
        m_manager = new PluginManager(this);
        m_context = new PluginContext(this);
        m_manager->setContext(m_context);
        m_context->setPluginManager(m_manager);
    }

    void testInitialState()
    {
        QCOMPARE(m_manager->pluginCount(), 0);
        QVERIFY(m_manager->plugins().isEmpty());
        QVERIFY(m_manager->pluginNames().isEmpty());
        QVERIFY(m_manager->loadedPluginNames().isEmpty());
    }

    void testNoPluginsInitially()
    {
        QVERIFY(!m_manager->hasPlugin(QStringLiteral("nonexistent")));
        QCOMPARE(m_manager->pluginNames().size(), 0);
    }

    void testLoadFromEmptyDirectory()
    {
        // Loading from a directory with no shared libraries should be a no-op
        QTemporaryDir tempDir;
        QVERIFY(tempDir.isValid());

        m_manager->loadPlugins(tempDir.path());
        QCOMPARE(m_manager->pluginCount(), 0);
    }

    void testLoadFromNonexistentDirectory()
    {
        // Loading from a directory that doesn't exist should be a no-op
        m_manager->loadPlugins(QStringLiteral("/nonexistent/plugins/directory"));
        QCOMPARE(m_manager->pluginCount(), 0);
    }

    void testUnloadWithNoPlugins()
    {
        // Unloading with no plugins should not crash
        m_manager->unloadPlugins();
        QCOMPARE(m_manager->pluginCount(), 0);
    }

    void testPluginSignals()
    {
        QSignalSpy loadSpy(m_manager, &PluginManager::pluginLoaded);
        QSignalSpy unloadSpy(m_manager, &PluginManager::pluginUnloaded);
        QSignalSpy errorSpy(m_manager, &PluginManager::pluginError);

        Q_UNUSED(loadSpy);
        Q_UNUSED(unloadSpy);
        Q_UNUSED(errorSpy);

        // Verify signals are accessible
        QVERIFY(connect(m_manager, &PluginManager::pluginLoaded, this, [](const QString&) { }));
        QVERIFY(connect(m_manager, &PluginManager::pluginUnloaded, this, [](const QString&) { }));
        QVERIFY(connect(
            m_manager, &PluginManager::pluginError, this, [](const QString&, const QString&) { }));
    }

    void testMultipleLoadCalls()
    {
        // Calling load multiple times should not crash
        QTemporaryDir tempDir;
        QVERIFY(tempDir.isValid());

        m_manager->loadPlugins(tempDir.path());
        m_manager->loadPlugins(tempDir.path());
        m_manager->loadPlugins(tempDir.path());
        // Repeated loads from an empty dir should remain a no-op
        QCOMPARE(m_manager->pluginCount(), 0);
    }

    void testContextIsAccessible()
    {
        PluginContext* ctx = m_manager->context();
        QVERIFY(ctx != nullptr);
        QCOMPARE(ctx, m_context);
    }

    void testLoadRealPlugin()
    {
        QDir pluginDir(QStringLiteral(PLUGIN_FIXTURE_DIR));
        QVERIFY2(pluginDir.exists(),
            qPrintable(QStringLiteral("Plugin dir missing: ") + pluginDir.absolutePath()));

        QSignalSpy loadedSpy(m_manager, &PluginManager::pluginLoaded);
        QSignalSpy errorSpy(m_manager, &PluginManager::pluginError);

        m_manager->loadPlugins(pluginDir.path());

        QVERIFY(m_manager->hasPlugin(QStringLiteral("ExamplePlugin")));
        QVERIFY(m_manager->pluginNames().contains(QStringLiteral("ExamplePlugin")));
        QVERIFY(m_manager->loadedPluginNames().contains(QStringLiteral("ExamplePlugin")));
        QCOMPARE(errorSpy.count(), 0);
        QVERIFY(loadedSpy.count() >= 1);

        m_manager->unloadPlugins();
        QCOMPARE(m_manager->pluginCount(), 0);
    }

    void testMismatchedApiVersionRefused()
    {
        // A plugin whose metadata declares apiVersion 99 (IPlugin::InterfaceVersion
        // is 1) must be refused before any of its code runs. initialize() must
        // never be called, and the plugin must not appear in the loaded list.
        QTemporaryDir tempDir;
        QVERIFY(tempDir.isValid());

        QString srcPlugin = QStringLiteral(MISMATCHED_PLUGIN_PATH);
        QVERIFY2(QFile::exists(srcPlugin),
            qPrintable(QStringLiteral("Mismatched plugin missing: ") + srcPlugin));

        QString dstPlugin = tempDir.path() + QLatin1Char('/') + QFileInfo(srcPlugin).fileName();
        QVERIFY(QFile::copy(srcPlugin, dstPlugin));

        QSignalSpy errorSpy(m_manager, &PluginManager::pluginError);

        m_manager->loadPlugins(tempDir.path());

        QCOMPARE(m_manager->pluginCount(), 0);
        QVERIFY(m_manager->plugins().isEmpty());
        QVERIFY(m_manager->loadedPluginNames().isEmpty());
        QVERIFY(!m_manager->hasPlugin(QStringLiteral("MismatchedApiVersionPlugin")));
        QVERIFY(errorSpy.count() >= 1);

        // The error message should mention the API version mismatch.
        bool sawVersionError = false;
        for (int i = 0; i < errorSpy.count(); ++i)
        {
            QList<QVariant> args = errorSpy.at(i);
            if (args.size() >= 2)
            {
                QString error = args.at(1).toString();
                if (error.contains(QStringLiteral("API version"), Qt::CaseInsensitive))
                    sawVersionError = true;
            }
        }
        QVERIFY(sawVersionError);
    }
};

QTEST_MAIN(TestPluginManager)
#include "test_PluginManager.moc"
