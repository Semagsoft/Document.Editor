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
#include "editor/DocumentEditor.h"
#include "editor/DocumentManager.h"
#include "editor/DocumentTab.h"
#include <QFile>
#include <QMainWindow>
#include <QMdiArea>
#include <QMdiSubWindow>
#include <QScrollArea>
#include <QScrollBar>
#include <QSignalSpy>
#include <QTemporaryFile>
#include <QTest>
#include <QTextDocument>

class TestDocumentManager : public QObject
{
    Q_OBJECT

private:
    QMainWindow* m_mainWindow = nullptr;
    DocumentManager* m_manager = nullptr;
    QMdiArea* m_mdiArea = nullptr;

private slots:
    void initTestCase()
    {
        m_mainWindow = new QMainWindow();
        m_mdiArea = new QMdiArea(m_mainWindow);
        m_mainWindow->setCentralWidget(m_mdiArea);
        m_manager = new DocumentManager();
        m_manager->registerMdiArea(m_mdiArea, m_mainWindow);
        qRegisterMetaType<DocumentTab*>("DocumentTab*");
    }

    void cleanupTestCase()
    {
        delete m_manager;
        delete m_mainWindow;
    }

    void cleanup()
    {
        for (DocumentTab* tab : m_manager->allTabs())
            tab->editor()->setModified(false);
        m_manager->closeAllDocuments();
    }

    void testInitialState()
    {
        QCOMPARE(m_manager->tabCount(), 0);
        QVERIFY(m_manager->activeTab() == nullptr);
        QVERIFY(m_manager->activeEditor() == nullptr);
    }

    void testCreateDocument()
    {
        DocumentTab* tab = m_manager->createDocument();
        QVERIFY(tab != nullptr);
        QCOMPARE(m_manager->tabCount(), 1);
        QCOMPARE(m_manager->activeTab(), tab);
        QVERIFY(tab->editor() != nullptr);
    }

    void testRulerPinnedToViewportTop()
    {
        DocumentTab tab;
        tab.resize(1000, 700);
        tab.setRulerVisible(true);
        DocumentEditor* editor = tab.editor();
        editor->setPageWidth(1200);
        editor->setPageHeight(400);
        editor->setPageMargins(QMarginsF(40, 40, 40, 40));
        QTextCursor cursor(editor->document());
        for (int i = 0; i < 100; ++i)
            cursor.insertText(QStringLiteral("line %1\n").arg(i));
        editor->refreshStats();
        tab.show();
        QCoreApplication::processEvents();

        auto* scroll = tab.findChild<QScrollArea*>();
        QVERIFY(scroll != nullptr);
        RulerWidget* ruler = tab.ruler();
        QVERIFY(ruler->isVisible());
        QCOMPARE(ruler->height(), 24);

        auto rulerBottomPlusGap = [&]() {
            return ruler->mapToGlobal(QPoint(0, 0)).y() + ruler->height() + 12;
        };
        auto viewportTop = [&]() {
            return scroll->viewport()->mapToGlobal(QPoint(0, 0)).y();
        };
        // Pinned: the strip sits just above the viewport (12 px gap) and its
        // left edge aligns with the page's left edge.
        QCOMPARE(rulerBottomPlusGap(), viewportTop());
        QCOMPARE(ruler->mapToGlobal(QPoint(0, 0)).x(), editor->mapToGlobal(QPoint(0, 0)).x());

        // Scrolling down moves the pages, not the ruler.
        QScrollBar* vBar = scroll->verticalScrollBar();
        QVERIFY(vBar->maximum() > 0);
        vBar->setValue(vBar->maximum());
        QCoreApplication::processEvents();
        QCOMPARE(rulerBottomPlusGap(), viewportTop());
        QVERIFY(editor->mapToGlobal(QPoint(0, 0)).y() < viewportTop());

        // Page wider than the viewport: horizontal scrolling shifts the ruler
        // with the page.
        editor->setPageWidth(1200);
        tab.setRulerVisible(false);
        tab.setRulerVisible(true);
        QCoreApplication::processEvents();
        QTest::qWait(50);
        QScrollBar* hBar = scroll->horizontalScrollBar();
        scroll->updateGeometry();
        QCoreApplication::processEvents();
        if (hBar->maximum() > 0)
        {
            const int rulerXBefore = ruler->mapToGlobal(QPoint(0, 0)).x();
            hBar->setValue(50);
            QCoreApplication::processEvents();
            QCOMPARE(ruler->mapToGlobal(QPoint(0, 0)).x(), rulerXBefore - 50);
        }
        // Still pinned vertically.
        QCOMPARE(rulerBottomPlusGap(), viewportTop());

        tab.setRulerVisible(false);
        QCoreApplication::processEvents();
        QVERIFY(!ruler->isVisible());
    }

    void testCreateMultipleDocuments()
    {
        m_manager->createDocument(QStringLiteral("Doc1"));
        m_manager->createDocument(QStringLiteral("Doc2"));
        QCOMPARE(m_manager->tabCount(), 2);

        QList<DocumentTab*> tabs = m_manager->allTabs();
        QCOMPARE(tabs.size(), 2);
    }

    void testCloseDocument()
    {
        DocumentTab* tab = m_manager->createDocument();
        QCOMPARE(m_manager->tabCount(), 1);

        m_manager->closeDocument(tab);
        QCOMPARE(m_manager->tabCount(), 0);
    }

    void testCloseAllDocuments()
    {
        m_manager->createDocument();
        m_manager->createDocument();
        m_manager->createDocument();
        QCOMPARE(m_manager->tabCount(), 3);

        m_manager->closeAllDocuments();
        QCOMPARE(m_manager->tabCount(), 0);
    }

    void testActiveTab()
    {
        DocumentTab* tab1 = m_manager->createDocument(QStringLiteral("First"));
        DocumentTab* tab2 = m_manager->createDocument(QStringLiteral("Second"));
        Q_UNUSED(tab1);
        Q_UNUSED(tab2);

        QVERIFY(m_manager->activeTab() != nullptr);
        QCOMPARE(m_manager->tabCount(), 2);
    }

    void testActiveEditor()
    {
        m_manager->createDocument();
        DocumentEditor* editor = m_manager->activeEditor();
        QVERIFY(editor != nullptr);
        QVERIFY(qobject_cast<DocumentEditor*>(editor) != nullptr);
    }

    void testEditorInteraction()
    {
        DocumentTab* tab = m_manager->createDocument();
        DocumentEditor* editor = tab->editor();
        editor->textCursor().insertText(QStringLiteral("Hello World"));
        QCOMPARE(editor->toPlainText().trimmed(), QStringLiteral("Hello World"));
    }

    void testAllTabs()
    {
        m_manager->createDocument();
        m_manager->createDocument();
        m_manager->createDocument();

        QList<DocumentTab*> tabs = m_manager->allTabs();
        QCOMPARE(tabs.size(), 3);
    }

    void testSaveFileDirectly()
    {
        DocumentTab* tab = m_manager->createDocument();
        tab->editor()->textCursor().insertText(QStringLiteral("test"));

        QTemporaryFile tmp;
        QVERIFY(tmp.open());
        QString path = tmp.fileName() + QStringLiteral(".txt");
        tmp.close();

        QVERIFY(tab->editor()->saveToFile(path));
        QFile::remove(path);
    }

    void testSaveDocumentWithName()
    {
        DocumentTab* tab = m_manager->createDocument();
        tab->editor()->textCursor().insertText(QStringLiteral("content to save"));

        QTemporaryFile tmp;
        QVERIFY(tmp.open());
        QString path = tmp.fileName() + QStringLiteral(".xaml");
        tmp.close();

        // Give the tab a document name so saveDocument writes directly
        // (no save-as dialog needed).
        tab->setDocumentName(path);
        QVERIFY(m_manager->saveDocument(tab));
        QFile::remove(path);
    }

    void testSaveAllDocuments()
    {
        // Create tabs with document names so saveDocument writes directly
        // (no save-as dialog needed in headless mode).
        DocumentTab* tab1 = m_manager->createDocument(QStringLiteral("Doc 1"));
        Q_UNUSED(tab1);
        tab1->editor()->textCursor().insertText(QStringLiteral("content 1"));

        QTemporaryFile tmp1;
        QVERIFY(tmp1.open());
        QString path1 = tmp1.fileName() + QStringLiteral(".xaml");
        tmp1.close();
        tab1->setDocumentName(path1);

        DocumentTab* tab2 = m_manager->createDocument(QStringLiteral("Doc 2"));
        Q_UNUSED(tab2);
        tab2->editor()->textCursor().insertText(QStringLiteral("content 2"));

        QTemporaryFile tmp2;
        QVERIFY(tmp2.open());
        QString path2 = tmp2.fileName() + QStringLiteral(".xaml");
        tmp2.close();
        tab2->setDocumentName(path2);

        QCOMPARE(m_manager->tabCount(), 2);
        QVERIFY(m_manager->allTabs().first()->editor()->isModified());
        QVERIFY(m_manager->allTabs().at(1)->editor()->isModified());

        m_manager->saveAllDocuments();
        QVERIFY(!m_manager->allTabs().first()->editor()->isModified());
        QVERIFY(!m_manager->allTabs().at(1)->editor()->isModified());

        QFile::remove(path1);
        QFile::remove(path2);
    }

    void testCloseAllButCurrent()
    {
        DocumentTab* tab1 = m_manager->createDocument(QStringLiteral("First"));
        DocumentTab* tab2 = m_manager->createDocument(QStringLiteral("Second"));
        Q_UNUSED(tab1);
        Q_UNUSED(tab2);

        QCOMPARE(m_manager->tabCount(), 2);
        QCOMPARE(m_manager->activeTab(), tab2);

        m_manager->closeAllButCurrent();

        QCOMPARE(m_manager->tabCount(), 1);
        QCOMPARE(m_manager->activeTab(), tab2);
    }

    void testCloseAllButCurrentSingleTab()
    {
        DocumentTab* tab = m_manager->createDocument();
        Q_UNUSED(tab);

        QCOMPARE(m_manager->tabCount(), 1);
        m_manager->closeAllButCurrent();
        QCOMPARE(m_manager->tabCount(), 1);
    }

    void testTabAboutToCloseSignal()
    {
        QSignalSpy spy(m_manager, &DocumentManager::tabAboutToClose);

        DocumentTab* tab = m_manager->createDocument();
        QVERIFY(tab != nullptr);

        m_manager->closeDocument(tab);

        QCOMPARE(spy.count(), 1);
        QCOMPARE(spy.takeFirst().at(0).value<DocumentTab*>(), tab);
    }
};

QTEST_MAIN(TestDocumentManager)
#include "test_DocumentManager.moc"
