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
#include <QFile>
#include <QFont>
#include <QSignalSpy>
#include <QTemporaryFile>
#include <QTest>
#include <QTextBlock>
#include <QTextCharFormat>
#include <QTextCursor>
#include <QTextDocument>
#include <QTextTable>

class TestDocumentEditor : public QObject
{
    Q_OBJECT

private slots:
    void testInitialState()
    {
        DocumentEditor editor;
        QVERIFY(editor.documentName().isEmpty());
        QVERIFY(!editor.isModified());
        QVERIFY(!editor.isReadOnlyFile());
        QCOMPARE(editor.zoomLevel(), 1.0);
        QCOMPARE(editor.lineCount(), 1);
        QCOMPARE(editor.wordCount(), 0);
    }

    void testDocumentName()
    {
        DocumentEditor editor;
        editor.setDocumentName(QStringLiteral("/tmp/test.xaml"));
        QCOMPARE(editor.documentName(), QStringLiteral("/tmp/test.xaml"));
    }

    void testFileChangedSignal()
    {
        DocumentEditor editor;
        QSignalSpy spy(&editor, &DocumentEditor::modifiedChanged);
        QTextCursor cursor(editor.document());
        cursor.insertText(QStringLiteral("hello"));
        QCOMPARE(spy.count(), 1);
        QCOMPARE(spy.takeFirst().at(0).toBool(), true);
        QVERIFY(editor.isModified());
    }

    void testToggleBold()
    {
        DocumentEditor editor;
        QTextCursor cursor = editor.textCursor();
        cursor.insertText(QStringLiteral("hello world"));
        cursor.select(QTextCursor::Document);
        editor.setTextCursor(cursor);

        editor.toggleBold();
        QVERIFY(editor.textCursor().charFormat().fontWeight() >= QFont::Bold);

        editor.toggleBold();
        QVERIFY(editor.textCursor().charFormat().fontWeight() < QFont::Bold);
    }

    void testToggleItalic()
    {
        DocumentEditor editor;
        QTextCursor cursor = editor.textCursor();
        cursor.insertText(QStringLiteral("hello world"));
        cursor.select(QTextCursor::Document);
        editor.setTextCursor(cursor);

        editor.toggleItalic();
        QVERIFY(editor.textCursor().charFormat().fontItalic());

        editor.toggleItalic();
        QVERIFY(!editor.textCursor().charFormat().fontItalic());
    }

    void testToggleUnderline()
    {
        DocumentEditor editor;
        QTextCursor cursor = editor.textCursor();
        cursor.insertText(QStringLiteral("hello world"));
        cursor.select(QTextCursor::Document);
        editor.setTextCursor(cursor);

        editor.toggleUnderline();
        QVERIFY(editor.textCursor().charFormat().fontUnderline());

        editor.toggleUnderline();
        QVERIFY(!editor.textCursor().charFormat().fontUnderline());
    }

    void testToggleStrikethrough()
    {
        DocumentEditor editor;
        QTextCursor cursor = editor.textCursor();
        cursor.insertText(QStringLiteral("hello world"));
        cursor.select(QTextCursor::Document);
        editor.setTextCursor(cursor);

        editor.toggleStrikethrough();
        QVERIFY(editor.textCursor().charFormat().fontStrikeOut());

        editor.toggleStrikethrough();
        QVERIFY(!editor.textCursor().charFormat().fontStrikeOut());
    }

    void testToggleSubscript()
    {
        DocumentEditor editor;
        QTextCursor cursor = editor.textCursor();
        cursor.insertText(QStringLiteral("hello world"));
        cursor.select(QTextCursor::Document);
        editor.setTextCursor(cursor);

        editor.toggleSubscript();
        QCOMPARE(
            editor.textCursor().charFormat().verticalAlignment(), QTextCharFormat::AlignSubScript);

        editor.toggleSubscript();
        QCOMPARE(
            editor.textCursor().charFormat().verticalAlignment(), QTextCharFormat::AlignNormal);
    }

    void testToggleSuperscript()
    {
        DocumentEditor editor;
        QTextCursor cursor = editor.textCursor();
        cursor.insertText(QStringLiteral("hello world"));
        cursor.select(QTextCursor::Document);
        editor.setTextCursor(cursor);

        editor.toggleSuperscript();
        QCOMPARE(editor.textCursor().charFormat().verticalAlignment(),
            QTextCharFormat::AlignSuperScript);

        editor.toggleSuperscript();
        QCOMPARE(
            editor.textCursor().charFormat().verticalAlignment(), QTextCharFormat::AlignNormal);
    }

    void testSubscriptClearsSuperscript()
    {
        DocumentEditor editor;
        QTextCursor cursor = editor.textCursor();
        cursor.insertText(QStringLiteral("hello world"));
        cursor.select(QTextCursor::Document);
        editor.setTextCursor(cursor);

        editor.toggleSuperscript();
        editor.toggleSubscript();
        QCOMPARE(
            editor.textCursor().charFormat().verticalAlignment(), QTextCharFormat::AlignSubScript);
    }

    void testSuperscriptClearsSubscript()
    {
        DocumentEditor editor;
        QTextCursor cursor = editor.textCursor();
        cursor.insertText(QStringLiteral("hello world"));
        cursor.select(QTextCursor::Document);
        editor.setTextCursor(cursor);

        editor.toggleSubscript();
        editor.toggleSuperscript();
        QCOMPARE(editor.textCursor().charFormat().verticalAlignment(),
            QTextCharFormat::AlignSuperScript);
    }

    void testClearFormatting()
    {
        DocumentEditor editor;
        QTextCursor cursor = editor.textCursor();
        cursor.insertText(QStringLiteral("hello world"));
        cursor.select(QTextCursor::WordUnderCursor);
        editor.setTextCursor(cursor);

        editor.toggleBold();
        editor.toggleItalic();
        editor.clearFormatting();

        QTextCharFormat fmt = editor.textCursor().charFormat();
        QVERIFY(fmt.fontWeight() < QFont::Bold);
        QVERIFY(!fmt.fontItalic());
    }

    void testZoomLevel()
    {
        DocumentEditor editor;
        editor.setBaseFontPointSize(12);
        editor.setZoomLevel(2.0);
        QCOMPARE(editor.zoomLevel(), 2.0);

        // Zoom is clamped
        editor.setZoomLevel(10.0);
        QCOMPARE(editor.zoomLevel(), 5.0);

        editor.setZoomLevel(0.05);
        QCOMPARE(editor.zoomLevel(), 0.1);
    }

    void testZoomScalesPageGeometry()
    {
        DocumentEditor editor;
        editor.setPageWidth(400);
        editor.setPageHeight(300);
        editor.setPageMargins(QMarginsF(20, 20, 20, 20));

        QTextCursor cursor(editor.document());
        QTextCharFormat fmt;
        fmt.setFontPointSize(10);
        for (int i = 0; i < 100; ++i)
            cursor.insertText(QStringLiteral("line %1\n").arg(i), fmt);
        editor.refreshStats();

        const int pagesAt100 = editor.pageCount();
        QVERIFY(pagesAt100 > 1);
        QCOMPARE(editor.width(), 400);
        QVERIFY(editor.height() >= pagesAt100 * 300 - 1);

        // Pages scale with the zoom, like the ruler: display width and
        // sheet height double, while the logical page size does not.
        editor.setZoomLevel(2.0);
        QCOMPARE(editor.width(), 800);
        QCOMPARE(editor.pageWidth(), 400.0);
        QCOMPARE(editor.pageHeight(), 300.0);
        // Page count may differ by one at 200%: line heights round to
        // 15px at 100% vs 31px at 200%, and slack is no longer carried
        // across sheet boundaries (each page now starts at its top).
        QVERIFY(qAbs(editor.pageCount() - pagesAt100) <= 1);
        QVERIFY(editor.height() >= pagesAt100 * 600 - 1);

        // Zooming back restores the 100% geometry.
        editor.setZoomLevel(1.0);
        QCOMPARE(editor.width(), 400);
        QCOMPARE(editor.pageCount(), pagesAt100);
        QVERIFY(editor.height() >= pagesAt100 * 300 - 1);
    }

    void testWordCount()
    {
        DocumentEditor editor;
        QTextCursor cursor(editor.document());
        cursor.insertText(QStringLiteral("hello world foo bar"));
        editor.refreshStats();
        QCOMPARE(editor.wordCount(), 4);
    }

    void testLineCount()
    {
        DocumentEditor editor;
        QTextCursor cursor(editor.document());
        cursor.insertText(QStringLiteral("line1\nline2\nline3"));
        editor.refreshStats();
        QCOMPARE(editor.lineCount(), 3);
    }

    void testGoToLine()
    {
        DocumentEditor editor;
        QTextCursor cursor(editor.document());
        cursor.insertText(QStringLiteral("line1\nline2\nline3"));

        editor.goToLine(2);
        editor.refreshStats();
        QCOMPARE(editor.selectedLineNumber(), 2);
    }

    void testAlignment()
    {
        DocumentEditor editor;
        editor.setParagraphAlignment(Qt::AlignCenter);
        QCOMPARE(editor.textCursor().blockFormat().alignment(), Qt::AlignCenter);

        editor.setParagraphAlignment(Qt::AlignRight);
        QCOMPARE(editor.textCursor().blockFormat().alignment(), Qt::AlignRight);
    }

    void testIndentMoreLess()
    {
        DocumentEditor editor;
        int initial = editor.textCursor().blockFormat().indent();
        editor.indentMore();
        QCOMPARE(editor.textCursor().blockFormat().indent(), initial + 1);
        editor.indentLess();
        QCOMPARE(editor.textCursor().blockFormat().indent(), initial);
    }

    void testToggleBulletList()
    {
        DocumentEditor editor;
        editor.toggleBulletList();
        QVERIFY(editor.textCursor().block().textList() != nullptr);
        editor.toggleBulletList();
        QVERIFY(editor.textCursor().block().textList() == nullptr);
    }

    void testToggleNumberList()
    {
        DocumentEditor editor;
        editor.toggleNumberList();
        QVERIFY(editor.textCursor().block().textList() != nullptr);
        editor.toggleNumberList();
        QVERIFY(editor.textCursor().block().textList() == nullptr);
    }

    void testPageSize()
    {
        DocumentEditor editor;
        editor.setPageWidth(800);
        editor.setPageHeight(600);
        QCOMPARE(editor.pageWidth(), 800.0);
        QCOMPARE(editor.pageHeight(), 600.0);
    }

    void testPageMargins()
    {
        DocumentEditor editor;
        QMarginsF margins(50, 50, 50, 50);
        editor.setPageMargins(margins);
        QCOMPARE(editor.pageMargins().left(), 50.0);
        QCOMPARE(editor.pageMargins().top(), 50.0);
    }

    void testUpperCase()
    {
        DocumentEditor editor;
        QTextCursor cursor(editor.document());
        cursor.insertText(QStringLiteral("hello"));
        cursor.select(QTextCursor::WordUnderCursor);
        editor.toUpperCase();
        QCOMPARE(editor.toPlainText().trimmed(), QStringLiteral("HELLO"));
    }

    void testLowerCase()
    {
        DocumentEditor editor;
        QTextCursor cursor(editor.document());
        cursor.insertText(QStringLiteral("HELLO"));
        cursor.select(QTextCursor::WordUnderCursor);
        editor.toLowerCase();
        QCOMPARE(editor.toPlainText().trimmed(), QStringLiteral("hello"));
    }

    void testTextDirection()
    {
        DocumentEditor editor;
        editor.setTextDirection(Qt::RightToLeft);
        QCOMPARE(editor.textCursor().blockFormat().layoutDirection(), Qt::RightToLeft);
    }

    void testPageOrientationToggle()
    {
        DocumentEditor editor;
        qreal w = editor.pageWidth();
        qreal h = editor.pageHeight();
        editor.togglePageOrientation();
        QCOMPARE(editor.pageWidth(), h);
        QCOMPARE(editor.pageHeight(), w);
    }

    void testFailedLoadPreservesContent()
    {
        DocumentEditor editor;
        QTextCursor cursor(editor.document());
        cursor.insertText(QStringLiteral("unsaved edits that must survive"));

        QString errorDetail;
        QVERIFY(!editor.loadFromFile(QStringLiteral("nonexistent.docx"), &errorDetail));
        // Failed load/revert must leave the current content untouched.
        QCOMPARE(editor.toPlainText(), QStringLiteral("unsaved edits that must survive"));

        // Corrupt .docx bytes: the converter fails and the prior content stays.
        const QString path = QDir::tempPath() +
            QStringLiteral("/doceditor_corrupt_%1.docx")
                .arg(QUuid::createUuid().toString(QUuid::WithoutBraces));
        {
            QFile corrupt(path);
            QVERIFY(corrupt.open(QIODevice::WriteOnly | QIODevice::Truncate));
            corrupt.write(QByteArrayLiteral("this is definitely not a zip file"));
            corrupt.close();
        }

        QString err2;
        QVERIFY(!editor.loadFromFile(path, &err2));
        QCOMPARE(editor.toPlainText(), QStringLiteral("unsaved edits that must survive"));
        QFile::remove(path);
    }

    void testFindWord()
    {
        DocumentEditor editor;
        QTextCursor cursor = editor.textCursor();
        cursor.insertText(QStringLiteral("hello world hello"));
        cursor.setPosition(0);
        editor.setTextCursor(cursor);

        QTextCursor found = editor.findWord(QStringLiteral("world"));
        QVERIFY(!found.isNull());
        QCOMPARE(found.selectedText(), QStringLiteral("world"));
    }

    void testSaveAndLoadXaml()
    {
        DocumentEditor editor;
        QTextCursor cursor(editor.document());
        cursor.insertText(QStringLiteral("Hello XAML"));

        QTemporaryFile tmpFile;
        QVERIFY(tmpFile.open());
        QString path = tmpFile.fileName() + QStringLiteral(".xaml");
        tmpFile.close();

        QVERIFY(editor.saveToFile(path));
        QVERIFY(editor.isModified() == false);

        DocumentEditor editor2;
        QVERIFY(editor2.loadFromFile(path));
        QCOMPARE(editor2.toPlainText().trimmed(), QStringLiteral("Hello XAML"));

        QFile::remove(path);
    }

    void testSaveAndLoadTxt()
    {
        DocumentEditor editor;
        QTextCursor cursor(editor.document());
        cursor.insertText(QStringLiteral("Hello Text"));

        QTemporaryFile tmpFile;
        QVERIFY(tmpFile.open());
        QString path = tmpFile.fileName() + QStringLiteral(".txt");
        tmpFile.close();

        QVERIFY(editor.saveToFile(path));

        DocumentEditor editor2;
        QVERIFY(editor2.loadFromFile(path));
        QCOMPARE(editor2.toPlainText().trimmed(), QStringLiteral("Hello Text"));

        QFile::remove(path);
    }

    void testSaveToFileCanSkipRenamingDocument()
    {
        // "Save a copy" must leave the editor pointing at the original file
        // and keep its modified state.
        DocumentEditor editor;
        QTextCursor cursor(editor.document());
        cursor.insertText(QStringLiteral("original content"));
        editor.setDocumentName(QStringLiteral("/tmp/opencode_original_target.xaml"));
        QVERIFY(editor.isModified());

        QTemporaryFile tmpFile;
        QVERIFY(tmpFile.open());
        const QString copyPath = tmpFile.fileName() + QStringLiteral(".xaml");
        tmpFile.close();

        QVERIFY(editor.saveToFile(copyPath, /*updateDocumentName=*/false));
        QCOMPARE(editor.documentName(), QStringLiteral("/tmp/opencode_original_target.xaml"));

        QFile::remove(copyPath);
    }

    void testSaveToFileUpdatesDocumentByDefault()
    {
        DocumentEditor editor;
        QTextCursor cursor(editor.document());
        cursor.insertText(QStringLiteral("content"));

        QTemporaryFile tmpFile;
        QVERIFY(tmpFile.open());
        const QString path = tmpFile.fileName() + QStringLiteral(".txt");
        tmpFile.close();

        QVERIFY(editor.saveToFile(path));
        QCOMPARE(editor.documentName(), path);
        QVERIFY(!editor.isModified());

        QFile::remove(path);
    }

    void testMultipageOverflow()
    {
        DocumentEditor editor;
        editor.setPageWidth(400);
        editor.setPageHeight(300);
        editor.setPageMargins(QMarginsF(20, 20, 20, 20));

        QTextCursor cursor(editor.document());
        for (int i = 0; i < 100; ++i)
            cursor.insertText(QStringLiteral("line %1\n").arg(i));
        editor.refreshStats();

        QVERIFY(editor.pageCount() > 1);
        // The widget grows to at least the stacked sheets.
        QVERIFY(editor.height() >= editor.pageCount() * 300 - 1);
        QVERIFY(editor.width() == 400);
    }

    void testCurrentAndGoToPage()
    {
        DocumentEditor editor;
        editor.setPageWidth(400);
        editor.setPageHeight(300);
        editor.setPageMargins(QMarginsF(20, 20, 20, 20));

        QTextCursor cursor(editor.document());
        for (int i = 0; i < 100; ++i)
            cursor.insertText(QStringLiteral("line %1\n").arg(i));
        editor.refreshStats();
        QVERIFY(editor.pageCount() > 2);

        editor.goToPage(1);
        QCOMPARE(editor.currentPage(), 1);
        QCOMPARE(editor.textCursor().blockNumber(), 0);

        editor.goToPage(2);
        QCOMPARE(editor.currentPage(), 2);
        QVERIFY(editor.textCursor().blockNumber() > 0);

        // Out-of-range pages clamp.
        editor.goToPage(9999);
        QCOMPARE(editor.currentPage(), editor.pageCount());
    }

    void testInsertPageBreak()
    {
        DocumentEditor editor;
        QTextCursor cursor(editor.document());
        cursor.insertText(QStringLiteral("page one"));
        editor.setTextCursor(cursor);

        editor.insertPageBreak();
        QTextCursor after = editor.textCursor();
        after.insertText(QStringLiteral("page two"));
        editor.setTextCursor(after);
        editor.refreshStats();

        QCOMPARE(editor.document()->blockCount(), 2);
        const QTextBlock second = editor.document()->findBlockByNumber(1);
        QVERIFY(second.isValid());
        QCOMPARE(second.text(), QStringLiteral("page two"));
        QVERIFY(second.blockFormat().pageBreakPolicy() & QTextFormat::PageBreak_AlwaysBefore);
        QVERIFY(editor.pageCount() >= 2);
        QCOMPARE(editor.currentPage(), 2);
    }

    void testEnterAfterPageBreakDoesNotForceNewPage()
    {
        DocumentEditor editor;
        editor.show();
        QTextCursor cursor(editor.document());
        cursor.insertText(QStringLiteral("page one"));
        editor.setTextCursor(cursor);
        editor.insertPageBreak();
        QTextCursor after = editor.textCursor();
        after.insertText(QStringLiteral("page two"));
        editor.setTextCursor(after);

        // Pressing Enter after the break paragraph must not propagate
        // PageBreak_AlwaysBefore to the new paragraph (Qt copies block
        // formats on split).
        QTest::keyClick(&editor, Qt::Key_Return);
        QTextCursor next = editor.textCursor();
        next.insertText(QStringLiteral("still page two"));
        editor.setTextCursor(next);
        editor.refreshStats();

        const QTextBlock third = editor.document()->findBlockByNumber(2);
        QVERIFY(third.isValid());
        QCOMPARE(third.text(), QStringLiteral("still page two"));
        QVERIFY(!(third.blockFormat().pageBreakPolicy() & QTextFormat::PageBreak_AlwaysBefore));
        QCOMPARE(editor.pageCount(), 2);
    }

    void testPageBreakSurvivesXamlRoundTripInEditor()
    {
        DocumentEditor editor;
        QTextCursor cursor(editor.document());
        cursor.insertText(QStringLiteral("first"));
        editor.setTextCursor(cursor);
        editor.insertPageBreak();
        QTextCursor after = editor.textCursor();
        after.insertText(QStringLiteral("second"));
        editor.setTextCursor(after);

        QTemporaryFile tmpFile;
        QVERIFY(tmpFile.open());
        const QString path = tmpFile.fileName() + QStringLiteral(".xaml");
        tmpFile.close();
        QVERIFY(editor.saveToFile(path));

        DocumentEditor editor2;
        QVERIFY(editor2.loadFromFile(path));
        const QTextBlock second = editor2.document()->findBlockByNumber(1);
        QVERIFY(second.isValid());
        QVERIFY(second.blockFormat().pageBreakPolicy() & QTextFormat::PageBreak_AlwaysBefore);
        QVERIFY(editor2.pageCount() >= 2);

        QFile::remove(path);
    }

    void testPageSizeChangeRepaginates()
    {
        DocumentEditor editor;
        editor.setPageMargins(QMarginsF(20, 20, 20, 20));
        QTextCursor cursor(editor.document());
        for (int i = 0; i < 40; ++i)
            cursor.insertText(QStringLiteral("row %1\n").arg(i));
        editor.refreshStats();
        const int before = editor.pageCount();

        editor.setPageHeight(200);
        editor.refreshStats();
        QVERIFY(editor.pageCount() > before);
        QVERIFY(editor.height() >= editor.pageCount() * 200 - 1);
    }

    void testPageBackground()
    {
        DocumentEditor editor;
        QColor bg(Qt::yellow);
        editor.setPageBackground(bg);
        QCOMPARE(editor.pageBackground(), bg);
    }

    void testZoomScalesExplicitFontSizes()
    {
        DocumentEditor editor;

        // Insert text with an explicit font size, then zoom and confirm the
        // run actually grows (previously setZoomLevel left formatted text
        // untouched).
        QTextCursor cursor(editor.document());
        QTextCharFormat fmt;
        fmt.setFontPointSize(10);
        cursor.insertText(QStringLiteral("zoom me"), fmt);

        editor.setZoomLevel(2.0);
        QCOMPARE(editor.zoomLevel(), 2.0);

        bool foundScaled = false;
        for (QTextBlock block = editor.document()->begin(); block.isValid(); block = block.next())
        {
            for (QTextBlock::iterator it = block.begin(); !it.atEnd(); ++it)
            {
                if (it.fragment().charFormat().fontPointSize() > 10.0)
                    foundScaled = true;
            }
        }
        QVERIFY(foundScaled);

        // Zooming back down restores the original size.
        editor.setZoomLevel(1.0);
        bool foundOriginal = false;
        for (QTextBlock block = editor.document()->begin(); block.isValid(); block = block.next())
        {
            for (QTextBlock::iterator it = block.begin(); !it.atEnd(); ++it)
            {
                if (qAbs(it.fragment().charFormat().fontPointSize() - 10.0) < 0.01)
                    foundOriginal = true;
            }
        }
        QVERIFY(foundOriginal);
    }

    void testReadOnlyFile()
    {
        DocumentEditor editor;
        QTextCursor cursor(editor.document());
        cursor.insertText(QStringLiteral("Hello Read-Only"));

        QTemporaryFile tmpFile;
        QVERIFY(tmpFile.open());
        QString path = tmpFile.fileName() + QStringLiteral(".txt");
        tmpFile.close();

        QVERIFY(editor.saveToFile(path));
        QVERIFY(editor.saveToFile(path)); // writeable round trip is fine

        QFile::setPermissions(path,
            QFileDevice::ReadOwner | QFileDevice::ReadUser | QFileDevice::ReadGroup |
                QFileDevice::ReadOther);

        DocumentEditor editor2;
        QVERIFY(editor2.loadFromFile(path));
        QVERIFY(editor2.isReadOnlyFile());
        QVERIFY(editor2.isReadOnly());

        // Saving back to a read-only path must be refused.
        QVERIFY(!editor2.saveToFile(path));

        // Save As to a new writable path re-enables editing.
        QString path2 = path + QStringLiteral(".copy");
        QVERIFY(editor2.saveToFile(path2));
        editor2.setDocumentName(path2);
        QVERIFY(!editor2.isReadOnlyFile());
        QVERIFY(!editor2.isReadOnly());

        QFile::remove(path);
        QFile::remove(path2);
    }

    void testZoomScalesTableContent()
    {
        DocumentEditor editor;

        QTextCursor cursor(editor.document());
        QTextTable* table = cursor.insertTable(1, 1);
        QTextTableCell cell = table->cellAt(0, 0);
        QTextCursor cellCursor = cell.firstCursorPosition();
        QTextCharFormat fmt;
        fmt.setFontPointSize(10);
        cellCursor.insertText(QStringLiteral("table zoom"), fmt);

        editor.setZoomLevel(2.0);

        bool foundScaled = false;
        for (QTextBlock block = editor.document()->begin(); block.isValid(); block = block.next())
        {
            for (QTextBlock::iterator it = block.begin(); !it.atEnd(); ++it)
            {
                if (it.fragment().charFormat().fontPointSize() > 10.0)
                    foundScaled = true;
            }
        }
        QVERIFY(foundScaled);
    }

    void testInsertMarkdownProducesFormattedText()
    {
        DocumentEditor editor;

        QVERIFY(!editor.insertMarkdown(QString()));
        QVERIFY(editor.insertMarkdown(QStringLiteral("**bold** plain")));

        bool foundBold = false;
        bool foundPlain = false;
        for (QTextBlock block = editor.document()->begin(); block.isValid(); block = block.next())
        {
            for (QTextBlock::iterator it = block.begin(); !it.atEnd(); ++it)
            {
                const QString text = it.fragment().text();
                if (text == QStringLiteral("bold"))
                    foundBold = it.fragment().charFormat().font().weight() >= QFont::Bold;
                if (text == QStringLiteral(" plain"))
                    foundPlain = it.fragment().charFormat().font().weight() < QFont::Bold;
            }
        }
        QVERIFY(foundBold);
        QVERIFY(foundPlain);
    }

    void testInsertMergedHtmlTakesDestinationFormatting()
    {
        DocumentEditor editor;

        // Destination: 10pt red text at the cursor.
        QTextCursor cursor(editor.document());
        QTextCharFormat dest;
        dest.setFontPointSize(10);
        dest.setForeground(QColor(Qt::red));
        cursor.setCharFormat(dest);
        editor.setTextCursor(cursor);

        QVERIFY(!editor.insertMergedHtml(QString()));
        QVERIFY(editor.insertMergedHtml(QStringLiteral(
            "<span style=\"font-size:20pt; color:#0000ff;\"><b>merged</b></span>")));

        bool found = false;
        for (QTextBlock block = editor.document()->begin(); block.isValid(); block = block.next())
        {
            for (QTextBlock::iterator it = block.begin(); !it.atEnd(); ++it)
            {
                if (it.fragment().text() != QStringLiteral("merged"))
                    continue;
                found = true;
                const QTextCharFormat fmt = it.fragment().charFormat();
                // Source 20pt blue is replaced by destination 10pt red,
                // while bold survives the merge.
                QVERIFY2(qAbs(fmt.fontPointSize() - 10.0) < 0.5,
                    "merged run should take destination point size");
                QCOMPARE(fmt.foreground().color(), QColor(Qt::red));
                QVERIFY(fmt.font().weight() >= QFont::Bold);
            }
        }
        QVERIFY(found);
    }
};

QTEST_MAIN(TestDocumentEditor)
#include "test_DocumentEditor.moc"
