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
** 51 Franklin Street, Fifth Floor, Boston, MA 02110 USA.
**
****************************************************************************/
#include <QBuffer>
#include <QColor>
#include <QFile>
#include <QImage>
#include <QMarginsF>
#include <QTest>
#include <QTextBlockFormat>
#include <QTextCharFormat>
#include <QTextCursor>
#include <QTextDocument>
#include <QTextList>
#include <QTextListFormat>
#include <QTextTable>

#include "converters/OdtConverter.h"

class TestOdtConverter : public QObject
{
    Q_OBJECT

private:
    static int countImageFragments(QTextDocument* doc)
    {
        int count = 0;
        for (QTextBlock block = doc->begin(); block.isValid(); block = block.next())
        {
            for (QTextBlock::iterator it = block.begin(); !it.atEnd(); ++it)
            {
                if (it.fragment().charFormat().isImageFormat())
                    ++count;
            }
        }
        return count;
    }

    static bool findFirstTableHasCellText(QTextDocument* doc, const QString& expected)
    {
        for (QTextBlock block = doc->begin(); block.isValid(); block = block.next())
        {
            QTextFrame* frame = doc->frameAt(block.position());
            while (frame)
            {
                if (QTextTable* table = qobject_cast<QTextTable*>(frame))
                {
                    for (int row = 0; row < table->rows(); ++row)
                    {
                        for (int col = 0; col < table->columns(); ++col)
                        {
                            QTextCursor cellCursor = table->cellAt(row, col).firstCursorPosition();
                            if (cellCursor.block().text().contains(expected))
                                return true;
                        }
                    }
                    return false;
                }
                frame = frame->parentFrame();
            }
        }
        return false;
    }

private slots:
    void testSaveAndLoadRoundTrip()
    {
        QTextDocument doc;
        doc.setPageSize(QSizeF(816, 1056));

        QTextCursor cursor(&doc);
        cursor.insertText(QStringLiteral("Hello ODT world"));

        cursor.insertBlock();
        QTextBlockFormat bf;
        bf.setAlignment(Qt::AlignCenter);
        cursor.setBlockFormat(bf);
        cursor.insertText(QStringLiteral("Centered line"));

        cursor.insertBlock();
        QTextBlockFormat leftFmt;
        leftFmt.setAlignment(Qt::AlignLeft);
        cursor.setBlockFormat(leftFmt);
        QTextCharFormat bold;
        bold.setFontWeight(QFont::Bold);
        cursor.insertText(QStringLiteral("Bold text"), bold);

        cursor.insertBlock();
        QTextBlockFormat leftFmt2;
        leftFmt2.setAlignment(Qt::AlignLeft);
        cursor.setBlockFormat(leftFmt2);
        QTextCharFormat italic;
        italic.setFontItalic(true);
        cursor.insertText(QStringLiteral("Italic text"), italic);

        QMarginsF margins(96, 96, 96, 96);
        QByteArray odt = OdtConverter::saveToOdt(&doc, margins);
        QVERIFY(!odt.isEmpty());

        QTextDocument loaded;
        QMarginsF outMargins;
        QColor outBg;
        QVERIFY(OdtConverter::loadFromOdt(odt, &loaded, outMargins, outBg));

        QString loadedText = loaded.toPlainText();
        QVERIFY(loadedText.contains(QStringLiteral("Hello ODT world")));
        QVERIFY(loadedText.contains(QStringLiteral("Centered line")));
        QVERIFY(loadedText.contains(QStringLiteral("Bold text")));
        QVERIFY(loadedText.contains(QStringLiteral("Italic text")));
    }

    void testPageBreakRoundTrip()
    {
        QTextDocument doc;
        doc.setPageSize(QSizeF(816, 1056));
        QTextCursor cursor(&doc);
        cursor.insertText(QStringLiteral("page one"));
        cursor.insertBlock();
        QTextBlockFormat bf;
        bf.setAlignment(Qt::AlignLeft);
        bf.setPageBreakPolicy(QTextFormat::PageBreak_AlwaysBefore);
        cursor.setBlockFormat(bf);
        cursor.insertText(QStringLiteral("page two"));

        QMarginsF margins(96, 96, 96, 96);
        QByteArray odt = OdtConverter::saveToOdt(&doc, margins);
        QVERIFY(!odt.isEmpty());

        QTextDocument loaded;
        QMarginsF outMargins;
        QColor outBg;
        QVERIFY(OdtConverter::loadFromOdt(odt, &loaded, outMargins, outBg));
        QCOMPARE(loaded.blockCount(), 2);
        const QTextBlock second = loaded.findBlockByNumber(1);
        QVERIFY(second.isValid());
        QCOMPARE(second.text(), QStringLiteral("page two"));
        QVERIFY(second.blockFormat().pageBreakPolicy() & QTextFormat::PageBreak_AlwaysBefore);
    }

    void testEmptyDocumentSaves()
    {
        QTextDocument doc;
        QMarginsF margins(96, 96, 96, 96);
        QByteArray odt = OdtConverter::saveToOdt(&doc, margins);
        QVERIFY(!odt.isEmpty());

        QTextDocument loaded;
        QMarginsF outMargins;
        QColor outBg;
        QVERIFY(OdtConverter::loadFromOdt(odt, &loaded, outMargins, outBg));
    }

    void testTableRoundTrip()
    {
        QTextDocument doc;
        QTextCursor cursor(&doc);

        QTextTable* table = cursor.insertTable(2, 2);
        table->cellAt(0, 0).firstCursorPosition().insertText(QStringLiteral("cell A1"));
        table->cellAt(0, 1).firstCursorPosition().insertText(QStringLiteral("cell A2"));
        table->cellAt(1, 0).firstCursorPosition().insertText(QStringLiteral("cell B1"));
        table->cellAt(1, 1).firstCursorPosition().insertText(QStringLiteral("cell B2"));

        QMarginsF margins(96, 96, 96, 96);
        QByteArray odt = OdtConverter::saveToOdt(&doc, margins);
        QVERIFY(!odt.isEmpty());

        QTextDocument loaded;
        QMarginsF outMargins;
        QColor outBg;
        QVERIFY(OdtConverter::loadFromOdt(odt, &loaded, outMargins, outBg));

        QVERIFY(findFirstTableHasCellText(&loaded, QStringLiteral("cell A1")));
        QVERIFY(findFirstTableHasCellText(&loaded, QStringLiteral("cell B2")));
    }

    void testImageRoundTrip()
    {
        QTextDocument doc;
        QTextCursor cursor(&doc);

        QImage img(20, 20, QImage::Format_ARGB32);
        img.fill(Qt::red);
        QByteArray ba;
        QBuffer buf(&ba);
        buf.open(QIODevice::WriteOnly);
        img.save(&buf, "PNG");

        const QString resourceName = QStringLiteral("odt_test_image");
        doc.addResource(QTextDocument::ImageResource, QUrl(resourceName), ba);

        QTextImageFormat imgFmt;
        imgFmt.setName(resourceName);
        imgFmt.setWidth(48);
        imgFmt.setHeight(48);
        cursor.insertImage(imgFmt);

        QVERIFY(countImageFragments(&doc) == 1);

        QMarginsF margins(96, 96, 96, 96);
        QByteArray odt = OdtConverter::saveToOdt(&doc, margins);
        QVERIFY(!odt.isEmpty());

        QTextDocument loaded;
        QMarginsF outMargins;
        QColor outBg;
        QVERIFY(OdtConverter::loadFromOdt(odt, &loaded, outMargins, outBg));

        QVERIFY(countImageFragments(&loaded) == 1);
    }

    void testMalformedInputRejected()
    {
        QTextDocument doc;
        QMarginsF margins(96, 96, 96, 96);
        QColor outBg;

        // Not a ZIP at all.
        QVERIFY(
            !OdtConverter::loadFromOdt(QByteArrayLiteral("not an odt file"), &doc, margins, outBg));

        // Empty data.
        QVERIFY(!OdtConverter::loadFromOdt(QByteArray(), &doc, margins, outBg));

        // Truncated / garbage ZIP-like data.
        QVERIFY(!OdtConverter::loadFromOdt(
            QByteArrayLiteral("PK\x03\x04garbage"), &doc, margins, outBg));

        // ZIP but missing content.xml: a zip with just one text file.
        // Build a minimal invalid zip manually (local file header + central dir
        // are malformed/truncated so miniz will reject it).
        QByteArray badZip;
        badZip.append("PK\x03\x04"); // local file header signature
        badZip.append("\x14\x00"); // version needed to extract
        badZip.append("\x00\x00"); // general purpose bit flag
        badZip.append("\x00\x00"); // compression method (none)
        badZip.append("\x00\x00\x00\x00"); // last mod time/date
        badZip.append("\x00\x00\x00\x00"); // crc-32
        badZip.append("\x00\x00\x00\x00"); // compressed size
        badZip.append("\x00\x00\x00\x00"); // uncompressed size
        badZip.append("\x04\x00"); // file name length
        badZip.append("\x00\x00"); // extra field length
        badZip.append("readme"); // file name (4 bytes)
        badZip.append(QByteArray(4096, '\x00')); // padding to make it look like a body
        QVERIFY(!OdtConverter::loadFromOdt(badZip, &doc, margins, outBg));
    }

    void testRealWorldStylesFixture()
    {
        QFile file(QStringLiteral(ODT_FIXTURE_DIR) + QStringLiteral("/realworld.odt"));
        QVERIFY(file.open(QIODevice::ReadOnly));
        QTextDocument doc;
        QMarginsF margins;
        QColor bg;
        QVERIFY(OdtConverter::loadFromOdt(file.readAll(), &doc, margins, bg));

        auto fmtOf = [](QTextDocument* d, const QString& needle) {
            for (QTextBlock b = d->begin(); b.isValid(); b = b.next())
                for (auto it = b.begin(); !it.atEnd(); ++it)
                    if (it.fragment().text().contains(needle))
                        return it.fragment().charFormat();
            return QTextCharFormat();
        };
        // Heading_1 from office:styles: 18pt bold #1F497D.
        const QTextCharFormat head = fmtOf(&doc, QStringLiteral("Fixture Heading"));
        QVERIFY(head.fontWeight() == QFont::Bold);
        QCOMPARE(head.fontPointSize(), 18.0);
        QCOMPARE(head.foreground().color().name(), QStringLiteral("#1f497d"));
        // Automatic text style T1.
        const QTextCharFormat styled = fmtOf(&doc, QStringLiteral("StyledRun"));
        QVERIFY(styled.fontWeight() == QFont::Bold);
        QVERIFY(styled.fontItalic());
        QCOMPARE(styled.fontPointSize(), 14.0);
        QCOMPARE(styled.foreground().color().name(), QStringLiteral("#ff0000"));
        // Centered automatic paragraph style P1.
        bool centered = false;
        for (QTextBlock b = doc.begin(); b.isValid(); b = b.next())
            if (b.text().contains(QStringLiteral("CenteredPara")))
                centered = b.blockFormat().alignment() == Qt::AlignCenter;
        QVERIFY(centered);
        // Link text preserved with href; text:s expands to 3 spaces.
        QCOMPARE(fmtOf(&doc, QStringLiteral("LinkText")).anchorHref(),
            QStringLiteral("https://example.com/"));
        QVERIFY(doc.toPlainText().contains(QStringLiteral("   spaced")));
        // List items are a real QTextList with T2 formatting on ItemOne.
        bool inList = false;
        for (QTextBlock b = doc.begin(); b.isValid(); b = b.next())
            if (b.text().contains(QStringLiteral("ItemOne")) && b.textList())
                inList = true;
        QVERIFY(inList);
        QVERIFY(fmtOf(&doc, QStringLiteral("ItemOne")).fontUnderline());
        // Merged table cell: WideCell spans 2 columns; repeated cells exist.
        QVERIFY(findFirstTableHasCellText(&doc, QStringLiteral("WideCell")));
        QVERIFY(findFirstTableHasCellText(&doc, QStringLiteral("Repeated")));
    }

    void testOdtFormattingRoundTrip()
    {
        // Direct char formatting must survive save->load with values, not
        // just text presence (regression guard for the style engine).
        QTextDocument doc;
        QTextCursor cursor(&doc);
        QTextCharFormat cf;
        cf.setFontWeight(QFont::Bold);
        cf.setFontItalic(true);
        cf.setFontPointSize(15.0);
        cf.setFontFamilies({QStringLiteral("Calibri")});
        cf.setForeground(QColor(QStringLiteral("#123456")));
        cf.setBackground(QColor(QStringLiteral("#fedcba")));
        cf.setFontUnderline(true);
        cf.setFontStrikeOut(true);
        cf.setVerticalAlignment(QTextCharFormat::AlignSuperScript);
        cursor.insertText(QStringLiteral("FancyRun"), cf);
        QMarginsF m(96, 96, 96, 96);
        const QByteArray odt = OdtConverter::saveToOdt(&doc, m);
        QVERIFY(!odt.isEmpty());
        QTextDocument loaded;
        QMarginsF om;
        QColor bg;
        QVERIFY(OdtConverter::loadFromOdt(odt, &loaded, om, bg));
        QTextCharFormat got;
        for (QTextBlock b = loaded.begin(); b.isValid(); b = b.next())
            for (auto it = b.begin(); !it.atEnd(); ++it)
                if (it.fragment().text().contains(QStringLiteral("FancyRun")))
                    got = it.fragment().charFormat();
        QVERIFY(got.fontWeight() == QFont::Bold);
        QVERIFY(got.fontItalic());
        QCOMPARE(got.fontPointSize(), 15.0);
        QCOMPARE(got.foreground().color().name(), QStringLiteral("#123456"));
        QCOMPARE(got.background().color().name(), QStringLiteral("#fedcba"));
        QVERIFY(got.fontUnderline());
        QVERIFY(got.fontStrikeOut());
        QCOMPARE(got.verticalAlignment(), QTextCharFormat::AlignSuperScript);
        QVERIFY(got.fontFamilies().toStringList().contains(QStringLiteral("Calibri")));
    }

    void testLibreOfficeFixtureLoads()
    {
        // Genuine LibreOffice-saved ODT (see test/generate_lo_fixtures.py).
        QFile file(QStringLiteral(ODT_FIXTURE_DIR) + QStringLiteral("/lo/feature.odt"));
        QVERIFY(file.open(QIODevice::ReadOnly));
        QTextDocument doc;
        QMarginsF margins;
        QColor bg;
        QVector<PageSection> sections;
        QVERIFY(OdtConverter::loadFromOdt(file.readAll(), &doc, margins, bg, &sections));
        QVERIFY(doc.toPlainText().contains(QStringLiteral("LO Feature Heading")));
        int listBlocks = 0;
        for (QTextBlock b = doc.begin(); b.isValid(); b = b.next())
            if (b.textList())
                ++listBlocks;
        QVERIFY(listBlocks >= 2);
        QCOMPARE(countImageFragments(&doc), 1);
        QVERIFY(findFirstTableHasCellText(&doc, QStringLiteral("WideHead")));
        QCOMPARE(sections.size(), 2);
        QCOMPARE(sections.at(0).background.name(), QStringLiteral("#ffffcc"));
        QVERIFY(sections.at(1).pageSize.width() > sections.at(1).pageSize.height());
        QVERIFY(sections.at(0).header != nullptr);
        QVERIFY(sections.at(0).header->toPlainText().contains(QStringLiteral("LO Header")));
    }

    void testMultiSectionFixture()
    {
        QFile file(QStringLiteral(ODT_FIXTURE_DIR) + QStringLiteral("/sections.odt"));
        QVERIFY(file.open(QIODevice::ReadOnly));
        QTextDocument doc;
        QMarginsF margins;
        QColor bg;
        QVector<PageSection> sections;
        QVERIFY(OdtConverter::loadFromOdt(file.readAll(), &doc, margins, bg, &sections));
        QCOMPARE(sections.size(), 2);
        QCOMPARE(sections.at(0).masterName, QStringLiteral("Default"));
        QVERIFY(sections.at(0).pageSize.height() > sections.at(0).pageSize.width());
        QVERIFY(sections.at(0).header != nullptr);
        QVERIFY(sections.at(0).header->toPlainText().contains(QStringLiteral("DefaultHeader")));
        QCOMPARE(sections.at(0).background.name(), QStringLiteral("#ffffcc"));
        QCOMPARE(sections.at(1).masterName, QStringLiteral("Master2"));
        QCOMPARE(sections.at(1).startBlock, 1);
        QVERIFY(sections.at(1).pageSize.width() > sections.at(1).pageSize.height());
        QVERIFY(sections.at(1).header != nullptr);
        QVERIFY(sections.at(1).header->toPlainText().contains(QStringLiteral("SecondHeader")));
        QVERIFY(!sections.at(1).backgroundImage.isEmpty());
        // Body page-number field is tagged for substitution.
        bool sawField = false;
        for (QTextBlock b = doc.begin(); b.isValid(); b = b.next())
            for (auto it = b.begin(); !it.atEnd(); ++it)
                if (it.fragment().charFormat().property(kPageFieldProperty).isValid())
                    sawField = true;
        QVERIFY(sawField);

        // Round-trip preserves sections.
        const QByteArray saved = OdtConverter::saveToOdt(&doc, margins, bg, &sections);
        QVERIFY(!saved.isEmpty());
        QTextDocument doc2;
        QMarginsF m2;
        QColor bg2;
        QVector<PageSection> sections2;
        QVERIFY(OdtConverter::loadFromOdt(saved, &doc2, m2, bg2, &sections2));
        QCOMPARE(sections2.size(), 2);
        QVERIFY(sections2.at(1).pageSize.width() > sections2.at(1).pageSize.height());
        QVERIFY(sections2.at(1).header != nullptr);
        QVERIFY(sections2.at(1).header->toPlainText().contains(QStringLiteral("SecondHeader")));
        QVERIFY(!sections2.at(1).backgroundImage.isEmpty());
        QCOMPARE(sections2.at(0).background.name(), QStringLiteral("#ffffcc"));
    }
};

QTEST_MAIN(TestOdtConverter)
#include "test_OdtConverter.moc"
