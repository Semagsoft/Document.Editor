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
#include "utils/SpellChecker.h"
#include <QFile>
#include <QTemporaryDir>
#include <QTest>

class TestSpellChecker : public QObject
{
    Q_OBJECT

private slots:
    void testNoDictionary()
    {
        SpellChecker sc {QStringList()};
        QVERIFY(!sc.hasDictionary());
        QVERIFY(sc.suggestions(QStringLiteral("hello")).isEmpty());
        QVERIFY(!sc.isMisspelled(QStringLiteral("hello")));
    }

    void testWithDictionary()
    {
        QTemporaryDir dir;
        QVERIFY(dir.isValid());
        QString wordsPath = dir.path() + QStringLiteral("/words.txt");
        {
            QFile file(wordsPath);
            QVERIFY(file.open(QIODevice::WriteOnly | QIODevice::Text));
            file.write("hello\nworld\nquick\nbrown\n");
        }

        SpellChecker sc(QStringList {wordsPath}, dir.path() + QStringLiteral("/user.txt"));
        QVERIFY(sc.hasDictionary());
        QVERIFY(!sc.isMisspelled(QStringLiteral("hello")));
        QVERIFY(sc.isMisspelled(QStringLiteral("hellozzz")));
        QVERIFY(sc.suggestions(QStringLiteral("helllo")).contains(QStringLiteral("hello")));
    }

    void testAddToUserDictionary()
    {
        QTemporaryDir dir;
        QVERIFY(dir.isValid());
        SpellChecker sc {QStringList(), dir.path() + QStringLiteral("/user.txt")};

        sc.addToUserDictionary(QStringLiteral("testword"));
        QVERIFY(sc.userDictionary().contains(QStringLiteral("testword")));

        sc.addToUserDictionary(QStringLiteral("ANOTHER"));
        QVERIFY(sc.userDictionary().contains(QStringLiteral("another")));
    }

    void testEmptyTextFindMisspelled()
    {
        SpellChecker sc {QStringList()};
        QStringList result = sc.findMisspelled(QString());
        QVERIFY(result.isEmpty());

        result = sc.findMisspelled(QStringLiteral("   "));
        QVERIFY(result.isEmpty());
    }
};

QTEST_MAIN(TestSpellChecker)
#include "test_SpellChecker.moc"
