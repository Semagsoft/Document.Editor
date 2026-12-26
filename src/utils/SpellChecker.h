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
#pragma once

#include <QSet>
#include <QString>
#include <QStringList>

class SpellChecker
{
public:
    SpellChecker();

    // For tests: empty dictionaryPaths means "no system dictionary".
    // userDictionaryPath overrides the default user dictionary location.
    explicit SpellChecker(
        const QStringList& dictionaryPaths, const QString& userDictionaryPath = QString());

    bool isMisspelled(const QString& word) const;
    QStringList findMisspelled(const QString& text) const;
    QStringList suggestions(const QString& word) const;

    void addToUserDictionary(const QString& word);
    QStringList userDictionary() const;

    bool hasDictionary() const;

private:
    QSet<QString> m_dictionary;
    QSet<QString> m_userDictionary;
    QString m_userDictionaryPath;

    void loadSystemDictionary(const QStringList& candidates);
    void loadUserDictionary();
    void saveUserDictionary();
    QString cleanWord(const QString& word) const;
};
