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

#include <QDialog>
#include <QList>

class QLabel;
class QListWidget;
class QLineEdit;
class QPushButton;
class SpellChecker;

class SpellCheckDialog : public QDialog
{
    Q_OBJECT

public:
    struct Replacement
    {
        QString original;
        QString replacement;
    };

    explicit SpellCheckDialog(
        SpellChecker* checker, const QStringList& misspelled, QWidget* parent = nullptr);

    QList<Replacement> replacements() const;

private:
    QLabel* m_wordLabel = nullptr;
    QListWidget* m_suggestionsList = nullptr;
    QLineEdit* m_replacementEdit = nullptr;
    SpellChecker* m_spellChecker = nullptr;
    QStringList m_misspelled;
    int m_currentIndex = 0;
    QList<Replacement> m_replacements;

    void showCurrentWord();
};
