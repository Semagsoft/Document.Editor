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

class QLineEdit;
class QCheckBox;
class QPushButton;

class FindDialog : public QDialog
{
    Q_OBJECT

public:
    explicit FindDialog(QWidget* parent = nullptr);

    QString searchText() const;
    bool matchCase() const;
    bool wholeWord() const;

signals:
    void findNext(const QString& text, bool matchCase, bool wholeWord);
    void findPrevious(const QString& text, bool matchCase, bool wholeWord);
    void searchTextChanged(const QString& text);

private:
    QLineEdit* m_searchEdit = nullptr;
    QCheckBox* m_matchCaseCheck = nullptr;
    QCheckBox* m_wholeWordCheck = nullptr;
};
