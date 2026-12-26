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
#include "FindDialog.h"

#include <QCheckBox>
#include <QHBoxLayout>
#include <QLabel>
#include <QLineEdit>
#include <QPushButton>
#include <QVBoxLayout>

FindDialog::FindDialog(QWidget* parent) : QDialog(parent)
{
    setWindowTitle(tr("Find"));
    setFixedSize(380, 200);

    auto* layout = new QVBoxLayout(this);

    auto* searchLayout = new QHBoxLayout();
    searchLayout->addWidget(new QLabel(tr("Find what:")));
    m_searchEdit = new QLineEdit();
    searchLayout->addWidget(m_searchEdit);
    layout->addLayout(searchLayout);

    auto* checkLayout = new QHBoxLayout();
    m_matchCaseCheck = new QCheckBox(tr("Match case"));
    m_wholeWordCheck = new QCheckBox(tr("Whole word"));
    checkLayout->addWidget(m_matchCaseCheck);
    checkLayout->addWidget(m_wholeWordCheck);
    checkLayout->addStretch();
    layout->addLayout(checkLayout);

    layout->addStretch();

    auto* btnLayout = new QHBoxLayout();
    auto* findNextBtn = new QPushButton(tr("Find Next"));
    auto* findPrevBtn = new QPushButton(tr("Find Previous"));
    auto* closeBtn = new QPushButton(tr("Close"));
    btnLayout->addWidget(findNextBtn);
    btnLayout->addWidget(findPrevBtn);
    btnLayout->addStretch();
    btnLayout->addWidget(closeBtn);
    layout->addLayout(btnLayout);

    connect(findNextBtn, &QPushButton::clicked, this, [this]() {
        emit findNext(
            m_searchEdit->text(), m_matchCaseCheck->isChecked(), m_wholeWordCheck->isChecked());
    });
    connect(findPrevBtn, &QPushButton::clicked, this, [this]() {
        emit findPrevious(
            m_searchEdit->text(), m_matchCaseCheck->isChecked(), m_wholeWordCheck->isChecked());
    });
    connect(closeBtn, &QPushButton::clicked, this, &QDialog::close);
    connect(m_searchEdit, &QLineEdit::returnPressed, this, [this]() {
        emit findNext(
            m_searchEdit->text(), m_matchCaseCheck->isChecked(), m_wholeWordCheck->isChecked());
    });
    connect(m_searchEdit, &QLineEdit::textChanged, this, &FindDialog::searchTextChanged);
}

QString FindDialog::searchText() const
{
    return m_searchEdit->text();
}

bool FindDialog::matchCase() const
{
    return m_matchCaseCheck->isChecked();
}

bool FindDialog::wholeWord() const
{
    return m_wholeWordCheck->isChecked();
}
