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
#include "ReplaceDialog.h"

#include <QCheckBox>
#include <QHBoxLayout>
#include <QLabel>
#include <QLineEdit>
#include <QPushButton>
#include <QVBoxLayout>

ReplaceDialog::ReplaceDialog(QWidget* parent) : QDialog(parent)
{
    setWindowTitle(tr("Replace"));
    setFixedSize(400, 220);

    auto* layout = new QVBoxLayout(this);

    auto* findLayout = new QHBoxLayout();
    findLayout->addWidget(new QLabel(tr("Find what:")));
    m_findEdit = new QLineEdit();
    findLayout->addWidget(m_findEdit);
    layout->addLayout(findLayout);

    auto* replaceLayout = new QHBoxLayout();
    replaceLayout->addWidget(new QLabel(tr("Replace with:")));
    m_replaceEdit = new QLineEdit();
    replaceLayout->addWidget(m_replaceEdit);
    layout->addLayout(replaceLayout);

    m_matchCaseCheck = new QCheckBox(tr("Match case"));
    layout->addWidget(m_matchCaseCheck);

    layout->addStretch();

    auto* btnLayout = new QHBoxLayout();
    auto* findNextBtn = new QPushButton(tr("Find Next"));
    auto* replaceBtn = new QPushButton(tr("Replace"));
    auto* replaceAllBtn = new QPushButton(tr("Replace All"));
    auto* closeBtn = new QPushButton(tr("Close"));
    btnLayout->addWidget(findNextBtn);
    btnLayout->addWidget(replaceBtn);
    btnLayout->addWidget(replaceAllBtn);
    btnLayout->addStretch();
    btnLayout->addWidget(closeBtn);
    layout->addLayout(btnLayout);

    connect(findNextBtn, &QPushButton::clicked, this, [this]() {
        emit findNext(m_findEdit->text(), m_matchCaseCheck->isChecked());
    });
    connect(replaceBtn, &QPushButton::clicked, this, [this]() {
        emit replace(m_findEdit->text(), m_replaceEdit->text(), m_matchCaseCheck->isChecked());
    });
    connect(replaceAllBtn, &QPushButton::clicked, this, [this]() {
        emit replaceAll(m_findEdit->text(), m_replaceEdit->text(), m_matchCaseCheck->isChecked());
    });
    connect(closeBtn, &QPushButton::clicked, this, &QDialog::close);
    connect(m_findEdit, &QLineEdit::textChanged, this, &ReplaceDialog::findTextChanged);
}

QString ReplaceDialog::findText() const
{
    return m_findEdit->text();
}

QString ReplaceDialog::replaceText() const
{
    return m_replaceEdit->text();
}

bool ReplaceDialog::matchCase() const
{
    return m_matchCaseCheck->isChecked();
}
