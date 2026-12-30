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
#include "GoToLineDialog.h"

#include <QHBoxLayout>
#include <QLabel>
#include <QPushButton>
#include <QSpinBox>
#include <QVBoxLayout>

GoToLineDialog::GoToLineDialog(int currentLine, int totalLines, QWidget* parent, bool pageMode)
    : QDialog(parent)
{
    setWindowTitle(pageMode ? tr("Go To Page") : tr("Go To Line"));
    setFixedSize(300, 120);

    auto* layout = new QVBoxLayout(this);

    auto* infoLabel = new QLabel(pageMode ? tr("Page %1 of %2").arg(currentLine).arg(totalLines)
                                          : tr("Line %1 of %2").arg(currentLine).arg(totalLines));
    layout->addWidget(infoLabel);

    auto* inputLayout = new QHBoxLayout();
    inputLayout->addWidget(new QLabel(pageMode ? tr("Page number:") : tr("Line number:")));

    m_lineSpin = new QSpinBox();
    m_lineSpin->setRange(1, totalLines);
    m_lineSpin->setValue(currentLine);
    inputLayout->addWidget(m_lineSpin);
    layout->addLayout(inputLayout);

    layout->addStretch();

    auto* btnLayout = new QHBoxLayout();
    auto* okBtn = new QPushButton(tr("Go To"));
    auto* cancelBtn = new QPushButton(tr("Cancel"));
    btnLayout->addStretch();
    btnLayout->addWidget(okBtn);
    btnLayout->addWidget(cancelBtn);
    layout->addLayout(btnLayout);

    connect(okBtn, &QPushButton::clicked, this, &QDialog::accept);
    connect(cancelBtn, &QPushButton::clicked, this, &QDialog::reject);
}

int GoToLineDialog::lineNumber() const
{
    return m_lineSpin->value();
}

int GoToLineDialog::pageNumber() const
{
    return m_lineSpin->value();
}
