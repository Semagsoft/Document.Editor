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
#include "InsertTableDialog.h"
#include "widgets/TableGridPicker.h"

#include <QHBoxLayout>
#include <QLabel>
#include <QPushButton>
#include <QVBoxLayout>

InsertTableDialog::InsertTableDialog(QWidget* parent) : QDialog(parent)
{
    setWindowTitle(tr("Insert Table"));
    setFixedSize(320, 300);

    auto* layout = new QVBoxLayout(this);

    layout->addWidget(new QLabel(tr("Select table size:")));

    m_gridPicker = new TableGridPicker(this);
    layout->addWidget(m_gridPicker, 0, Qt::AlignCenter);

    layout->addStretch();

    auto* btnLayout = new QHBoxLayout();
    auto* okBtn = new QPushButton(tr("Insert"));
    auto* cancelBtn = new QPushButton(tr("Cancel"));
    btnLayout->addStretch();
    btnLayout->addWidget(okBtn);
    btnLayout->addWidget(cancelBtn);
    layout->addLayout(btnLayout);

    connect(m_gridPicker, &TableGridPicker::tableSelected, this, [this](int r, int c) {
        m_rows = r;
        m_cols = c;
        accept();
    });

    connect(okBtn, &QPushButton::clicked, this, &QDialog::accept);
    connect(cancelBtn, &QPushButton::clicked, this, &QDialog::reject);
}

int InsertTableDialog::rows() const
{
    return m_rows;
}

int InsertTableDialog::columns() const
{
    return m_cols;
}
