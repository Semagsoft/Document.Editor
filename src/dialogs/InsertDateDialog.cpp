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
#include "InsertDateDialog.h"

#include <QDate>
#include <QHBoxLayout>
#include <QLabel>
#include <QListWidget>
#include <QPushButton>
#include <QVBoxLayout>

InsertDateDialog::InsertDateDialog(QWidget* parent) : QDialog(parent)
{
    setWindowTitle(tr("Insert Date"));
    setFixedSize(340, 260);

    auto* layout = new QVBoxLayout(this);

    layout->addWidget(new QLabel(tr("Select date format:")));

    m_formatList = new QListWidget();
    QStringList formats = {
        QStringLiteral("dd/MM/yyyy"),
        QStringLiteral("MM/dd/yyyy"),
        QStringLiteral("yyyy-MM-dd"),
        QStringLiteral("dd-MMM-yyyy"),
        QStringLiteral("MMMM d, yyyy"),
        QStringLiteral("ddd, MMM d, yyyy"),
        QStringLiteral("dddd, MMMM d, yyyy"),
    };
    QDate today = QDate::currentDate();
    for (const auto& fmt : formats)
        m_formatList->addItem(today.toString(fmt));
    m_formatList->setCurrentRow(0);
    layout->addWidget(m_formatList);

    auto* btnLayout = new QHBoxLayout();
    auto* okBtn = new QPushButton(tr("Insert"));
    auto* cancelBtn = new QPushButton(tr("Cancel"));
    btnLayout->addStretch();
    btnLayout->addWidget(okBtn);
    btnLayout->addWidget(cancelBtn);
    layout->addLayout(btnLayout);

    connect(okBtn, &QPushButton::clicked, this, &QDialog::accept);
    connect(cancelBtn, &QPushButton::clicked, this, &QDialog::reject);
}

QString InsertDateDialog::dateFormat() const
{
    static constexpr const char* formats[] = {"dd/MM/yyyy",
        "MM/dd/yyyy",
        "yyyy-MM-dd",
        "dd-MMM-yyyy",
        "MMMM d, yyyy",
        "ddd, MMM d, yyyy",
        "dddd, MMMM d, yyyy"};
    int row = m_formatList->currentRow();
    if (row >= 0 && row < 7)
        return QString::fromLatin1(formats[row]);
    return QStringLiteral("dd/MM/yyyy");
}
