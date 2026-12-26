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
#include "InsertTimeDialog.h"

#include <QHBoxLayout>
#include <QLabel>
#include <QListWidget>
#include <QPushButton>
#include <QTime>
#include <QVBoxLayout>

InsertTimeDialog::InsertTimeDialog(QWidget* parent) : QDialog(parent)
{
    setWindowTitle(tr("Insert Time"));
    setFixedSize(300, 220);

    auto* layout = new QVBoxLayout(this);

    layout->addWidget(new QLabel(tr("Select time format:")));

    m_formatList = new QListWidget();
    QStringList formats = {
        QStringLiteral("HH:mm"),
        QStringLiteral("hh:mm AP"),
        QStringLiteral("HH:mm:ss"),
        QStringLiteral("h:mm AP"),
        QStringLiteral("HH:mm:ss.zzz"),
    };
    QTime now = QTime::currentTime();
    for (const auto& fmt : formats)
        m_formatList->addItem(now.toString(fmt));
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

QString InsertTimeDialog::timeFormat() const
{
    static constexpr const char* formats[] = {
        "HH:mm", "hh:mm AP", "HH:mm:ss", "h:mm AP", "HH:mm:ss.zzz"};
    int row = m_formatList->currentRow();
    if (row >= 0 && row < 5)
        return QString::fromLatin1(formats[row]);
    return QStringLiteral("HH:mm");
}
