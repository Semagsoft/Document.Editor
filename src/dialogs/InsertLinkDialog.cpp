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
#include "InsertLinkDialog.h"

#include <QHBoxLayout>
#include <QLabel>
#include <QLineEdit>
#include <QMessageBox>
#include <QPushButton>
#include <QUrl>
#include <QVBoxLayout>

InsertLinkDialog::InsertLinkDialog(QWidget* parent) : QDialog(parent)
{
    setWindowTitle(tr("Insert Link"));
    setFixedSize(400, 160);

    auto* layout = new QVBoxLayout(this);

    auto* urlLayout = new QHBoxLayout();
    urlLayout->addWidget(new QLabel(tr("URL:")));
    m_urlEdit = new QLineEdit();
    m_urlEdit->setPlaceholderText(tr("https://example.com"));
    urlLayout->addWidget(m_urlEdit);
    layout->addLayout(urlLayout);

    auto* textLayout = new QHBoxLayout();
    textLayout->addWidget(new QLabel(tr("Display text:")));
    m_textEdit = new QLineEdit();
    m_textEdit->setPlaceholderText(tr("Link text"));
    textLayout->addWidget(m_textEdit);
    layout->addLayout(textLayout);

    layout->addStretch();

    auto* btnLayout = new QHBoxLayout();
    auto* okBtn = new QPushButton(tr("Insert"));
    auto* cancelBtn = new QPushButton(tr("Cancel"));
    btnLayout->addStretch();
    btnLayout->addWidget(okBtn);
    btnLayout->addWidget(cancelBtn);
    layout->addLayout(btnLayout);

    connect(okBtn, &QPushButton::clicked, this, [this]() {
        if (!m_urlEdit->text().isEmpty())
            accept();
    });
    connect(cancelBtn, &QPushButton::clicked, this, &QDialog::reject);
}

void InsertLinkDialog::accept()
{
    QString input = m_urlEdit->text().trimmed();
    if (input.isEmpty())
        return;

    // A schemeless input ("example.com") would be inserted as a relative
    // link that goes nowhere; assume https. Local-looking paths are left
    // alone.
    if (QUrl(input).scheme().isEmpty())
    {
        const bool looksLocal = input.startsWith(QStringLiteral("/")) ||
            input.startsWith(QStringLiteral("./")) || input.startsWith(QStringLiteral("../")) ||
            (input.size() > 1 && input[1] == QLatin1Char(':')); // C:\...
        if (!looksLocal)
        {
            input = QStringLiteral("https://") + input;
            m_urlEdit->setText(input);
        }
    }

    QUrl parsed(input);
    QString scheme = parsed.scheme().toLower();
    QStringList allowedSchemes = {QStringLiteral("http"),
        QStringLiteral("https"),
        QStringLiteral("ftp"),
        QStringLiteral("mailto")};

    if (!scheme.isEmpty() && !allowedSchemes.contains(scheme))
    {
        QMessageBox::warning(this,
            tr("Invalid URL"),
            tr("URL scheme '%1' is not allowed. Only http, https, ftp, and mailto are supported.")
                .arg(scheme));
        return;
    }

    QDialog::accept();
}

QString InsertLinkDialog::url() const
{
    return m_urlEdit->text().trimmed();
}

QString InsertLinkDialog::displayText() const
{
    return m_textEdit->text().isEmpty() ? m_urlEdit->text() : m_textEdit->text();
}
