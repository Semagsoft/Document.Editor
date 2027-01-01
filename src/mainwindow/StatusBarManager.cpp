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
#include "StatusBarManager.h"

#include <QAction>
#include <QLabel>
#include <QHBoxLayout>
#include <QSlider>
#include <QStatusBar>
#include <QToolButton>

StatusBarManager::StatusBarManager(QStatusBar* statusBar, QSlider* zoomSlider, QAction* zoomOutAction, QAction* zoomInAction, QObject* parent)
    : QObject(parent), m_statusBar(statusBar)
{
    m_lineColLabel = new QLabel(QStringLiteral(" Line: 1 of 1 | Col: 1 of 1 "));
    m_lineColLabel->setMinimumWidth(200);
    m_statusBar->addWidget(m_lineColLabel);

    m_pageLabel = new QLabel(QStringLiteral(" Page: 1 of 1 "));
    m_pageLabel->setMinimumWidth(110);
    m_statusBar->addWidget(m_pageLabel);

    m_wordCountLabel = new QLabel(QStringLiteral(" Words: 0 "));
    m_wordCountLabel->setMinimumWidth(100);
    m_statusBar->addWidget(m_wordCountLabel);

    m_fileSizeLabel = new QLabel(QStringLiteral(" Size: 0 KB "));
    m_fileSizeLabel->setMinimumWidth(100);
    m_statusBar->addPermanentWidget(m_fileSizeLabel);

    // Zoom controls: zoom out button, slider, and percentage label in a
    // single container so their relative order is fixed.
    auto* zoomContainer = new QWidget();
    auto* zoomLayout = new QHBoxLayout(zoomContainer);
    zoomLayout->setContentsMargins(0, 0, 0, 0);
    zoomLayout->setSpacing(4);

    m_zoomOutButton = new QToolButton();
    m_zoomOutButton->setDefaultAction(zoomOutAction);
    m_zoomOutButton->setMinimumWidth(70);
    zoomLayout->addWidget(m_zoomOutButton);

    m_zoomSlider = zoomSlider;
    if (m_zoomSlider)
        zoomLayout->addWidget(m_zoomSlider);

    m_zoomInButton = new QToolButton();
    m_zoomInButton->setDefaultAction(zoomInAction);
    m_zoomInButton->setMinimumWidth(70);
    zoomLayout->addWidget(m_zoomInButton);

    m_zoomLabel = new QLabel(QStringLiteral(" 100% "));
    m_zoomLabel->setMinimumWidth(60);
    zoomLayout->addWidget(m_zoomLabel);

    m_statusBar->addPermanentWidget(zoomContainer);

    m_autosaveLabel = new QLabel(QStringLiteral(" "));
    m_autosaveLabel->setMinimumWidth(120);
    m_statusBar->addPermanentWidget(m_autosaveLabel);
}

void StatusBarManager::setAutosaveStatus(const QString& status)
{
    m_autosaveLabel->setText(
        status.isEmpty() ? QStringLiteral(" ") : QStringLiteral(" %1 ").arg(status));
}

void StatusBarManager::setLineColumn(int line, int column, int totalLines, int totalColumns)
{
    m_lineColLabel->setText(QStringLiteral(" Line: %1 of %2 | Col: %3 of %4 ")
            .arg(line)
            .arg(totalLines)
            .arg(column)
            .arg(totalColumns));
}

void StatusBarManager::setPage(int page, int totalPages)
{
    m_pageLabel->setText(QStringLiteral(" Page: %1 of %2 ").arg(page).arg(qMax(1, totalPages)));
}

void StatusBarManager::setWordCount(int count)
{
    m_wordCountLabel->setText(QStringLiteral(" Words: %1 ").arg(count));
}

void StatusBarManager::setFileSize(const QString& size)
{
    m_fileSizeLabel->setText(QStringLiteral(" Size: %1 ").arg(size));
}

void StatusBarManager::setZoomLevel(int percent)
{
    m_zoomLabel->setText(QStringLiteral(" %1% ").arg(percent));
}
