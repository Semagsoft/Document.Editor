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

#include <QObject>

class QAction;
class QStatusBar;
class QLabel;
class QToolButton;
class QSlider;

class StatusBarManager : public QObject
{
    Q_OBJECT

public:
    explicit StatusBarManager(QStatusBar* statusBar, QSlider* zoomSlider, QAction* zoomOutAction, QAction* zoomInAction, QObject* parent = nullptr);

    void setLineColumn(int line, int column, int totalLines, int totalColumns);
    void setPage(int page, int totalPages);
    void setWordCount(int count);
    void setFileSize(const QString& size);
    void setZoomLevel(int percent);
    void setAutosaveStatus(const QString& status);

private:
    QStatusBar* m_statusBar = nullptr;
    QLabel* m_lineColLabel = nullptr;
    QLabel* m_pageLabel = nullptr;
    QLabel* m_wordCountLabel = nullptr;
    QLabel* m_fileSizeLabel = nullptr;
    QLabel* m_zoomLabel = nullptr;
    QSlider* m_zoomSlider = nullptr;
    QToolButton* m_zoomOutButton = nullptr;
    QToolButton* m_zoomInButton = nullptr;
    QLabel* m_autosaveLabel = nullptr;
};
