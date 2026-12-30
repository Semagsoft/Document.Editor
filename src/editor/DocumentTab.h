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

#include <QString>
#include <QWidget>

#include "widgets/RulerWidget.h"

class QResizeEvent;
class QScrollArea;
class QVBoxLayout;
class QMenu;

class DocumentEditor;
class RulerWidget;

class DocumentTab : public QWidget
{
    Q_OBJECT

public:
    explicit DocumentTab(const QString& title = QString(), QWidget* parent = nullptr);

    DocumentEditor* editor() const;

    QString tabTitle() const;
    void setTabTitle(const QString& title);

    QString documentName() const;
    void setDocumentName(const QString& name);

    QString recoveryId() const;

    void setPageSize(qreal width, qreal height);

    RulerWidget* ruler() const;
    void setRulerVisible(bool visible);
    void setRulerUnit(RulerWidget::Unit unit);
    void syncRuler();

protected:
    void resizeEvent(QResizeEvent* event) override;

signals:
    void titleChanged(const QString& title);
    void cursorPositionChanged(int line, int column, int totalLines, int totalColumns);
    void pageChanged(int page, int totalPages);
    void tableContextChanged(bool inTable);
    void imageContextChanged(bool onImage);
    void shapeContextChanged(bool onShape);
    void chartContextChanged(bool onChart);

private:
    void createContextMenu();
    void updateTitle();
    void updateRulerChip();
    void updatePageContainerSize();
    void ensureCursorVisible();
    // Aligns the pinned ruler's left edge with the page's left edge inside
    // the scroll viewport (centered when the page fits, shifted by the
    // horizontal scroll value otherwise).
    void positionRuler();

    DocumentEditor* m_editor = nullptr;
    QScrollArea* m_scrollArea = nullptr;
    QWidget* m_pageContainer = nullptr;
    QWidget* m_rulerStrip = nullptr;
    QMenu* m_contextMenu = nullptr;
    RulerWidget* m_ruler = nullptr;
    QString m_tabTitle;
    QString m_documentName;
    QString m_recoveryId;
};
