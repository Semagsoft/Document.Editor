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
****************************************************************************/
#pragma once

#include <QHash>
#include <QList>
#include <QObject>
#include <QString>

class QMdiArea;
class QMdiSubWindow;
class QMainWindow;
class DocumentTab;
class DocumentEditor;
class QWidget;

// DocumentManager tracks documents across multiple QMdiArea instances (which
// may live in different QMainWindow windows: the primary window, tear-off
// windows, and split panes). All query methods iterate every registered MDI
// area so callers see documents regardless of which window they are in.
class DocumentManager : public QObject
{
    Q_OBJECT

public:
    explicit DocumentManager(QObject* parent = nullptr);

    // Register a QMdiArea (owned by a QMainWindow) so its documents are
    // tracked. The first registered MDI area is the "primary" one where new
    // documents are opened by default.
    void registerMdiArea(QMdiArea* mdiArea, QMainWindow* ownerWindow);
    void unregisterMdiArea(QMdiArea* mdiArea);

    QMdiArea* primaryMdiArea() const;
    QList<QMdiArea*> mdiAreas() const;
    QMainWindow* ownerWindow(QMdiArea* mdiArea) const;
    QMdiArea* mdiAreaForWindow(QMainWindow* window) const;

    DocumentTab* createDocument(
        const QString& title = QString(), QMdiArea* targetMdiArea = nullptr);
    DocumentTab* openDocument(const QString& path, QMdiArea* targetMdiArea = nullptr);
    bool saveDocument(DocumentTab* tab = nullptr);
    bool saveDocumentAs(DocumentTab* tab = nullptr);
    bool saveDocumentCopy(DocumentTab* tab = nullptr);
    void saveAllDocuments();

    bool closeDocument(DocumentTab* tab = nullptr);
    void closeAllDocuments();
    void closeAllButCurrent();

    DocumentTab* activeTab() const;
    DocumentEditor* activeEditor() const;
    QList<DocumentTab*> allTabs() const;

    int tabCount() const;

    // Move a tab's QMdiSubWindow from its current MDI area to another.
    bool moveTabToMdiArea(DocumentTab* tab, QMdiArea* targetMdiArea);

signals:
    void activeTabChanged(DocumentTab* tab);
    void statusLineColumnChanged(int line, int col, int totalLines, int lineCount);
    void statusWordCountChanged(int wordCount);
    void statusPageChanged(int page, int totalPages);
    // Emitted when a tab is committed to closing (the save prompt, if any,
    // has been resolved) but before it is removed and destroyed.
    void tabAboutToClose(DocumentTab* tab);

protected:
    bool eventFilter(QObject* obj, QEvent* event) override;

private:
    void setupSubWindow(QMdiSubWindow* subWindow, DocumentTab* tab);
    void onSubWindowActivated(QMdiSubWindow* subWindow);

    QList<QMdiArea*> m_mdiAreas;
    QHash<QMdiArea*, QMainWindow*> m_windowForMdiArea;
    QWidget* m_mainWindow = nullptr; // legacy fallback for QMessageBox parents
};
