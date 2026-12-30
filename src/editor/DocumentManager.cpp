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
#include "DocumentManager.h"
#include "DocumentEditor.h"
#include "DocumentTab.h"

#include <QWidget>

#include <QApplication>
#include <QCloseEvent>
#include <QEvent>
#include <QFileDialog>
#include <QFileInfo>
#include <QMainWindow>
#include <QMdiArea>
#include <QMdiSubWindow>
#include <QMessageBox>
#include <QPointer>
#include <QStyle>

DocumentManager::DocumentManager(QObject* parent) : QObject(parent) { }

void DocumentManager::registerMdiArea(QMdiArea* mdiArea, QMainWindow* ownerWindow)
{
    if (!mdiArea || m_mdiAreas.contains(mdiArea))
        return;

    m_mdiAreas.append(mdiArea);
    m_windowForMdiArea.insert(mdiArea, ownerWindow);

    connect(mdiArea, &QMdiArea::subWindowActivated, this, &DocumentManager::onSubWindowActivated);

    // If no legacy main window is set yet, use this window as fallback for
    // QMessageBox parents (e.g. save prompts).
    if (!m_mainWindow && ownerWindow)
        m_mainWindow = ownerWindow;

    // Connect subWindowActivated to update editor actions in the owning
    // window. Each MainWindow connects its own mdi area to its own ribbon
    // status updates; DocumentManager just emits activeTabChanged.
    Q_UNUSED(ownerWindow);
}

void DocumentManager::unregisterMdiArea(QMdiArea* mdiArea)
{
    if (!mdiArea)
        return;

    disconnect(
        mdiArea, &QMdiArea::subWindowActivated, this, &DocumentManager::onSubWindowActivated);

    m_mdiAreas.removeAll(mdiArea);
    m_windowForMdiArea.remove(mdiArea);

    if (m_mainWindow && m_windowForMdiArea.values().contains(m_mainWindow) == false)
    {
        // The window that owned m_mainWindow is gone; pick a new fallback.
        if (!m_windowForMdiArea.isEmpty())
            m_mainWindow = m_windowForMdiArea.values().first();
        else
            m_mainWindow = nullptr;
    }
}

QMdiArea* DocumentManager::primaryMdiArea() const
{
    return m_mdiAreas.isEmpty() ? nullptr : m_mdiAreas.first();
}

QList<QMdiArea*> DocumentManager::mdiAreas() const
{
    return m_mdiAreas;
}

QMainWindow* DocumentManager::ownerWindow(QMdiArea* mdiArea) const
{
    return m_windowForMdiArea.value(mdiArea, nullptr);
}

QMdiArea* DocumentManager::mdiAreaForWindow(QMainWindow* window) const
{
    if (!window)
        return nullptr;
    for (QMdiArea* mdiArea : m_mdiAreas)
    {
        if (m_windowForMdiArea.value(mdiArea) == window)
            return mdiArea;
    }
    return nullptr;
}

DocumentTab* DocumentManager::createDocument(const QString& title, QMdiArea* targetMdiArea)
{
    QMdiArea* mdiArea = targetMdiArea ? targetMdiArea : primaryMdiArea();
    if (!mdiArea)
        return nullptr;

    QString tabTitle = title.isEmpty() ? tr("Untitled") : title;
    DocumentTab* tab = new DocumentTab(tabTitle);

    QMdiSubWindow* subWindow = mdiArea->addSubWindow(tab);
    setupSubWindow(subWindow, tab);

    subWindow->show();
    mdiArea->setActiveSubWindow(subWindow);

    return tab;
}

DocumentTab* DocumentManager::openDocument(const QString& path, QMdiArea* targetMdiArea)
{
    QMdiArea* mdiArea = targetMdiArea ? targetMdiArea : primaryMdiArea();
    if (!mdiArea)
        return nullptr;

    DocumentTab* tab = new DocumentTab();
    QString errorDetail;
    if (!tab->editor()->loadFromFile(path, &errorDetail))
    {
        QString detail = errorDetail.isEmpty() ? tr("Unknown error.") : errorDetail;
        QMessageBox::warning(m_mainWindow ? m_mainWindow : QApplication::activeWindow(),
            tr("Error"),
            tr("Could not open file:\n%1\n\n%2").arg(path, detail));
        delete tab;
        return nullptr;
    }

    tab->setDocumentName(path);

    QMdiSubWindow* subWindow = mdiArea->addSubWindow(tab);
    setupSubWindow(subWindow, tab);

    subWindow->show();
    mdiArea->setActiveSubWindow(subWindow);

    return tab;
}

bool DocumentManager::saveDocument(DocumentTab* tab)
{
    if (!tab)
        tab = activeTab();
    if (!tab)
        return false;

    DocumentEditor* editor = tab->editor();
    if (editor->documentName().isEmpty())
        return saveDocumentAs(tab);

    if (editor->isReadOnlyFile())
    {
        QWidget* parent = m_mainWindow;
        if (QMdiSubWindow* sub = qobject_cast<QMdiSubWindow*>(tab->parentWidget()))
            if (QMdiArea* area = qobject_cast<QMdiArea*>(sub->parentWidget()))
                if (QMainWindow* w = ownerWindow(area))
                    parent = w;
        QMessageBox::warning(parent,
            tr("Read-Only File"),
            tr("The file is read-only.\nSave a copy with File > Save As."));
        return false;
    }

    QString errorDetail;
    if (!editor->saveToFile(editor->documentName(), true, &errorDetail))
    {
        QWidget* parent = m_mainWindow;
        if (QMdiSubWindow* sub = qobject_cast<QMdiSubWindow*>(tab->parentWidget()))
            if (QMdiArea* area = qobject_cast<QMdiArea*>(sub->parentWidget()))
                if (QMainWindow* w = ownerWindow(area))
                    parent = w;
        QMessageBox::warning(parent,
            tr("Error"),
            errorDetail.isEmpty() ? tr("Could not save file:\n%1").arg(editor->documentName())
                                  : errorDetail);
        return false;
    }

    return true;
}

bool DocumentManager::saveDocumentAs(DocumentTab* tab)
{
    if (!tab)
        tab = activeTab();
    if (!tab)
        return false;

    QWidget* parent = m_mainWindow;
    if (QMdiSubWindow* sub = qobject_cast<QMdiSubWindow*>(tab->parentWidget()))
        if (QMdiArea* area = qobject_cast<QMdiArea*>(sub->parentWidget()))
            if (QMainWindow* w = ownerWindow(area))
                parent = w;

    QString path = QFileDialog::getSaveFileName(parent,
        tr("Save As"),
        tab->documentName().isEmpty() ? QStringLiteral("Untitled.xaml") : tab->documentName(),
        tr("XAML Document (*.xaml);;"
           "Word Document (*.docx);;"
           "OpenDocument Text (*.odt);;"
           "HTML Document (*.html);;"
           "Rich Text Format (*.rtf);;"
           "Text File (*.txt);;"
           "All Files (*)"));

    if (path.isEmpty())
        return false;

    DocumentEditor* editor = tab->editor();
    QString errorDetail;
    if (!editor->saveToFile(path, true, &errorDetail))
    {
        QMessageBox::warning(parent,
            tr("Error"),
            errorDetail.isEmpty() ? tr("Could not save file:\n%1").arg(path) : errorDetail);
        return false;
    }

    tab->setDocumentName(path);
    return true;
}

bool DocumentManager::saveDocumentCopy(DocumentTab* tab)
{
    if (!tab)
        tab = activeTab();
    if (!tab)
        return false;

    QWidget* parent = m_mainWindow;
    if (QMdiSubWindow* sub = qobject_cast<QMdiSubWindow*>(tab->parentWidget()))
        if (QMdiArea* area = qobject_cast<QMdiArea*>(sub->parentWidget()))
            if (QMainWindow* w = ownerWindow(area))
                parent = w;

    QString path = QFileDialog::getSaveFileName(parent,
        tr("Save Copy"),
        tab->documentName(),
        tr("XAML Document (*.xaml);;"
           "Word Document (*.docx);;"
           "OpenDocument Text (*.odt);;"
           "HTML Document (*.html);;"
           "Rich Text Format (*.rtf);;"
           "Text File (*.txt);;"
           "All Files (*)"));

    if (path.isEmpty())
        return false;

    // Save a copy: keep the current document tracking its original file and
    // its modified state — do not re-target the tab.
    QString errorDetail;
    if (!tab->editor()->saveToFile(path, false, &errorDetail))
    {
        QMessageBox::warning(parent,
            tr("Error"),
            errorDetail.isEmpty() ? tr("Could not save file:\n%1").arg(path) : errorDetail);
        return false;
    }

    return true;
}

void DocumentManager::saveAllDocuments()
{
    for (DocumentTab* tab : allTabs())
    {
        if (tab)
            saveDocument(tab);
    }
}

bool DocumentManager::closeDocument(DocumentTab* tab)
{
    if (!tab)
        tab = activeTab();
    if (!tab)
        return true;

    DocumentEditor* editor = tab->editor();
    if (editor->isModified())
    {
        QWidget* parent = m_mainWindow;
        if (QMdiSubWindow* sub = qobject_cast<QMdiSubWindow*>(tab->parentWidget()))
            if (QMdiArea* area = qobject_cast<QMdiArea*>(sub->parentWidget()))
                if (QMainWindow* w = ownerWindow(area))
                    parent = w;

        QMessageBox::StandardButton btn = QMessageBox::question(parent,
            tr("Unsaved Changes"),
            tr("Save changes to '%1'?").arg(tab->tabTitle()),
            QMessageBox::Save | QMessageBox::Discard | QMessageBox::Cancel);

        if (btn == QMessageBox::Save)
        {
            if (!saveDocument(tab))
                return false;
        }
        else if (btn == QMessageBox::Cancel)
        {
            return false;
        }
    }

    emit tabAboutToClose(tab);

    QMdiSubWindow* sub = qobject_cast<QMdiSubWindow*>(tab->parentWidget());
    if (sub)
    {
        // Remove the subwindow from whichever MDI area owns it.
        for (QMdiArea* area : m_mdiAreas)
        {
            if (area->subWindowList().contains(sub))
            {
                area->removeSubWindow(sub);
                break;
            }
        }
        sub->setAttribute(Qt::WA_DeleteOnClose, false);
        sub->deleteLater();

        // Closing the active maximized document leaves the next activated
        // document in a restored state. Re-apply maximized state so it still
        // fills the whole MDI viewport.
        for (QMdiArea* area : m_mdiAreas)
        {
            if (QMdiSubWindow* active = area->activeSubWindow())
                active->setWindowState(Qt::WindowMaximized);
        }
    }
    return true;
}

void DocumentManager::closeAllDocuments()
{
    QList<DocumentTab*> tabs = allTabs();
    for (DocumentTab* tab : tabs)
    {
        if (!tab)
            continue;
        if (!closeDocument(tab))
            return;
    }
}

void DocumentManager::closeAllButCurrent()
{
    DocumentTab* current = activeTab();
    if (!current)
        return;

    QList<DocumentTab*> tabs = allTabs();
    for (DocumentTab* tab : tabs)
    {
        if (tab != current)
        {
            if (!closeDocument(tab))
                return;
        }
    }
}

DocumentTab* DocumentManager::activeTab() const
{
    // Find the active subwindow across all MDI areas.
    for (QMdiArea* mdiArea : m_mdiAreas)
    {
        QMdiSubWindow* active = mdiArea->activeSubWindow();
        if (active)
            return qobject_cast<DocumentTab*>(active->widget());
    }
    return nullptr;
}

DocumentEditor* DocumentManager::activeEditor() const
{
    DocumentTab* tab = activeTab();
    return tab ? tab->editor() : nullptr;
}

QList<DocumentTab*> DocumentManager::allTabs() const
{
    QList<DocumentTab*> tabs;
    for (QMdiArea* mdiArea : m_mdiAreas)
    {
        for (QMdiSubWindow* sub : mdiArea->subWindowList())
            tabs.append(qobject_cast<DocumentTab*>(sub->widget()));
    }
    return tabs;
}

int DocumentManager::tabCount() const
{
    int count = 0;
    for (QMdiArea* mdiArea : m_mdiAreas)
        count += mdiArea->subWindowList().size();
    return count;
}

void DocumentManager::setupSubWindow(QMdiSubWindow* subWindow, DocumentTab* tab)
{
    subWindow->setAttribute(Qt::WA_DeleteOnClose);
    subWindow->setWindowIcon(qApp->style()->standardIcon(QStyle::SP_FileIcon));

    // Documents always fill the whole MDI viewport (maximized within the pane).
    subWindow->setWindowState(Qt::WindowMaximized);

    // Route the tab close button (and any other subwindow close) through
    // closeDocument() so unsaved changes prompt and are not silently lost.
    subWindow->installEventFilter(this);

    QPointer<QMdiSubWindow> safeSubWindow(subWindow);
    connect(tab, &DocumentTab::titleChanged, this, [safeSubWindow](const QString& title) {
        if (safeSubWindow)
            safeSubWindow->setWindowTitle(title);
    });
    connect(tab,
        &DocumentTab::cursorPositionChanged,
        this,
        [this](int line, int col, int totalLines, int totalColumns) {
            emit statusLineColumnChanged(line, col, totalLines, totalColumns);
        });
    connect(tab, &DocumentTab::pageChanged, this, [this](int page, int totalPages) {
        emit statusPageChanged(page, totalPages);
    });
}

bool DocumentManager::eventFilter(QObject* obj, QEvent* event)
{
    if (event->type() == QEvent::Close)
    {
        QMdiSubWindow* subWindow = qobject_cast<QMdiSubWindow*>(obj);
        if (subWindow)
        {
            DocumentTab* tab = qobject_cast<DocumentTab*>(subWindow->widget());
            if (tab)
            {
                // Consume the event: closeDocument() either showed the prompt
                // and cancelled (ignore) or already removed/deleted the tab.
                if (closeDocument(tab))
                    return true;
                event->ignore();
                return true;
            }
        }
    }
    return QObject::eventFilter(obj, event);
}

void DocumentManager::onSubWindowActivated(QMdiSubWindow* subWindow)
{
    DocumentTab* tab = subWindow ? qobject_cast<DocumentTab*>(subWindow->widget()) : nullptr;
    emit activeTabChanged(tab);

    if (tab && tab->editor())
    {
        DocumentEditor* editor = tab->editor();
        emit statusLineColumnChanged(editor->selectedLineNumber(),
            editor->selectedColumnNumber(),
            editor->lineCount(),
            editor->columnCount());
        emit statusWordCountChanged(editor->wordCount());
    }
}

bool DocumentManager::moveTabToMdiArea(DocumentTab* tab, QMdiArea* targetMdiArea)
{
    if (!tab || !targetMdiArea)
        return false;

    QMdiSubWindow* sub = qobject_cast<QMdiSubWindow*>(tab->parentWidget());
    if (!sub)
        return false;

    // Find the MDI area that currently owns the subwindow.
    QMdiArea* currentArea = nullptr;
    for (QMdiArea* area : m_mdiAreas)
    {
        if (area->subWindowList().contains(sub))
        {
            currentArea = area;
            break;
        }
    }
    if (!currentArea || currentArea == targetMdiArea)
        return false;

    // Remove from current area without deleting.
    currentArea->removeSubWindow(sub);
    sub->setAttribute(Qt::WA_DeleteOnClose, false);

    // Remaining documents in the source pane must stay maximized.
    if (QMdiSubWindow* active = currentArea->activeSubWindow())
        active->setWindowState(Qt::WindowMaximized);

    // Add to target area.
    targetMdiArea->addSubWindow(sub);
    targetMdiArea->setActiveSubWindow(sub);
    // Documents always fill the whole MDI viewport (maximized within the pane).
    sub->setWindowState(Qt::WindowMaximized);
    sub->show();

    return true;
}
