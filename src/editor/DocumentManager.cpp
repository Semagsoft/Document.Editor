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
#include "DocumentManager.h"
#include "DocumentEditor.h"
#include "DocumentTab.h"

#include <QWidget>

#include <QApplication>
#include <QCloseEvent>
#include <QEvent>
#include <QFileDialog>
#include <QFileInfo>
#include <QMdiArea>
#include <QMdiSubWindow>
#include <QMessageBox>
#include <QPointer>
#include <QStyle>

DocumentManager::DocumentManager(QMdiArea* mdiArea, QWidget* mainWindow, QObject* parent)
    : QObject(parent), m_mdiArea(mdiArea), m_mainWindow(mainWindow)
{
    connect(m_mdiArea, &QMdiArea::subWindowActivated, this, &DocumentManager::onSubWindowActivated);
}

DocumentTab* DocumentManager::createDocument(const QString& title)
{
    QString tabTitle = title.isEmpty() ? tr("Untitled") : title;
    DocumentTab* tab = new DocumentTab(tabTitle);

    QMdiSubWindow* subWindow = m_mdiArea->addSubWindow(tab);
    setupSubWindow(subWindow, tab);

    subWindow->show();
    m_mdiArea->setActiveSubWindow(subWindow);

    return tab;
}

DocumentTab* DocumentManager::openDocument(const QString& path)
{
    DocumentTab* tab = new DocumentTab();
    QString errorDetail;
    if (!tab->editor()->loadFromFile(path, &errorDetail))
    {
        QString detail = errorDetail.isEmpty() ? tr("Unknown error.") : errorDetail;
        QMessageBox::warning(
            m_mainWindow, tr("Error"), tr("Could not open file:\n%1\n\n%2").arg(path, detail));
        delete tab;
        return nullptr;
    }

    tab->setDocumentName(path);

    QMdiSubWindow* subWindow = m_mdiArea->addSubWindow(tab);
    setupSubWindow(subWindow, tab);

    subWindow->show();
    m_mdiArea->setActiveSubWindow(subWindow);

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
        QMessageBox::warning(m_mainWindow,
            tr("Read-Only File"),
            tr("The file is read-only.\nSave a copy with File > Save As."));
        return false;
    }

    QString errorDetail;
    if (!editor->saveToFile(editor->documentName(), true, &errorDetail))
    {
        QMessageBox::warning(m_mainWindow,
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

    QString path = QFileDialog::getSaveFileName(m_mainWindow,
        tr("Save As"),
        tab->documentName().isEmpty() ? QStringLiteral("Untitled.xaml") : tab->documentName(),
        tr("XAML Document (*.xaml);;"
           "Word Document (*.docx);;"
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
        QMessageBox::warning(m_mainWindow,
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

    QString path = QFileDialog::getSaveFileName(m_mainWindow,
        tr("Save Copy"),
        tab->documentName(),
        tr("XAML Document (*.xaml);;"
           "Word Document (*.docx);;"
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
        QMessageBox::warning(m_mainWindow,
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
        QMessageBox::StandardButton btn = QMessageBox::question(m_mainWindow,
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
        m_mdiArea->removeSubWindow(sub);
        // closeDocument() can be called from within the subwindow's own Close
        // event (via eventFilter); deleting the receiver mid-event dispatch is
        // unsafe, so defer destruction. WA_DeleteOnClose also set — either path
        // ends with the subwindow deleted exactly once.
        sub->setAttribute(Qt::WA_DeleteOnClose, false);
        sub->deleteLater();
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
    QMdiSubWindow* active = m_mdiArea->activeSubWindow();
    if (!active)
        return nullptr;
    return qobject_cast<DocumentTab*>(active->widget());
}

DocumentEditor* DocumentManager::activeEditor() const
{
    DocumentTab* tab = activeTab();
    return tab ? tab->editor() : nullptr;
}

QList<DocumentTab*> DocumentManager::allTabs() const
{
    QList<DocumentTab*> tabs;
    for (QMdiSubWindow* sub : m_mdiArea->subWindowList())
        tabs.append(qobject_cast<DocumentTab*>(sub->widget()));
    return tabs;
}

int DocumentManager::tabCount() const
{
    return m_mdiArea->subWindowList().size();
}

void DocumentManager::setupSubWindow(QMdiSubWindow* subWindow, DocumentTab* tab)
{
    subWindow->setAttribute(Qt::WA_DeleteOnClose);
    subWindow->setWindowIcon(qApp->style()->standardIcon(QStyle::SP_FileIcon));

    // Route the tab close button (and any other subwindow close) through
    // closeDocument() so unsaved changes prompt and are not silently lost.
    subWindow->installEventFilter(this);

    QPointer<QMdiSubWindow> safeSubWindow(subWindow);
    connect(tab, &DocumentTab::titleChanged, this, [safeSubWindow](const QString& title) {
        if (safeSubWindow)
            safeSubWindow->setWindowTitle(title);
    });
    connect(tab, &DocumentTab::cursorPositionChanged, this,
        [this](int line, int col, int totalLines, int totalColumns) {
            emit statusLineColumnChanged(line, col, totalLines, totalColumns);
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
