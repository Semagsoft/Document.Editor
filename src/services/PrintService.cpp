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
#include "PrintService.h"

#include "editor/DocumentEditor.h"

#include <QPageSetupDialog>
#include <QPrintDialog>
#include <QPrinter>

PrintService::PrintService(QObject* parent) : QObject(parent) { }

void PrintService::printDocument(DocumentEditor* editor, QWidget* parentWidget)
{
    if (!editor)
        return;
    QPrinter printer(QPrinter::HighResolution);
    QPrintDialog dlg(&printer, parentWidget);
    if (dlg.exec() == QDialog::Accepted)
        editor->document()->print(&printer);
}

void PrintService::pageSetup(DocumentEditor* editor, QWidget* parentWidget)
{
    if (!editor)
        return;
    QPrinter printer(QPrinter::HighResolution);
    printer.setPageSize(QPageSize(QPageSize::Letter));
    QPageSetupDialog dlg(&printer, parentWidget);
    if (dlg.exec() == QDialog::Accepted)
    {
        QPageSize pageSize = printer.pageLayout().pageSize();
        if (pageSize.isValid())
        {
            QSize px = pageSize.sizePixels(96);
            editor->setPageWidth(px.width());
            editor->setPageHeight(px.height());
        }
        editor->setPageMargins(printer.pageLayout().marginsPixels(96));
    }
}
