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
