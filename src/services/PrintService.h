#pragma once

#include <QObject>

class DocumentEditor;
class QWidget;

// PrintService holds print and page-setup operations for the active document.
class PrintService : public QObject
{
    Q_OBJECT

public:
    explicit PrintService(QObject* parent = nullptr);

    void printDocument(DocumentEditor* editor, QWidget* parentWidget);
    void pageSetup(DocumentEditor* editor, QWidget* parentWidget);
};
