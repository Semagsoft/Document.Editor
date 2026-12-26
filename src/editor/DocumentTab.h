#pragma once

#include <QString>
#include <QWidget>

class QScrollArea;
class QVBoxLayout;
class QMenu;

class DocumentEditor;
class RulerWidget;

#include "widgets/RulerWidget.h"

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

signals:
    void titleChanged(const QString& title);
    void cursorPositionChanged(int line, int column, int totalLines, int totalColumns);

private:
    void createContextMenu();
    void updateTitle();
    void updateRulerChip();

    DocumentEditor* m_editor = nullptr;
    QScrollArea* m_scrollArea = nullptr;
    QMenu* m_contextMenu = nullptr;
    RulerWidget* m_ruler = nullptr;
    QString m_tabTitle;
    QString m_documentName;
    QString m_recoveryId;
};
