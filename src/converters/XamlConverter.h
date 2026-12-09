#pragma once

#include <QColor>
#include <QMarginsF>
#include <QString>
#include <QTextBlock>
#include <QTextBlockFormat>
#include <QTextCharFormat>
#include <QTextCursor>
#include <QTextDocument>
#include <QTextList>
#include <QTextTable>

class XamlConverter
{
public:
    static bool loadFromXaml(const QString& xml,
        QTextDocument* doc,
        QMarginsF& outMargins,
        QColor& outPageBackground,
        const QString& baseDir = QString());
    static QString saveToXaml(const QTextDocument* doc,
        const QMarginsF& margins,
        const QColor& pageBackground = QColor());
};
