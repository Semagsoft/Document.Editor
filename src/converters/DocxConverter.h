#pragma once

#include <QByteArray>
#include <QColor>
#include <QMarginsF>
#include <QString>
#include <QTextDocument>

class DocxConverter
{
public:
    static bool loadFromDocx(const QByteArray& zipData,
        QTextDocument* doc,
        QMarginsF& outMargins,
        QColor& outPageBackground);
    static QByteArray saveToDocx(const QTextDocument* doc,
        const QMarginsF& margins,
        const QColor& pageBackground = QColor());
};
