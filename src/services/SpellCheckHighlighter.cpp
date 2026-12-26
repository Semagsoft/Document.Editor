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
#include "SpellCheckHighlighter.h"
#include "utils/SpellChecker.h"

#include <QRegularExpression>

SpellCheckHighlighter::SpellCheckHighlighter(
    QTextDocument* parent, std::shared_ptr<const SpellChecker> checker)
    : QSyntaxHighlighter(parent), m_checker(std::move(checker))
{ }

void SpellCheckHighlighter::highlightBlock(const QString& text)
{
    const auto checker = m_checker.lock();
    if (!checker || !checker->hasDictionary())
        return;

    const QRegularExpression wordRegex(QStringLiteral("\\b(\\w+)\\b"));
    QRegularExpressionMatchIterator it = wordRegex.globalMatch(text);

    QTextCharFormat misspelledFormat;
    misspelledFormat.setForeground(Qt::red);
    misspelledFormat.setUnderlineStyle(QTextCharFormat::WaveUnderline);

    while (it.hasNext())
    {
        QRegularExpressionMatch match = it.next();
        QString word = match.captured(1);
        if (word.length() < 2)
            continue;
        if (checker->isMisspelled(word))
        {
            setFormat(match.capturedStart(1), match.capturedLength(1), misspelledFormat);
        }
    }
}
