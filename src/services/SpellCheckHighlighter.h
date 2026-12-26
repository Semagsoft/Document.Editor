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
#pragma once

#include <QSyntaxHighlighter>
#include <QTextCharFormat>

#include <memory>

class SpellChecker;

class SpellCheckHighlighter : public QSyntaxHighlighter
{
    Q_OBJECT

public:
    SpellCheckHighlighter(QTextDocument* parent, std::shared_ptr<const SpellChecker> checker);

protected:
    void highlightBlock(const QString& text) override;

private:
    // The checker is shared with the rest of the app; observe it weakly so a
    // dangling pointer can never be dereferenced during repaint.
    std::weak_ptr<const SpellChecker> m_checker;
};
