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

#include <QList>
#include <QPair>
#include <QString>
#include <QStringList>

namespace TextUtils
{

QString toUpperCase(const QString& text);
QString toLowerCase(const QString& text);
QString titleCase(const QString& text);
QString sentenceCase(const QString& text);
QString toggleCase(const QString& text);

int wordCount(const QString& text);
int characterCount(const QString& text, bool includeSpaces = true);

// Piper TTS voice discovery: scans /usr/share/piper-voices/ for .onnx models
// and returns a list of {displayName, modelPath} pairs.
QList<QPair<QString, QString>> discoverPiperVoices();

} // namespace TextUtils
