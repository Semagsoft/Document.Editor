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
#include "TextUtils.h"

#include <QDir>
#include <QRegularExpression>

namespace TextUtils
{

QString toUpperCase(const QString& text)
{
    return text.toUpper();
}

QString toLowerCase(const QString& text)
{
    return text.toLower();
}

QString titleCase(const QString& text)
{
    QStringList words = text.toLower().split(QLatin1Char(' '));
    for (QString& word : words)
    {
        if (!word.isEmpty())
            word[0] = word[0].toUpper();
    }
    return words.join(QLatin1Char(' '));
}

QString sentenceCase(const QString& text)
{
    QString result = text.toLower();
    if (!result.isEmpty())
        result[0] = result[0].toUpper();
    for (int i = 1; i < result.size() - 1; ++i)
    {
        if (result[i] == QLatin1Char('.') || result[i] == QLatin1Char('!') ||
            result[i] == QLatin1Char('?'))
        {
            int j = i + 1;
            while (j < result.size() && result[j] == QLatin1Char(' '))
                ++j;
            if (j < result.size())
                result[j] = result[j].toUpper();
        }
    }
    return result;
}

QString toggleCase(const QString& text)
{
    QString result;
    result.reserve(text.size());
    for (const QChar& ch : text)
    {
        if (ch.isUpper())
            result.append(ch.toLower());
        else if (ch.isLower())
            result.append(ch.toUpper());
        else
            result.append(ch);
    }
    return result;
}

int wordCount(const QString& text)
{
    if (text.trimmed().isEmpty())
        return 0;
    return text.trimmed()
        .split(QRegularExpression(QStringLiteral("\\s+")), Qt::SkipEmptyParts)
        .size();
}

int characterCount(const QString& text, bool includeSpaces)
{
    if (includeSpaces)
        return text.size();
    int count = 0;
    for (const QChar& ch : text)
    {
        if (!ch.isSpace())
            ++count;
    }
    return count;
}

QList<QPair<QString, QString>> discoverPiperVoices()
{
    QList<QPair<QString, QString>> voices;

    const QString voicesDir = QStringLiteral("/usr/share/piper-voices");
    QDir dir(voicesDir);
    if (!dir.exists())
        return voices;

    // Piper voice models are organized in subdirectories, one per voice:
    //   /usr/share/piper-voices/en_US-lessac-medium/en_US-lessac-medium.onnx
    const QStringList subDirs = dir.entryList(
        QDir::Dirs | QDir::NoDotAndDotDot | QDir::NoSymLinks,
        QDir::Name);

    for (const QString& subDir : subDirs)
    {
        QDir subDirDir(dir.absoluteFilePath(subDir));
        const QStringList onnxFiles = subDirDir.entryList(
            QStringList() << QStringLiteral("*.onnx"),
            QDir::Files | QDir::NoSymLinks,
            QDir::Name);

        for (const QString& fileName : onnxFiles)
        {
            const QString modelPath = subDirDir.absoluteFilePath(fileName);

            // Derive a human-readable display name from the subdirectory name.
            // Directory names follow patterns like:
            //   en_US-lessac-medium
            //   en_GB-southern_english_female-low
            //   en_US-amy-medium
            QString displayName = subDir;

            // Replace underscores with spaces, hyphens with " - "
            displayName.replace(QLatin1Char('_'), QLatin1Char(' '));
            displayName.replace(QLatin1String("-"), QLatin1String(" - "));
            displayName = TextUtils::titleCase(displayName);

            voices.append(qMakePair(displayName, modelPath));
        }
    }

    return voices;
}

} // namespace TextUtils
