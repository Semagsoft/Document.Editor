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
#include "RtfConverter.h"

#include <QColor>
#include <QFont>
#include <QStack>
#include <QTextBlock>
#include <QTextBlockFormat>
#include <QTextCharFormat>
#include <QTextCursor>
#include <QTextFrame>
#include <QTextList>
#include <QXmlStreamWriter>

// Windows-1252 mapping for the 0x80..0x9F range (everything else matches
// Latin-1 1:1). RTF files are typically ANSI/Windows-1252, not UTF-8.
static const QChar kCp1252High[32] = {
    QChar(0x20AC),
    QChar(0x0081),
    QChar(0x201A),
    QChar(0x0192),
    QChar(0x201E),
    QChar(0x2026),
    QChar(0x2020),
    QChar(0x2021),
    QChar(0x02C6),
    QChar(0x2030),
    QChar(0x0160),
    QChar(0x2039),
    QChar(0x0152),
    QChar(0x008D),
    QChar(0x017D),
    QChar(0x008F),
    QChar(0x0090),
    QChar(0x2018),
    QChar(0x2019),
    QChar(0x201C),
    QChar(0x201D),
    QChar(0x2022),
    QChar(0x2013),
    QChar(0x2014),
    QChar(0x02DC),
    QChar(0x2122),
    QChar(0x0161),
    QChar(0x203A),
    QChar(0x0153),
    QChar(0x009D),
    QChar(0x017E),
    QChar(0x0178),
};

static QChar fromCp1252Byte(int code)
{
    if (code >= 0x80 && code < 0xA0)
        return kCp1252High[code - 0x80];
    return QChar(static_cast<ushort>(code));
}

static QString decodeWindows1252(const QByteArray& data)
{
    QString out;
    out.reserve(data.size());
    for (char byte : data)
    {
        const uchar b = static_cast<uchar>(byte);
        out += fromCp1252Byte(b);
    }
    return out;
}

struct RtfFormatState
{
    bool bold = false;
    bool italic = false;
    bool underline = false;
    bool strikethrough = false;
    bool subscript = false;
    bool superscript = false;
    int fontSizeHalfPoints = 0;
    QString fontFamily;
    QColor foreground;
    QColor background;
    Qt::Alignment alignment = Qt::AlignLeft;
    int firstLineIndent = 0;
    int leftIndent = 0;
    int rightIndent = 0;

    void reset()
    {
        bold = false;
        italic = false;
        underline = false;
        strikethrough = false;
        subscript = false;
        superscript = false;
        fontSizeHalfPoints = 0;
        fontFamily.clear();
        foreground = QColor();
        background = QColor();
        alignment = Qt::AlignLeft;
        firstLineIndent = 0;
        leftIndent = 0;
        rightIndent = 0;
    }
};

static void applyCharFormat(QTextCursor& cursor, const RtfFormatState& state)
{
    QTextCharFormat fmt;
    if (state.bold)
        fmt.setFontWeight(QFont::Bold);
    if (state.italic)
        fmt.setFontItalic(true);
    if (state.underline)
        fmt.setFontUnderline(true);
    if (state.strikethrough)
        fmt.setFontStrikeOut(true);
    if (state.subscript)
        fmt.setVerticalAlignment(QTextCharFormat::AlignSubScript);
    if (state.superscript)
        fmt.setVerticalAlignment(QTextCharFormat::AlignSuperScript);
    if (state.fontSizeHalfPoints > 0)
        fmt.setFontPointSize(state.fontSizeHalfPoints / 2.0);
    if (!state.fontFamily.isEmpty())
        fmt.setFontFamilies({state.fontFamily});
    if (state.foreground.isValid())
        fmt.setForeground(state.foreground);
    if (state.background.isValid())
        fmt.setBackground(state.background);
    cursor.setCharFormat(fmt);
}

static void applyBlockFormat(QTextCursor& cursor, const RtfFormatState& state)
{
    QTextBlockFormat fmt;
    // setBlockFormat() replaces the whole format; carry over the page-break
    // policy so a \page flag set earlier in the paragraph survives the
    // \par that terminates it.
    fmt.setPageBreakPolicy(cursor.blockFormat().pageBreakPolicy());
    fmt.setAlignment(state.alignment);
    if (state.firstLineIndent != 0)
        fmt.setTextIndent(state.firstLineIndent / 15.0);
    if (state.leftIndent > 0)
        fmt.setLeftMargin(state.leftIndent / 15.0);
    if (state.rightIndent > 0)
        fmt.setRightMargin(state.rightIndent / 15.0);
    cursor.setBlockFormat(fmt);
}

static int parseColorTable(const QString& rtf, int i, QVector<QColor>& colorTable)
{
    // Parses {\colortbl;\redN\greenN\blueN;\redN\greenN\blueN;} starting just
    // past the "colortbl" control word. Returns the index of the closing '}'.
    QColor current;
    bool haveColor = false;
    while (i < rtf.length())
    {
        const QChar c = rtf[i];
        if (c == QLatin1Char('{'))
        {
            // Nested destination (e.g. \* ...) — skip it.
            int depth = 1;
            i++;
            while (i < rtf.length() && depth > 0)
            {
                const QChar sc = rtf[i];
                if (sc == QLatin1Char('\\') && i + 1 < rtf.length())
                {
                    i += 2;
                    continue;
                }
                if (sc == QLatin1Char('{'))
                    depth++;
                else if (sc == QLatin1Char('}'))
                    depth--;
                i++;
            }
        }
        else if (c == QLatin1Char('}'))
        {
            break;
        }
        else if (c == QLatin1Char(';'))
        {
            if (haveColor)
                colorTable.append(current);
            current = QColor();
            haveColor = false;
            i++;
        }
        else if (c == QLatin1Char('\\'))
        {
            i++;
            QString word;
            while (i < rtf.length() && rtf[i].isLetter())
            {
                word += rtf[i];
                i++;
            }
            int arg = 0;
            bool negative = false;
            if (i < rtf.length() && rtf[i] == QLatin1Char('-'))
            {
                negative = true;
                i++;
            }
            while (i < rtf.length() && rtf[i].isDigit())
            {
                arg = arg * 10 + (rtf[i].unicode() - QLatin1Char('0').unicode());
                i++;
            }
            if (negative)
                arg = -arg;
            if (i < rtf.length() && rtf[i] == QLatin1Char(' '))
                i++;
            if (word == QLatin1String("red"))
            {
                current.setRed(qBound(0, arg, 255));
                haveColor = true;
            }
            else if (word == QLatin1String("green"))
            {
                current.setGreen(qBound(0, arg, 255));
                haveColor = true;
            }
            else if (word == QLatin1String("blue"))
            {
                current.setBlue(qBound(0, arg, 255));
                haveColor = true;
            }
            // cyan/magenta/yellow/black/tint/shade/font are ignored.
        }
        else
        {
            i++;
        }
    }
    return i;
}

static bool loadRtfToDocument(const QString& rtf, QTextDocument* doc)
{
    if (rtf.isEmpty())
    {
        qWarning() << "RTF document is empty";
        return false;
    }

    QTextCursor cursor(doc);
    QStack<RtfFormatState> stateStack;
    RtfFormatState currentState;
    stateStack.push(currentState);

    // Color table parsing
    QVector<QColor> colorTable;
    colorTable.append(QColor(Qt::black)); // index 0 = auto

    int i = 0;

    while (i < rtf.length())
    {
        QChar c = rtf[i];

        if (c == QLatin1Char('{'))
        {
            // Sanity cap so a hostile document cannot grow the stack without bound.
            if (stateStack.size() >= 512)
            {
                qWarning() << "RTF group nesting too deep; aborting parse";
                return false;
            }
            stateStack.push(currentState);
            i++;
        }
        else if (c == QLatin1Char('}'))
        {
            if (stateStack.size() > 1)
            {
                currentState = stateStack.pop();
                applyCharFormat(cursor, currentState);
            }
            else
            {
                qWarning() << "RTF has an unmatched closing brace; aborting parse";
                return false;
            }
            i++;
        }
        else if (c == QLatin1Char('\\'))
        {
            i++;
            if (i >= rtf.length())
                break;

            QChar next = rtf[i];

            // Escaped special characters
            if (next == QLatin1Char('{') || next == QLatin1Char('}') || next == QLatin1Char('\\'))
            {
                cursor.insertText(QString(next));
                i++;
                continue;
            }

            // Line break
            if (next == QLatin1Char('\n') || next == QLatin1Char('\r'))
            {
                i++;
                continue;
            }

            // Hex-escaped byte: \'hh  (' is not a letter, so it is not caught
            // by the control-word reader below). 0xE9 -> "é", 0x93 -> " in
            // Windows-1252.
            if (next == QLatin1Char('\''))
            {
                i++;
                if (i + 2 <= rtf.length())
                {
                    QString hex = rtf.mid(i, 2);
                    bool ok = false;
                    int code = hex.toInt(&ok, 16);
                    if (ok)
                    {
                        QChar ch = fromCp1252Byte(code);
                        applyCharFormat(cursor, currentState);
                        cursor.insertText(QString(ch));
                    }
                    i += 2;
                }
                continue;
            }

            // Control word
            QString controlWord;
            bool hasNumeric = false;
            int numericArg = 0;
            bool negative = false;

            while (i < rtf.length() && rtf[i].isLetter())
            {
                controlWord += rtf[i];
                i++;
            }

            if (i < rtf.length() && rtf[i] == QLatin1Char('-'))
            {
                negative = true;
                i++;
            }

            while (i < rtf.length() && rtf[i].isDigit())
            {
                hasNumeric = true;
                numericArg =
                    qMin(numericArg * 10 + (rtf[i].unicode() - QLatin1Char('0').unicode()), 32767);
                i++;
            }
            if (negative)
                numericArg = -numericArg;

            // Skip space delimiter after control word
            if (i < rtf.length() && rtf[i] == QLatin1Char(' '))
                i++;

            // === Character formatting ===
            if (controlWord == QStringLiteral("b"))
            {
                currentState.bold = !hasNumeric || numericArg != 0;
            }
            else if (controlWord == QStringLiteral("i"))
            {
                currentState.italic = !hasNumeric || numericArg != 0;
            }
            else if (controlWord == QStringLiteral("ul") || controlWord == QStringLiteral("uld"))
            {
                currentState.underline = !hasNumeric || numericArg != 0;
            }
            else if (controlWord == QStringLiteral("ulnone") ||
                controlWord == QStringLiteral("ul0"))
            {
                currentState.underline = false;
            }
            else if (controlWord == QStringLiteral("strike") ||
                controlWord == QStringLiteral("striked"))
            {
                currentState.strikethrough = !hasNumeric || numericArg != 0;
            }
            else if (controlWord == QStringLiteral("strike0"))
            {
                currentState.strikethrough = false;
            }
            else if (controlWord == QStringLiteral("sub"))
            {
                currentState.subscript = true;
                currentState.superscript = false;
            }
            else if (controlWord == QStringLiteral("super"))
            {
                currentState.superscript = true;
                currentState.subscript = false;
            }
            else if (controlWord == QStringLiteral("nosupersub"))
            {
                currentState.subscript = false;
                currentState.superscript = false;
            }
            else if (controlWord == QStringLiteral("fs") && hasNumeric)
            {
                currentState.fontSizeHalfPoints = numericArg;
            }
            else if (controlWord == QStringLiteral("f") && hasNumeric)
            {
                // Font index - requires font table parsing; use default for now
            }
            else if (controlWord == QStringLiteral("cf") && hasNumeric)
            {
                if (numericArg >= 0 && numericArg < colorTable.size())
                    currentState.foreground = colorTable[numericArg];
            }
            else if (controlWord == QStringLiteral("cb") && hasNumeric)
            {
                if (numericArg >= 0 && numericArg < colorTable.size())
                    currentState.background = colorTable[numericArg];
            }
            else if (controlWord == QStringLiteral("highlight") && hasNumeric)
            {
                if (numericArg >= 0 && numericArg < colorTable.size())
                    currentState.background = colorTable[numericArg];
            }
            else if (controlWord == QStringLiteral("plain"))
            {
                currentState.reset();
            }

            // === Paragraph formatting ===
            else if (controlWord == QStringLiteral("page"))
            {
                // Writers commonly emit "\par\page": the \par already opened
                // a fresh (empty) paragraph, so flag it in place instead of
                // inserting another empty block.
                if (!cursor.block().text().isEmpty())
                    cursor.insertBlock();
                QTextBlockFormat bf = cursor.blockFormat();
                bf.setPageBreakPolicy(QTextFormat::PageBreak_AlwaysBefore);
                cursor.setBlockFormat(bf);
            }
            else if (controlWord == QStringLiteral("par"))
            {
                applyBlockFormat(cursor, currentState);
                cursor.insertBlock();
            }
            else if (controlWord == QStringLiteral("pard"))
            {
                currentState.alignment = Qt::AlignLeft;
                currentState.firstLineIndent = 0;
                currentState.leftIndent = 0;
                currentState.rightIndent = 0;
            }
            else if (controlWord == QStringLiteral("ql"))
            {
                currentState.alignment = Qt::AlignLeft;
            }
            else if (controlWord == QStringLiteral("qc"))
            {
                currentState.alignment = Qt::AlignCenter;
            }
            else if (controlWord == QStringLiteral("qr"))
            {
                currentState.alignment = Qt::AlignRight;
            }
            else if (controlWord == QStringLiteral("qj"))
            {
                currentState.alignment = Qt::AlignJustify;
            }
            else if (controlWord == QStringLiteral("fi") && hasNumeric)
            {
                currentState.firstLineIndent = numericArg;
            }
            else if (controlWord == QStringLiteral("li") && hasNumeric)
            {
                currentState.leftIndent = numericArg;
            }
            else if (controlWord == QStringLiteral("ri") && hasNumeric)
            {
                currentState.rightIndent = numericArg;
            }

            // === Special characters ===
            else if (controlWord == QStringLiteral("tab"))
            {
                cursor.insertText(QStringLiteral("\t"));
            }
            else if (controlWord == QStringLiteral("line"))
            {
                cursor.insertText(QString(QChar::LineSeparator));
            }
            else if (controlWord == QStringLiteral("cell"))
            {
                cursor.insertText(QStringLiteral("\t"));
            }
            else if (controlWord == QStringLiteral("row"))
            {
                cursor.insertBlock();
            }
            else if (controlWord == QStringLiteral("u") && hasNumeric)
            {
                // \uN is a signed 16-bit value; negatives wrap into Unicode.
                int code = numericArg;
                if (code < 0)
                    code += 65536;
                code &= 0xFFFF;
                QChar ch(static_cast<ushort>(code));
                applyCharFormat(cursor, currentState);
                cursor.insertText(QString(ch));
                // Skip the fallback that follows \uN: either a single byte,
                // or "\'hh" when the document is ANSI (common for Word RTF).
                if (i + 3 < rtf.length() && rtf[i] == QLatin1Char('\\') &&
                    rtf[i + 1] == QLatin1Char('\''))
                    i += 4;
                else if (i < rtf.length())
                    i++;
            }

            // === Tables and groups ===
            else if (controlWord == QStringLiteral("colortbl"))
            {
                i = parseColorTable(rtf, i, colorTable);
            }
            else if (controlWord == QStringLiteral("fonttbl") ||
                controlWord == QStringLiteral("stylesheet") ||
                controlWord == QStringLiteral("header") ||
                controlWord == QStringLiteral("footer") ||
                controlWord == QStringLiteral("headerf") ||
                controlWord == QStringLiteral("footerf") ||
                controlWord == QStringLiteral("headerl") ||
                controlWord == QStringLiteral("footerl") ||
                controlWord == QStringLiteral("headerr") ||
                controlWord == QStringLiteral("footerr") || controlWord == QStringLiteral("pict"))
            {
                // Skip these groups - fast-forward to matching close brace
                int depth = 1;
                while (i < rtf.length() && depth > 0)
                {
                    const QChar sc = rtf[i];
                    if (sc == QLatin1Char('\\') && i + 1 < rtf.length())
                    {
                        i += 2;
                        continue;
                    }
                    if (sc == QLatin1Char('{'))
                        depth++;
                    else if (sc == QLatin1Char('}'))
                        depth--;
                    i++;
                }
                // Pop the stack entry pushed for this group's '{' so the
                // format state stays balanced.
                if (stateStack.size() > 1)
                {
                    currentState = stateStack.pop();
                    applyCharFormat(cursor, currentState);
                }
            }
            else if (controlWord == QStringLiteral("*"))
            {
                // \* - skip this destination group
                int depth = 1;
                while (i < rtf.length() && depth > 0)
                {
                    const QChar sc = rtf[i];
                    if (sc == QLatin1Char('\\') && i + 1 < rtf.length())
                    {
                        i += 2;
                        continue;
                    }
                    if (sc == QLatin1Char('{'))
                        depth++;
                    else if (sc == QLatin1Char('}'))
                        depth--;
                    i++;
                }
                if (stateStack.size() > 1)
                {
                    currentState = stateStack.pop();
                    applyCharFormat(cursor, currentState);
                }
            }

            applyCharFormat(cursor, currentState);
        }
        else if (c == QLatin1Char('\r') || c == QLatin1Char('\n'))
        {
            i++;
        }
        else
        {
            applyCharFormat(cursor, currentState);
            cursor.insertText(QString(c));
            i++;
        }
    }

    if (stateStack.size() != 1)
    {
        qWarning() << "RTF has unterminated groups; aborting parse";
        return false;
    }
    return true;
}

static QString escapeRtfText(const QString& text)
{
    QString result;
    for (const QChar& c : text)
    {
        if (c == QLatin1Char('\\'))
            result += QStringLiteral("\\\\");
        else if (c == QLatin1Char('{'))
            result += QStringLiteral("\\{");
        else if (c == QLatin1Char('}'))
            result += QStringLiteral("\\}");
        else if (c == QLatin1Char('\n'))
            result += QStringLiteral("\\par ");
        else if (c == QChar::LineSeparator)
            result += QStringLiteral("\\line ");
        else if (c == QLatin1Char('\t'))
            result += QStringLiteral("\\tab ");
        else if (c.unicode() > 32767)
            // RTF \uN is signed 16-bit; >32767 must wrap negative
            result += QStringLiteral("\\u%1?").arg(static_cast<int>(c.unicode()) - 65536);
        else if (c.unicode() > 127)
            result += QStringLiteral("\\u%1?").arg(static_cast<int>(c.unicode()));
        else
            result += c;
    }
    return result;
}

bool RtfConverter::loadFromRtf(const QByteArray& rtfData, QTextDocument* doc)
{
    if (rtfData.isEmpty())
    {
        qWarning() << "RTF data is empty";
        return false;
    }

    // RTF is ANSI/Windows-1252 (or another code page) — not UTF-8. Decoding as
    // UTF-8 corrupts every non-ASCII byte, breaking literal text and \'hh
    // escapes that the parser below relies on.
    QString text = decodeWindows1252(rtfData);

    // Verify it looks like RTF
    if (!text.startsWith(QLatin1Char('{')) && !text.contains(QStringLiteral("\\rtf")))
    {
        qWarning() << "Invalid RTF format - missing RTF header or braces";
        return false;
    }

    doc->clear();
    return loadRtfToDocument(text, doc);
}

QByteArray RtfConverter::saveToRtf(const QTextDocument* doc)
{
    QString rtf;
    rtf += QStringLiteral("{\\rtf1\\ansi\\deff0\n");

    // Font table
    rtf += QStringLiteral("{\\fonttbl{\\f0\\fnil\\fcharset0 ");
    rtf += escapeRtfText(doc->defaultFont().family());
    rtf += QStringLiteral(";}}\n");

    // Color table - just black and white for minimal output
    rtf += QStringLiteral("{\\colortbl;\\red0\\green0\\blue0;\\red255\\green255\\blue255;}\n");

    // Defaults
    rtf += QStringLiteral("\\viewkind4\\uc1\\pard\\lang1033\\f0\\fs");
    rtf += QString::number(qRound(doc->defaultFont().pointSizeF() * 2));
    rtf += QStringLiteral("\n");

    QTextBlock block = doc->begin();
    while (block.isValid())
    {
        QTextBlockFormat blockFmt = block.blockFormat();

        const QTextBlock prevBlock = block.previous();
        const bool prevFlagged = prevBlock.isValid() &&
            doc->frameAt(prevBlock.position()) == doc->rootFrame() &&
            (prevBlock.blockFormat().pageBreakPolicy() & QTextFormat::PageBreak_AlwaysBefore);
        if ((blockFmt.pageBreakPolicy() & QTextFormat::PageBreak_AlwaysBefore) && !prevFlagged)
            rtf += QStringLiteral("\\page ");

        // Paragraph alignment
        if (blockFmt.alignment() == Qt::AlignCenter)
            rtf += QStringLiteral("\\qc ");
        else if (blockFmt.alignment() == Qt::AlignRight)
            rtf += QStringLiteral("\\qr ");
        else if (blockFmt.alignment() == Qt::AlignJustify)
            rtf += QStringLiteral("\\qj ");

        // Indent
        if (blockFmt.textIndent() != 0)
            rtf += QStringLiteral("\\fi%1 ").arg(qRound(blockFmt.textIndent() * 15));
        if (blockFmt.leftMargin() > 0)
            rtf += QStringLiteral("\\li%1 ").arg(static_cast<int>(blockFmt.leftMargin() * 15));
        if (blockFmt.rightMargin() > 0)
            rtf += QStringLiteral("\\ri%1 ").arg(static_cast<int>(blockFmt.rightMargin() * 15));

        for (QTextBlock::iterator it = block.begin(); !it.atEnd(); ++it)
        {
            QTextFragment fragment = it.fragment();
            if (!fragment.isValid())
                continue;

            QTextCharFormat charFmt = fragment.charFormat();
            QString text = fragment.text();

            // Open formatting
            bool bold = charFmt.fontWeight() >= QFont::Bold;
            bool italic = charFmt.fontItalic();
            bool underline = charFmt.fontUnderline();

            if (bold)
                rtf += QStringLiteral("\\b ");
            if (italic)
                rtf += QStringLiteral("\\i ");
            if (underline)
                rtf += QStringLiteral("\\ul ");

            if (charFmt.fontPointSize() > 0)
                rtf += QStringLiteral("\\fs%1 ").arg(qRound(charFmt.fontPointSize() * 2));

            rtf += escapeRtfText(text);

            // Close formatting
            if (bold)
                rtf += QStringLiteral("\\b0 ");
            if (italic)
                rtf += QStringLiteral("\\i0 ");
            if (underline)
                rtf += QStringLiteral("\\ulnone ");
        }

        rtf += QStringLiteral("\\par\n");
        block = block.next();
    }

    rtf += QStringLiteral("}\n");
    return rtf.toUtf8();
}
