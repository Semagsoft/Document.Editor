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
// libFuzzer target for DocxConverter::loadFromDocx.
//
// Build with:
//   cmake -B build -DCMAKE_BUILD_TYPE=Debug \
//     -DCMAKE_CXX_FLAGS="-fsanitize=fuzzer,address,undefined" \
//     -DCMAKE_EXE_LINKER_FLAGS="-fsanitize=fuzzer,address,undefined"
//   cmake --build build --target test_DocxFuzzer
//
// Run:
//   ./build/test/test_DocxFuzzer -max_len=100000 -max_total_time=60 ./corpus
//
// Feeds arbitrary bytes to the DOCX loader. AddressSanitizer and
// UndefinedBehaviorSanitizer catch memory safety issues; libFuzzer explores
// the input space to find crashes that unit tests miss.
#include <cstddef>
#include <cstdint>

#include <QColor>
#include <QMarginsF>
#include <QTextDocument>

#include "converters/DocxConverter.h"

extern "C" int LLVMFuzzerTestOneInput(const uint8_t* data, size_t size)
{
    QTextDocument doc;
    QMarginsF margins;
    QColor bg;
    DocxConverter::loadFromDocx(
        QByteArray(reinterpret_cast<const char*>(data), size), &doc, margins, bg);
    return 0;
}
