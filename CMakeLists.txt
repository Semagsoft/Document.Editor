cmake_minimum_required(VERSION 3.20)

# Single source of truth for the version: version.txt is read here so the
# CMake PROJECT_VERSION and version.txt can never drift apart.
file(STRINGS "${CMAKE_SOURCE_DIR}/version.txt" _VERSION_TEXT
    LIMIT_COUNT 1
    REGEX "^[0-9]+")
string(STRIP "${_VERSION_TEXT}" _VERSION)
project(Document.Editor VERSION ${_VERSION} LANGUAGES C CXX)

set(CMAKE_CXX_STANDARD 17)
set(CMAKE_CXX_STANDARD_REQUIRED ON)
set(CMAKE_CXX_EXTENSIONS OFF)
set(CMAKE_AUTOMOC ON)
set(CMAKE_AUTORCC ON)

# Must come before any add_subdirectory() so nested projects (and the
# example plugin) can rely on CMAKE_INSTALL_BINDIR etc. being defined.
include(GNUInstallDirs)

find_package(Qt6 REQUIRED COMPONENTS
    Core
    Gui
    Widgets
    PrintSupport
    Network
    Xml
    Charts
    Concurrent
)

# Text-to-speech is optional: not all Qt 6 distributions ship QtTextToSpeech
# (e.g. it is unavailable as an aqtinstall module for Qt 6.6+). Detect it
# separately so the build doesn't fail when it is missing.
find_package(Qt6 COMPONENTS TextToSpeech)
if(TARGET Qt6::TextToSpeech)
    set(Document_Editor_HAVE_TTS TRUE)
else()
    set(Document_Editor_HAVE_TTS FALSE)
endif()

# Workaround for a Qt 6.7.0-6.7.2 header bug: qcomparehelpers.h declares the
# explicit specialization QtPrivate::IsFloatType_v<NativeFloat16Type>
# (_Float16 on GNU targets) WITHOUT `inline` (fixed upstream in 6.7.3/6.8.0).
# Every translation unit that odr-uses it -- including moc output -- therefore
# emits a strong definition, and linking any executable that combines two or
# more such TUs (the app, every test linking de_objects, ExamplePlugin) fails
# with "multiple definition of QtPrivate::IsFloatType_v<_Float16>".
# The definitions are identical (a constexpr bool), so keeping the first is
# safe. Scope the linker flag to the affected Qt range on Linux (GNU-style
# linkers) only; delete this when the minimum supported Qt exceeds 6.7.2.
set(Document_Editor_ALLOW_MULTIPLE_DEFINITION FALSE)
if(CMAKE_SYSTEM_NAME STREQUAL "Linux"
        AND NOT CMAKE_CXX_COMPILER_ID MATCHES "MSVC"
        AND Qt6_VERSION VERSION_GREATER_EQUAL "6.7.0"
        AND Qt6_VERSION VERSION_LESS "6.7.3")
    set(Document_Editor_ALLOW_MULTIPLE_DEFINITION TRUE)
endif()

# Enable compiler warnings so issues are surfaced in CI. -Werror keeps the
# tree warning-free; -Wsfinae-incomplete is disabled because Qt's moc output
# trips it on GCC (it forward-declares the class being defined). This flag is
# GCC-specific and is not recognized by clang.
if(MSVC)
    add_compile_options(/W4)
else()
    add_compile_options(-Wall -Wextra -Werror)
    if(CMAKE_CXX_COMPILER_ID MATCHES "GNU")
        add_compile_options($<$<COMPILE_LANGUAGE:CXX>:-Wno-sfinae-incomplete>)
    endif()
endif()

add_compile_definitions(APP_VERSION="${PROJECT_VERSION}")
if(Document_Editor_HAVE_TTS)
    add_compile_definitions(Document_Editor_HAVE_TTS=1)
endif()

add_subdirectory(third_party/miniz)
add_subdirectory(src)

# Clang's -fsanitize=address links GCC's libasan.so dynamically on Ubuntu,
# conflicting with clang's own ASan instrumentation ("incompatible ASan
# runtimes"). Remove -lasan -lubsan from CMake's implicit link libraries so
# clang links its own compiler-rt static ASan runtime instead.
if(CMAKE_CXX_COMPILER_ID MATCHES "Clang"
        AND CMAKE_CXX_FLAGS MATCHES "fsanitize=address")
    list(REMOVE_ITEM CMAKE_C_IMPLICIT_LINK_LIBRARIES asan ubsan)
    list(REMOVE_ITEM CMAKE_CXX_IMPLICIT_LINK_LIBRARIES asan ubsan)
endif()

# Example plugin — built so the plugin loading path is exercised.
add_subdirectory(plugins/example)

enable_testing()
add_subdirectory(test)

# Install
install(TARGETS Document.Editor
    RUNTIME DESTINATION ${CMAKE_INSTALL_BINDIR}
)
install(FILES README.md LICENSE
    DESTINATION ${CMAKE_INSTALL_DOCDIR}
)
# Linux desktop integration: icon + .desktop entry so the app shows up in
# application menus.
install(FILES resources/icons/app.png
    DESTINATION ${CMAKE_INSTALL_DATADIR}/icons/hicolor/64x64/apps
    RENAME document-editor.png
)
install(FILES packaging/document-editor.desktop
    DESTINATION ${CMAKE_INSTALL_DATADIR}/applications
)

# CPack
set(CPACK_PACKAGE_NAME "Document.Editor")
set(CPACK_PACKAGE_VERSION "${PROJECT_VERSION}")
set(CPACK_PACKAGE_VENDOR "Semagsoft")
set(CPACK_PACKAGE_DESCRIPTION_SUMMARY "A cross-platform rich text document editor built with Qt6 and C++17")
set(CPACK_RESOURCE_FILE_LICENSE "${CMAKE_SOURCE_DIR}/LICENSE")
set(CPACK_RESOURCE_FILE_README "${CMAKE_SOURCE_DIR}/README.md")

if(WIN32)
    set(CPACK_GENERATOR "NSIS")
elseif(APPLE)
    set(CPACK_GENERATOR "DMG")
else()
    set(CPACK_GENERATOR "DEB;TGZ")
endif()

# DEB metadata: without dependencies and a maintainer the package installs
# broken on a clean machine.
set(CPACK_DEBIAN_PACKAGE_MAINTAINER "Semagsoft")
set(CPACK_DEBIAN_PACKAGE_SECTION "editors")
set(CPACK_DEBIAN_PACKAGE_PRIORITY "optional")
set(CPACK_DEBIAN_PACKAGE_HOMEPAGE "https://github.com/Semagsoft/Document.Editor")
set(CPACK_DEBIAN_PACKAGE_DESCRIPTION
    "A cross-platform rich text document editor built with Qt6.\n\
 Supports XAML, DOCX, HTML, RTF and plain text, multi-tab editing,\n\
 plugins, themes, page layout and print support.")
set(CPACK_DEBIAN_PACKAGE_DEPENDS
    "libqt6core6, libqt6gui6, libqt6widgets6, libqt6network6, libqt6printsupport6, libqt6xml6, libqt6charts6, libqt6concurrent6")
if(Document_Editor_HAVE_TTS)
    list(APPEND CPACK_DEBIAN_PACKAGE_DEPENDS "libqt6texttospeech6")
endif()
set(CPACK_PACKAGE_CONTACT "Semagsoft")

include(CPack)
