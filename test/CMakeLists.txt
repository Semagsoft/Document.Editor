find_package(Qt6 REQUIRED COMPONENTS Test)

function(add_document_editor_test test_name)
    add_executable(${test_name} ${ARGN})
    target_link_libraries(${test_name} PRIVATE de_objects Qt6::Test)
    add_test(NAME ${test_name} COMMAND ${test_name})
endfunction()

# Standalone utility tests
add_document_editor_test(test_TextUtils test_TextUtils.cpp)

add_document_editor_test(test_DpiUtils test_DpiUtils.cpp)

add_document_editor_test(test_SpellChecker test_SpellChecker.cpp)

add_document_editor_test(test_NetworkUtils test_NetworkUtils.cpp)

# Converter tests
add_document_editor_test(test_XamlConverter test_XamlConverter.cpp)

add_document_editor_test(test_RtfConverter test_RtfConverter.cpp)

add_document_editor_test(test_DocxConverter test_DocxConverter.cpp)
target_compile_definitions(test_DocxConverter PRIVATE
    DOCX_FIXTURE_DIR="${CMAKE_CURRENT_SOURCE_DIR}/fixtures")

add_document_editor_test(test_OdtConverter test_OdtConverter.cpp)
target_compile_definitions(test_OdtConverter PRIVATE
    ODT_FIXTURE_DIR="${CMAKE_CURRENT_SOURCE_DIR}/fixtures")

# Malformed-input / fuzz-style tests for all converters (security hardening).
add_document_editor_test(test_MalformedInput test_MalformedInput.cpp)

add_document_editor_test(test_FtpClient test_FtpClient.cpp)

# Editor tests
add_document_editor_test(test_DocumentEditor test_DocumentEditor.cpp)

add_document_editor_test(test_DocumentManager test_DocumentManager.cpp)

# Plugin tests
add_document_editor_test(test_PluginManager test_PluginManager.cpp)
# The example plugin is copied next to the app binary by its post_build rule
# ($<TARGET_FILE_DIR:Document.Editor>/plugins). Point the fixture there so the
# test looks where the plugin actually lands on every generator:
#   * single-config (Linux Make/Ninja):    build/src/plugins        ==
#     ${CMAKE_BINARY_DIR}/src/plugins
#   * multi-config (Windows VS/Ninja, macOS Xcode):
#     build/src/<Config>/plugins           (the ${CMAKE_BINARY_DIR}/src/plugins
#     form below is empty there, so the real plugin is never found).
target_compile_definitions(test_PluginManager PRIVATE
    PLUGIN_FIXTURE_DIR="$<TARGET_FILE_DIR:Document.Editor>/plugins")
# The test loads the real example plugin; make sure it is built and copied
# into the fixture directory first.
if(TARGET ExamplePlugin)
    add_dependencies(test_PluginManager ExamplePlugin)
endif()

# ---------------------------------------------------------------------------
# Test plugin with a mismatched apiVersion (refusal-path test).
#
# Declares apiVersion 99 in its metadata while IPlugin::InterfaceVersion is 1,
# so PluginManager must refuse it before any plugin code runs. Used by
# test_PluginManager::testMismatchedApiVersionRefused.
# ---------------------------------------------------------------------------
add_library(MismatchedApiVersionPlugin SHARED
    fixtures/MismatchedApiVersionPlugin.cpp
    fixtures/MismatchedApiVersionPlugin.h
)

target_include_directories(MismatchedApiVersionPlugin PRIVATE
    ${CMAKE_SOURCE_DIR}/src
)

target_link_libraries(MismatchedApiVersionPlugin PRIVATE Qt6::Core)

# Qt 6.7.0-6.7.2 qcomparehelpers.h _Float16 workaround (mirrors the top-level
# CMakeLists.txt and plugins/example/CMakeLists.txt).
if(NOT DEFINED Document_Editor_ALLOW_MULTIPLE_DEFINITION)
    set(Document_Editor_ALLOW_MULTIPLE_DEFINITION FALSE)
    if(CMAKE_SYSTEM_NAME STREQUAL "Linux"
            AND Qt6_VERSION VERSION_GREATER_EQUAL "6.7.0"
            AND Qt6_VERSION VERSION_LESS "6.7.3")
        set(Document_Editor_ALLOW_MULTIPLE_DEFINITION TRUE)
    endif()
endif()
if(Document_Editor_ALLOW_MULTIPLE_DEFINITION)
    target_link_options(MismatchedApiVersionPlugin PRIVATE -Wl,--allow-multiple-definition)
endif()

# Point the test at the built mismatched plugin so it can copy it into a
# temporary directory and load from there.
target_compile_definitions(test_PluginManager PRIVATE
    MISMATCHED_PLUGIN_PATH="$<TARGET_FILE:MismatchedApiVersionPlugin>")
if(TARGET MismatchedApiVersionPlugin)
    add_dependencies(test_PluginManager MismatchedApiVersionPlugin)
endif()

# Settings test
add_document_editor_test(test_Settings test_Settings.cpp)

# ThemeManager test
add_document_editor_test(test_ThemeManager test_ThemeManager.cpp)

# SpellCheckHighlighter test
add_document_editor_test(test_SpellCheckHighlighter test_SpellCheckHighlighter.cpp)

# DocumentService test
add_document_editor_test(test_DocumentService test_DocumentService.cpp)

# Roundtrip/regression tests (converter roundtrips, isSafeFilePath)
add_document_editor_test(test_RoundTrip test_RoundTrip.cpp)
target_compile_definitions(test_RoundTrip PRIVATE
    DOCX_FIXTURE_DIR="${CMAKE_CURRENT_SOURCE_DIR}/fixtures")

# ---------------------------------------------------------------------------
# libFuzzer target for the DOCX converter (security hardening).
#
# MANUAL ONLY — intentionally NOT registered with add_test(). It runs until it
# finds a crash or hits a time limit, which is incompatible with ctest's
# per-test timeout model. Build and run it manually (see below).
#
# Built with AddressSanitizer + UndefinedBehaviorSanitizer + libFuzzer.
# Requires clang++ (g++ does not support -fsanitize=fuzzer).
#
# Build manually:
#   CXX=clang++ cmake -B build -DCMAKE_BUILD_TYPE=Debug
#   cmake --build build --target test_DocxFuzzer
#
# Run manually:
#   ./build/test/test_DocxFuzzer -max_len=100000 -max_total_time=60 ./corpus
# ---------------------------------------------------------------------------
# Upstream Clang only (STREQUAL, not MATCHES): AppleClang (Xcode) also
# matches "Clang" as a substring, but Apple's toolchain ships no libFuzzer
# runtime (libclang_rt.fuzzer_osx.a is absent), so linking this target fails
# on macOS. Homebrew LLVM clang reports compiler id "Clang" and does ship
# the runtime, so manual fuzzing on macOS still works with it.
if(CMAKE_CXX_COMPILER_ID STREQUAL "Clang")
    add_executable(test_DocxFuzzer test_DocxFuzzer.cpp)
    target_link_libraries(test_DocxFuzzer PRIVATE de_objects)
    target_compile_options(test_DocxFuzzer PRIVATE
        -fsanitize=fuzzer,address,undefined
        -Wno-literal-conversion)
    target_link_options(test_DocxFuzzer PRIVATE
        -fsanitize=fuzzer,address,undefined
        -fno-omit-frame-pointer)
else()
    message(STATUS "test_DocxFuzzer skipped: requires upstream clang++ (current CXX: ${CMAKE_CXX_COMPILER_ID}; AppleClang/Xcode ships no libFuzzer runtime)")
endif()
