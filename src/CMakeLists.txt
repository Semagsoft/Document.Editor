set(SOURCES
    app/Application.cpp
    app/Settings.cpp
    app/WindowSettings.cpp
    app/AppearanceSettings.cpp
    app/EditingSettings.cpp
    app/GeneralSettings.cpp
    app/TtsSettings.cpp
    app/PluginsSettings.cpp
    app/RecentFilesSettings.cpp
    mainwindow/ActionManager.cpp
    mainwindow/MainWindow.cpp
    mainwindow/ThemeManager.cpp
    mainwindow/StatusBarManager.cpp
    editor/DocumentEditor.cpp
    editor/DocumentTab.cpp
    editor/DocumentManager.cpp
    widgets/RulerWidget.cpp
    widgets/TableGridPicker.cpp
    widgets/SymbolPicker.cpp
    widgets/StyleGallery.cpp
    widgets/ObjectStyleGallery.cpp
    widgets/RibbonBar.cpp

    utils/DpiUtils.cpp
    dialogs/AboutDialog.cpp
    dialogs/GoToLineDialog.cpp
    dialogs/LineSpacingDialog.cpp
    dialogs/InsertTableDialog.cpp
    dialogs/InsertSymbolDialog.cpp
    dialogs/InsertLinkDialog.cpp
    dialogs/InsertDateDialog.cpp
    dialogs/InsertTimeDialog.cpp
    dialogs/InsertImageDialog.cpp
    dialogs/InsertShapeDialog.cpp
    dialogs/InsertChartDialog.cpp
    dialogs/ChartData.cpp
    dialogs/InsertVideoDialog.cpp
    dialogs/InsertLineDialog.cpp
    dialogs/FindDialog.cpp
    dialogs/ReplaceDialog.cpp
    dialogs/OptionsDialog.cpp
    dialogs/SpellCheckDialog.cpp
    utils/TextUtils.cpp
    utils/NetworkUtils.cpp
    utils/SpellChecker.cpp
    converters/FtpClient.cpp
    converters/DocxNumberingParser.cpp
    converters/DocxParagraphParser.cpp
    converters/DocxReader.cpp
    converters/DocxTableParser.cpp
    converters/DocxXmlUtils.cpp
    converters/XamlConverter.cpp
    converters/RtfConverter.cpp
    converters/DocxWriter.cpp
    converters/OdtReader.cpp
    converters/OdtWriter.cpp
    plugins/PluginManager.cpp
    plugins/PluginContext.cpp
    services/DocumentService.cpp
    services/ArchiveService.cpp
    services/InsertService.cpp
    services/ExportService.cpp
    services/PrintService.cpp
    services/SpellCheckHighlighter.cpp
)

set(HEADERS
    app/Application.h
    app/Settings.h
    app/WindowSettings.h
    app/AppearanceSettings.h
    app/EditingSettings.h
    app/GeneralSettings.h
    app/TtsSettings.h
    app/PluginsSettings.h
    app/RecentFilesSettings.h
    mainwindow/ActionManager.h
    mainwindow/MainWindow.h
    mainwindow/ThemeManager.h
    mainwindow/StatusBarManager.h
    editor/DocumentEditor.h
    editor/DocumentTab.h
    editor/DocumentManager.h
    widgets/RulerWidget.h
    widgets/TableGridPicker.h
    widgets/SymbolPicker.h
    widgets/StyleGallery.h
    widgets/ObjectStyleGallery.h
    widgets/RibbonBar.h

    utils/DpiUtils.h
    dialogs/AboutDialog.h
    dialogs/GoToLineDialog.h
    dialogs/LineSpacingDialog.h
    dialogs/InsertTableDialog.h
    dialogs/InsertSymbolDialog.h
    dialogs/InsertLinkDialog.h
    dialogs/InsertDateDialog.h
    dialogs/InsertTimeDialog.h
    dialogs/InsertImageDialog.h
    dialogs/InsertShapeDialog.h
    dialogs/InsertChartDialog.h
    dialogs/ChartData.h
    dialogs/InsertVideoDialog.h
    dialogs/InsertLineDialog.h
    dialogs/FindDialog.h
    dialogs/ReplaceDialog.h
    dialogs/OptionsDialog.h
    dialogs/SpellCheckDialog.h
    utils/TextUtils.h
    utils/NetworkUtils.h
    converters/FtpClient.h
    converters/XamlConverter.h
    converters/RtfConverter.h
    converters/DocxCommon.h
    converters/DocxConverter.h
    converters/DocxNumberingParser.h
    converters/DocxParagraphParser.h
    converters/DocxTableParser.h
    converters/DocxXmlUtils.h
    converters/OdtConverter.h
    converters/PageSetup.h
    plugins/IPlugin.h
    plugins/PluginManager.h
    plugins/PluginContext.h
    services/DocumentService.h
    services/ArchiveService.h
    services/InsertService.h
    services/ExportService.h
    services/PrintService.h
    services/SpellCheckHighlighter.h
)

set(RESOURCES
    ${CMAKE_SOURCE_DIR}/resources/resources.qrc
)

# STATIC (not OBJECT): the same object files are compiled once and reused by
# Document.Editor, every test target, and the DOCX fuzzer, but STATIC uses
# conventional link semantics instead of the non-link-unit OBJECT type.
add_library(de_objects STATIC ${SOURCES} ${HEADERS})

# AUTOMOC compiles every Q_OBJECT class in this library into one unity TU
# (de_objects_autogen/mocs_compilation.cpp) -- one of the longest-running
# compiles in the build, and therefore a frequent victim when the OOM killer
# terminates CI builds run with unlimited parallelism (exit 143,
# "Terminated"; see the --parallel cap in .github/workflows/build.yml).
# The file is generated metaobject boilerplate with no performance-sensitive
# code, so compile it at -O0: less optimizer memory/time, negligible
# runtime difference.
if(NOT MSVC)
    set_source_files_properties(
        ${CMAKE_CURRENT_BINARY_DIR}/de_objects_autogen/mocs_compilation.cpp
        PROPERTIES COMPILE_OPTIONS "-O0")
endif()

target_include_directories(de_objects PUBLIC ${CMAKE_CURRENT_SOURCE_DIR})
target_link_libraries(de_objects PUBLIC
    miniz
    Qt6::Core
    Qt6::Gui
    Qt6::Widgets
    Qt6::PrintSupport
    Qt6::Network
    Qt6::Xml
    Qt6::Charts
    Qt6::Concurrent
)
if(TARGET Qt6::TextToSpeech)
    target_link_libraries(de_objects PUBLIC Qt6::TextToSpeech)
endif()

# See Document_Editor_ALLOW_MULTIPLE_DEFINITION in the top-level
# CMakeLists.txt. PUBLIC so every consumer of de_objects (app, tests, fuzzer)
# inherits it -- the duplicate symbol originates in de_objects' own TUs, so a
# per-target workaround (e.g. only on ExamplePlugin) just moves the failure.
if(Document_Editor_ALLOW_MULTIPLE_DEFINITION)
    target_link_options(de_objects PUBLIC -Wl,--allow-multiple-definition)
endif()

add_executable(Document.Editor main.cpp ${RESOURCES})
target_link_libraries(Document.Editor PRIVATE de_objects)
