cmake_minimum_required(VERSION 3.20)

set(CMAKE_CXX_STANDARD 17)
set(CMAKE_CXX_STANDARD_REQUIRED ON)
set(CMAKE_AUTOMOC ON)

find_package(Qt6 REQUIRED COMPONENTS Core)

add_library(ExamplePlugin SHARED
    ExamplePlugin.h
    ExamplePlugin.cpp
)

target_include_directories(ExamplePlugin PRIVATE
    ${CMAKE_SOURCE_DIR}/src
)

target_link_libraries(ExamplePlugin PRIVATE
    Qt6::Core
)

# Workaround for the Qt 6.7.0-6.7.2 qcomparehelpers.h bug (the _Float16
# IsFloatType_v explicit specialization lacks `inline`; see the top-level
# CMakeLists.txt). Fixed upstream in Qt 6.7.3, so only apply it to the
# affected range on Linux/GNU-style linkers. The top-level build sets
# Document_Editor_ALLOW_MULTIPLE_DEFINITION; recompute it if this directory
# is ever configured standalone.
if(NOT DEFINED Document_Editor_ALLOW_MULTIPLE_DEFINITION)
    set(Document_Editor_ALLOW_MULTIPLE_DEFINITION FALSE)
    if(CMAKE_SYSTEM_NAME STREQUAL "Linux"
            AND Qt6_VERSION VERSION_GREATER_EQUAL "6.7.0"
            AND Qt6_VERSION VERSION_LESS "6.7.3")
        set(Document_Editor_ALLOW_MULTIPLE_DEFINITION TRUE)
    endif()
endif()
if(Document_Editor_ALLOW_MULTIPLE_DEFINITION)
    target_link_options(ExamplePlugin PRIVATE -Wl,--allow-multiple-definition)
endif()

# Ensure the plugin is placed in a discoverable location
# LIBRARY covers shared libs (Linux/macOS), RUNTIME covers DLLs (Windows).
install(TARGETS ExamplePlugin
    LIBRARY DESTINATION ${CMAKE_INSTALL_BINDIR}/plugins
    RUNTIME DESTINATION ${CMAKE_INSTALL_BINDIR}/plugins
)

# During development, also drop the plugin next to the app binary so the
# PluginManager can discover it without a separate install step.
if(TARGET Document.Editor)
    add_custom_command(TARGET ExamplePlugin POST_BUILD
        COMMAND ${CMAKE_COMMAND} -E make_directory
                $<TARGET_FILE_DIR:Document.Editor>/plugins
        COMMAND ${CMAKE_COMMAND} -E copy_if_different
                $<TARGET_FILE:ExamplePlugin>
                $<TARGET_FILE_DIR:Document.Editor>/plugins/
        COMMENT "Copying ExamplePlugin next to Document.Editor"
    )
endif()
