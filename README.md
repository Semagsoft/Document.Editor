# Document.Editor

A cross-platform rich text document editor built with Qt6 and C++17.

## Features

- Rich text editing with XAML, DOCX, ODT, HTML, RTF, and TXT support
- Multi-tab/MDI document interface
- Text-to-speech
- Spell checking
- FTP import/export
- Plugin architecture
- Multiple themes (Office 2010, Office 2013, Windows 8, Silver, Black)
- Page layout and print support
- Shape and chart insertion
- Word count, find/replace, and other editing tools

## Dependencies

- CMake 3.20+
- C++17 compiler
- Qt6 (Core, Gui, Widgets, PrintSupport, Network, TextToSpeech, Xml, Charts, Concurrent)

## Building

```bash
cmake -B build -DCMAKE_BUILD_TYPE=Release
cmake --build build
```

## Running the tests

```bash
QT_QPA_PLATFORM=offscreen ctest --test-dir build --output-on-failure
```

The suite needs no display; every test runs headlessly using Qt's offscreen
platform plugin.

## Installing / packaging

```bash
cmake --install build --prefix /usr/local   # binary, .desktop file, icon, docs
cpack --config build/CPackConfig.cmake      # DEB (Linux), TGZ; NSIS (Windows), DMG (macOS)
```

## Plugins

An example plugin lives in `plugins/example`. Plugins declare
`"apiVersion": 1` in their JSON metadata and are loaded only when enabled
in Options → Plugins. Plugins compiled against a different API version are
refused before any plugin code runs.

### Writing a plugin

A plugin is a shared library that exports a single class implementing `IPlugin`
(`src/plugins/IPlugin.h`). The plugin must:

1. **Inherit from `QObject` and `IPlugin`**, with `Q_OBJECT`, `Q_PLUGIN_METADATA`,
   and `Q_INTERFACES(IPlugin)`:

   ```cpp
   class MyPlugin : public QObject, public IPlugin
   {
       Q_OBJECT
       Q_PLUGIN_METADATA(IID "org.semagsoft.DocumentEditor.IPlugin" FILE "myplugin.json")
       Q_INTERFACES(IPlugin)

   public:
       QString name() const override;
       QString version() const override;
       QString description() const override;
       bool initialize(PluginContext* context) override;
       void shutdown() override;
   };
   ```

2. **Provide a JSON metadata file** (referenced by `Q_PLUGIN_METADATA`) with at
   least `"name"`, `"version"`, `"description"`, and `"apiVersion"`:
   ```json
   {
       "name": "MyPlugin",
       "version": "1.0.0",
       "description": "My Document.Editor plugin",
       "apiVersion": 1
   }
   ```
   The `"apiVersion"` must match `IPlugin::InterfaceVersion` (currently `1`),
   or the plugin is refused before any plugin code runs.

3. **Implement the `IPlugin` interface**:
   - `name()` — unique plugin name (duplicates are refused)
   - `version()` — user-facing version string
   - `description()` — human-readable description
   - `initialize(PluginContext*)` — called after loading; returns `false` to refuse
   - `shutdown()` — called before unloading

   `PluginContext` (`src/plugins/PluginContext.h`) gives the plugin access to the
   `MainWindow`, `DocumentManager`, `Settings`, and `PluginManager`.

4. **Build as a shared library** linking `Qt6::Core` and the source directory for
   includes. Install the `.so`/`.dll`/`.dylib` into the `plugins/` directory next
   to the `Document.Editor` binary so `PluginManager` can discover it.

   See `plugins/example/CMakeLists.txt` for a complete working example, including
   the Qt 6.7.0–6.7.2 linker workaround and the post-build copy rule that places
   the plugin next to the app binary during development.

FTP import/export supports both plaintext `ftp://` and FTPS (FTP over TLS,
`ftps://`). FTPS encrypts both the control and data channels; self-signed
server certificates are accepted so it works with typical user-configured
servers. The app warns before using plaintext `ftp://`.

## License

GPL v2 License — see LICENSE.
