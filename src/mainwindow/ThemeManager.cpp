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
****************************************************************************/
#include "ThemeManager.h"

#include <QApplication>
#include <QColor>
#include <QDir>
#include <QFile>
#include <QPalette>
#include <QStandardPaths>
#include <QStyle>
#include <QStyleFactory>
#include <QStyleHints>
#include <QTextStream>

// ---------------------------------------------------------------------------
// System theme: Omarchy / macOS / Windows integration
//
// Omarchy stages the active theme's palette at
//   ~/.local/state/omarchy/current/theme/colors.toml
// (with a fallback at ~/.config/omarchy/current/theme/colors.toml).
// The file is simple TOML: `key = "#rrggbb"` plus a `mode = "dark"|"light"`.
// We parse just the keys we need; no full TOML parser is required.
//
// On macOS and Windows (or when Omarchy is absent), we fall back to
// QStyleHints::colorScheme() to pick light or dark.
//
// ---------------------------------------------------------------------------
namespace
{

struct SystemColors
{
    QColor background;
    QColor foreground;
    QColor accent;
    QColor selection;
    QColor selectionForeground;
    QColor selectionBackground;
    QColor muted;
    QColor lighterBackground;
    QColor darkBackground;
    bool isDark = true;
};

// Parse a single TOML line `key = value` into key and value, trimming
// whitespace and stripping surrounding quotes from the value. Handles
// arbitrary whitespace around the `=` and TOML inline comments (#...).
static bool parseTomlLine(const QString& line, QString& key, QString& value)
{
    int eqIdx = line.indexOf(QLatin1Char('='));
    if (eqIdx < 0)
        return false;
    key = line.left(eqIdx).trimmed();

    // Extract the raw value after '=', stripping TOML inline comments.
    // A '#' outside quotes starts a comment; handle quoted values first.
    QString raw = line.mid(eqIdx + 1).trimmed();
    if (raw.startsWith(QLatin1Char('"')))
    {
        int end = raw.indexOf(QLatin1Char('"'), 1);
        if (end > 0)
            value = raw.mid(1, end - 1);
        else
            value = raw.mid(1); // unterminated quote, take the rest
    }
    else
    {
        // Unquoted value: strip inline comment.
        int commentIdx = raw.indexOf(QLatin1Char('#'));
        if (commentIdx >= 0)
            raw = raw.left(commentIdx).trimmed();
        value = raw;
    }
    return true;
}

static QColor parseColor(const QString& hex, const QColor& fallback)
{
    QColor c(hex);
    return c.isValid() ? c : fallback;
}

static SystemColors loadOmarchyColors()
{
    SystemColors colors;
    // Defaults: dark theme fallback.
    colors.background = QColor(45, 45, 48);
    colors.foreground = QColor(230, 230, 230);
    colors.accent = QColor(0, 122, 204);
    colors.selection = QColor(0, 122, 204);
    colors.selectionForeground = Qt::white;
    colors.selectionBackground = QColor(0, 122, 204);
    colors.muted = QColor(150, 150, 150);
    colors.lighterBackground = QColor(60, 60, 64);
    colors.darkBackground = QColor(30, 30, 32);
    colors.isDark = true;

    const QStringList paths = {
        QStringLiteral("%1/.local/state/omarchy/current/theme/colors.toml").arg(QDir::homePath()),
        QStringLiteral("%1/.config/omarchy/current/theme/colors.toml").arg(QDir::homePath()),
    };

    for (const QString& path : paths)
    {
        QFile file(path);
        if (!file.open(QIODevice::ReadOnly | QIODevice::Text))
            continue;

        while (!file.atEnd())
        {
            QString line = QString::fromUtf8(file.readLine()).trimmed();
            if (line.isEmpty() || line.startsWith(QLatin1Char('#')))
                continue;

            QString key, value;
            if (!parseTomlLine(line, key, value))
                continue;

            if (key == QLatin1String("mode"))
                colors.isDark = (value != QLatin1String("light"));
            else if (key == QLatin1String("background"))
                colors.background = parseColor(value, colors.background);
            else if (key == QLatin1String("foreground"))
                colors.foreground = parseColor(value, colors.foreground);
            else if (key == QLatin1String("accent"))
                colors.accent = parseColor(value, colors.accent);
            else if (key == QLatin1String("selection"))
                colors.selection = parseColor(value, colors.selection);
            else if (key == QLatin1String("selection_foreground"))
                colors.selectionForeground = parseColor(value, colors.selectionForeground);
            else if (key == QLatin1String("selection_background"))
                colors.selectionBackground = parseColor(value, colors.selectionBackground);
            else if (key == QLatin1String("muted"))
                colors.muted = parseColor(value, colors.muted);
            else if (key == QLatin1String("lighter_background"))
                colors.lighterBackground = parseColor(value, colors.lighterBackground);
            else if (key == QLatin1String("dark_background"))
                colors.darkBackground = parseColor(value, colors.darkBackground);
        }
        file.close();
        break; // Use the first file found.
    }

    return colors;
}

// Fallback when Omarchy is absent: use the platform color scheme.
static SystemColors loadPlatformColors()
{
    SystemColors colors;
    const auto scheme = qApp->styleHints()->colorScheme();
    if (scheme == Qt::ColorScheme::Light)
    {
        colors.isDark = false;
        colors.background = QColor(255, 255, 255);
        colors.foreground = QColor(0, 0, 0);
        colors.accent = QColor(0, 102, 204);
        colors.selection = QColor(0, 102, 204);
        colors.selectionForeground = Qt::white;
        colors.selectionBackground = QColor(0, 102, 204);
        colors.muted = QColor(150, 150, 150);
        colors.lighterBackground = QColor(241, 241, 241);
        colors.darkBackground = QColor(222, 222, 222);
    }
    return colors;
}

// Build a QSS string from the system colors. Mirrors the structure of the
// static theme QSS files so all ribbon/contextual/MDI widgets are styled.
static QString buildSystemQss(const SystemColors& c)
{
    QString accent = c.accent.name();
    QString darker = c.accent.darker(120).name();
    QString bg = c.background.name();
    QString fg = c.foreground.name();
    QString muted = c.muted.name();
    QString selBg = c.selectionBackground.name();
    QString selFg = c.selectionForeground.name();
    QString lighter = c.lighterBackground.name();
    QString darkBg = c.darkBackground.name();

    QString qss;
    QTextStream s(&qss);

    s << QStringLiteral("QMainWindow { background: %1; color: %2; }\n").arg(bg, fg);
    s << QStringLiteral("QMenuBar { background: %1; color: %2; }\n").arg(bg, fg);
    s << QStringLiteral("QMenuBar::item:selected { background: %1; color: %2; }\n").arg(darker, fg);
    s << QStringLiteral("QToolBar { background: %1; border: none; spacing: 4px; }\n").arg(bg);
    s << QStringLiteral("QToolButton { border: 1px solid transparent; border-radius: 2px; padding: "
                        "2px; color: %1; }\n")
             .arg(fg);
    s << QStringLiteral("QToolButton:hover { background: %1; border-color: %2; }\n")
             .arg(lighter, accent);
    s << QStringLiteral("QToolButton:pressed, QToolButton:checked { background: %1; }\n")
             .arg(darker);
    s << QStringLiteral("QStatusBar { background: %1; color: %2; }\n").arg(bg, fg);
    s << QStringLiteral("QMdiArea { background: %1; color: %2; }\n").arg(bg, fg);
    s << QStringLiteral("QMenu { background: %1; color: %2; border: 1px solid %3; }\n")
             .arg(bg, fg, muted);
    s << QStringLiteral("QMenu::item:selected { background: %1; color: %2; }\n").arg(selBg, selFg);
    s << QStringLiteral("QTabBar#RibbonContextualTabBar::tab { background: %1; color: %2; border: "
                        "1px solid %3; font-weight: bold; }\n")
             .arg(accent, fg, muted);
    s << QStringLiteral(
        "QTabBar#RibbonContextualTabBar::tab:selected { background: %1; color: %2; }\n")
             .arg(darker, fg);
    s << QStringLiteral("QTabWidget[contextualActive=\"true\"] QTabBar::tab:selected { background: "
                        "transparent; color: %1; }\n")
             .arg(fg);
    s << QStringLiteral(
        "QGroupBox { border: 1px solid %1; border-radius: 4px; margin-top: 12px; color: %2; }\n")
             .arg(muted, fg);
    s << QStringLiteral(
        "QGroupBox::title { subcontrol-origin: margin; left: 10px; padding: 0 4px; color: %2; }\n")
             .arg(muted, fg);

    return qss;
}

// Combine Omarchy colors with platform color scheme fallback. Tries Omarchy
// first; if no Omarchy colors.toml is found, uses QStyleHints::colorScheme().
static SystemColors loadSystemColors()
{
    SystemColors c = loadOmarchyColors();

    const QStringList paths = {
        QStringLiteral("%1/.local/state/omarchy/current/theme/colors.toml").arg(QDir::homePath()),
        QStringLiteral("%1/.config/omarchy/current/theme/colors.toml").arg(QDir::homePath()),
    };
    bool omarchyFound = false;
    for (const QString& path : paths)
    {
        if (QFile::exists(path))
        {
            omarchyFound = true;
            break;
        }
    }
    if (!omarchyFound)
        c = loadPlatformColors();
    return c;
}

} // namespace

ThemeManager::ThemeManager(QObject* parent) : QObject(parent)
{
    setTheme(Office2010Blue);
}

ThemeManager::Theme ThemeManager::currentTheme() const
{
    return m_currentTheme;
}

void ThemeManager::setTheme(Theme theme)
{
    m_currentTheme = theme;

    setPalette(theme);

    QString stylesheet = loadStylesheet(theme);
    qApp->setStyleSheet(stylesheet);

    emit themeChanged(theme);
}

void ThemeManager::setPalette(Theme theme) const
{
    QPalette pal;
    switch (theme)
    {
    case Office2010Blue:
        pal.setColor(QPalette::Window, QColor(222, 234, 246));
        pal.setColor(QPalette::WindowText, Qt::black);
        pal.setColor(QPalette::Base, Qt::white);
        pal.setColor(QPalette::AlternateBase, QColor(222, 234, 246));
        pal.setColor(QPalette::ToolTipBase, QColor(255, 255, 220));
        pal.setColor(QPalette::ToolTipText, Qt::black);
        pal.setColor(QPalette::Text, Qt::black);
        pal.setColor(QPalette::Button, QColor(222, 234, 246));
        pal.setColor(QPalette::ButtonText, Qt::black);
        pal.setColor(QPalette::BrightText, Qt::red);
        pal.setColor(QPalette::Link, QColor(0, 102, 204));
        pal.setColor(QPalette::Highlight, QColor(0, 102, 204));
        pal.setColor(QPalette::HighlightedText, Qt::white);
        break;
    case Office2010Black:
        pal.setColor(QPalette::Window, QColor(80, 80, 80));
        pal.setColor(QPalette::WindowText, Qt::white);
        pal.setColor(QPalette::Base, QColor(60, 60, 60));
        pal.setColor(QPalette::AlternateBase, QColor(80, 80, 80));
        pal.setColor(QPalette::ToolTipBase, QColor(255, 255, 220));
        pal.setColor(QPalette::ToolTipText, Qt::black);
        pal.setColor(QPalette::Text, Qt::white);
        pal.setColor(QPalette::Button, QColor(80, 80, 80));
        pal.setColor(QPalette::ButtonText, Qt::white);
        pal.setColor(QPalette::BrightText, Qt::red);
        pal.setColor(QPalette::Link, QColor(102, 153, 255));
        pal.setColor(QPalette::Highlight, QColor(102, 153, 255));
        pal.setColor(QPalette::HighlightedText, Qt::black);
        break;
    case Office2010Silver:
        pal.setColor(QPalette::Window, QColor(196, 199, 207));
        pal.setColor(QPalette::WindowText, Qt::black);
        pal.setColor(QPalette::Base, Qt::white);
        pal.setColor(QPalette::AlternateBase, QColor(196, 199, 207));
        pal.setColor(QPalette::ToolTipBase, QColor(255, 255, 220));
        pal.setColor(QPalette::ToolTipText, Qt::black);
        pal.setColor(QPalette::Text, Qt::black);
        pal.setColor(QPalette::Button, QColor(196, 199, 207));
        pal.setColor(QPalette::ButtonText, Qt::black);
        pal.setColor(QPalette::BrightText, Qt::red);
        pal.setColor(QPalette::Link, QColor(0, 102, 204));
        pal.setColor(QPalette::Highlight, QColor(84, 106, 141));
        pal.setColor(QPalette::HighlightedText, Qt::white);
        break;
    case Office2013:
        pal.setColor(QPalette::Window, QColor(255, 255, 255));
        pal.setColor(QPalette::WindowText, QColor(68, 68, 68));
        pal.setColor(QPalette::Base, Qt::white);
        pal.setColor(QPalette::AlternateBase, QColor(241, 241, 241));
        pal.setColor(QPalette::ToolTipBase, QColor(255, 255, 220));
        pal.setColor(QPalette::ToolTipText, Qt::black);
        pal.setColor(QPalette::Text, QColor(68, 68, 68));
        pal.setColor(QPalette::Button, QColor(225, 225, 225));
        pal.setColor(QPalette::ButtonText, QColor(68, 68, 68));
        pal.setColor(QPalette::BrightText, Qt::red);
        pal.setColor(QPalette::Link, QColor(0, 102, 204));
        pal.setColor(QPalette::Highlight, QColor(0, 114, 198));
        pal.setColor(QPalette::HighlightedText, Qt::white);
        break;
    case Windows8:
        pal.setColor(QPalette::Window, QColor(241, 241, 241));
        pal.setColor(QPalette::WindowText, QColor(30, 30, 30));
        pal.setColor(QPalette::Base, Qt::white);
        pal.setColor(QPalette::AlternateBase, QColor(241, 241, 241));
        pal.setColor(QPalette::ToolTipBase, QColor(255, 255, 220));
        pal.setColor(QPalette::ToolTipText, Qt::black);
        pal.setColor(QPalette::Text, QColor(30, 30, 30));
        pal.setColor(QPalette::Button, QColor(225, 225, 225));
        pal.setColor(QPalette::ButtonText, QColor(30, 30, 30));
        pal.setColor(QPalette::BrightText, Qt::red);
        pal.setColor(QPalette::Link, QColor(0, 102, 204));
        pal.setColor(QPalette::Highlight, QColor(0, 114, 198));
        pal.setColor(QPalette::HighlightedText, Qt::white);
        break;
    case Dark: {
        QColor window(45, 45, 48);
        QColor base(30, 30, 32);
        QColor text(230, 230, 230);
        QColor button(55, 55, 58);
        QColor accent(0, 122, 204);
        pal.setColor(QPalette::Window, window);
        pal.setColor(QPalette::WindowText, text);
        pal.setColor(QPalette::Base, base);
        pal.setColor(QPalette::AlternateBase, window);
        pal.setColor(QPalette::ToolTipBase, QColor(255, 255, 220));
        pal.setColor(QPalette::ToolTipText, Qt::black);
        pal.setColor(QPalette::Text, text);
        pal.setColor(QPalette::Button, button);
        pal.setColor(QPalette::ButtonText, text);
        pal.setColor(QPalette::BrightText, Qt::red);
        pal.setColor(QPalette::Link, accent);
        pal.setColor(QPalette::Highlight, accent);
        pal.setColor(QPalette::HighlightedText, Qt::white);
        break;
    }
    case System: {
        SystemColors c = loadSystemColors();
        pal.setColor(QPalette::Window, c.background);
        pal.setColor(QPalette::WindowText, c.foreground);
        pal.setColor(QPalette::Base, c.background);
        pal.setColor(QPalette::AlternateBase, c.lighterBackground);
        pal.setColor(QPalette::ToolTipBase, QColor(255, 255, 220));
        pal.setColor(QPalette::ToolTipText, c.foreground);
        pal.setColor(QPalette::Text, c.foreground);
        pal.setColor(QPalette::Button, c.background);
        pal.setColor(QPalette::ButtonText, c.foreground);
        pal.setColor(QPalette::BrightText, c.accent);
        pal.setColor(QPalette::Link, c.accent);
        pal.setColor(QPalette::Highlight, c.selectionBackground);
        pal.setColor(QPalette::HighlightedText, c.selectionForeground);
        break;
    }
    }
    qApp->setPalette(pal);
}

QString ThemeManager::loadStylesheet(Theme theme) const
{
    QString path;
    switch (theme)
    {
    case Office2010Blue:
        path = QStringLiteral(":/styles/office2010blue.qss");
        break;
    case Office2010Silver:
        path = QStringLiteral(":/styles/office2010silver.qss");
        break;
    case Office2010Black:
        path = QStringLiteral(":/styles/office2010black.qss");
        break;
    case Office2013:
        path = QStringLiteral(":/styles/office2013.qss");
        break;
    case Windows8:
        path = QStringLiteral(":/styles/windows8.qss");
        break;
    case Dark:
        path = QStringLiteral(":/styles/dark.qss");
        break;
    case System:
        return buildSystemQss(loadSystemColors());
    }

    QFile file(path);
    if (!file.open(QIODevice::ReadOnly | QIODevice::Text))
        return {};

    QTextStream stream(&file);
    return stream.readAll();
}
