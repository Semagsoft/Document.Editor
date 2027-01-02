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
** 51 Franklin Street, Fifth Floor, Boston, MA 02110 USA.
**
****************************************************************************/
#include "OdtConverter.h"

#include "miniz.h"

#include <QByteArray>
#include <QColor>
#include <QDebug>
#include <QDir>
#include <QDomDocument>
#include <QDomElement>
#include <QImage>
#include <QMarginsF>
#include <QSet>
#include <QTextBlockFormat>
#include <QTextCharFormat>
#include <QTextCursor>
#include <QTextDocument>
#include <QTextImageFormat>
#include <QTextList>
#include <QTextListFormat>
#include <QTextTable>
#include <QTextTableCellFormat>
#include <QUrl>
#include <QUuid>
#include <QXmlStreamReader>

#include <climits>
#include <new>

// ODF (OpenDocument) namespace URIs.
static const QString NS_OFFICE = QStringLiteral("urn:oasis:names:tc:opendocument:xmlns:office:1.0");
static const QString NS_TEXT = QStringLiteral("urn:oasis:names:tc:opendocument:xmlns:text:1.0");
static const QString NS_TABLE = QStringLiteral("urn:oasis:names:tc:opendocument:xmlns:table:1.0");
static const QString NS_DRAW = QStringLiteral("urn:oasis:names:tc:opendocument:xmlns:drawing:1.0");
static const QString NS_STYLE = QStringLiteral("urn:oasis:names:tc:opendocument:xmlns:style:1.0");
static const QString NS_FO = QStringLiteral("urn:oasis:names:tc:opendocument:xmlns:fo:1.0");
// LibreOffice writes the legacy ODF 1.0 FO namespace URI; normalize it.
static const QString NS_FO_LEGACY =
    QStringLiteral("urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0");
static const QString NS_SVG =
    QStringLiteral("urn:oasis:names:tc:opendocument:xmlns:svg-compatible:1.0");
static const QString NS_XLINK = QStringLiteral("http://www.w3.org/1999/xlink");

static const QString CONTENT_XML = QStringLiteral("content.xml");
static const QString STYLES_XML = QStringLiteral("styles.xml");
static const QString PICTURES_DIR = QStringLiteral("Pictures/");

// Converts an ODF length (e.g. "21cm", "8.5in", "12pt") to pixels at 96 DPI.
static inline qreal odtLengthToPx(QStringView value)
{
    QStringView v = value.trimmed();
    if (v.isEmpty())
        return -1;
    qreal factor = 96.0; // bare numbers are treated as pixels
    if (v.endsWith(QLatin1String("cm"), Qt::CaseInsensitive))
    {
        factor = 96.0 / 2.54;
        v = v.chopped(2);
    }
    else if (v.endsWith(QLatin1String("mm"), Qt::CaseInsensitive))
    {
        factor = 96.0 / 25.4;
        v = v.chopped(2);
    }
    else if (v.endsWith(QLatin1String("in"), Qt::CaseInsensitive))
    {
        factor = 96.0;
        v = v.chopped(2);
    }
    else if (v.endsWith(QLatin1String("pt"), Qt::CaseInsensitive))
    {
        factor = 96.0 / 72.0;
        v = v.chopped(2);
    }
    else if (v.endsWith(QLatin1String("pc"), Qt::CaseInsensitive))
    {
        factor = 16.0;
        v = v.chopped(2);
    }
    else if (v.endsWith(QLatin1String("px"), Qt::CaseInsensitive))
    {
        v = v.chopped(2);
    }
    else if (v.endsWith(QLatin1Char('%')))
    {
        return -1;
    }
    bool ok = false;
    return v.toDouble(&ok) * factor;
    // note: ok==false yields 0*factor==0; callers check >0
}

// Font sizes are point-based in QTextCharFormat, so parse lengths to points.
static inline qreal odtLengthToPt(QStringView value)
{
    QStringView v = value.trimmed();
    if (v.isEmpty())
        return -1;
    qreal factor = 1.0;
    if (v.endsWith(QLatin1String("cm"), Qt::CaseInsensitive))
    {
        factor = 72.0 / 2.54;
        v = v.chopped(2);
    }
    else if (v.endsWith(QLatin1String("mm"), Qt::CaseInsensitive))
    {
        factor = 72.0 / 25.4;
        v = v.chopped(2);
    }
    else if (v.endsWith(QLatin1String("in"), Qt::CaseInsensitive))
    {
        factor = 72.0;
        v = v.chopped(2);
    }
    else if (v.endsWith(QLatin1String("pt"), Qt::CaseInsensitive))
    {
        v = v.chopped(2);
    }
    else if (v.endsWith(QLatin1Char('%')))
    {
        return -1; // percentage of parent size: not resolvable here
    }
    bool ok = false;
    const qreal n = v.toDouble(&ok);
    return ok ? n * factor : -1;
}

static QString attrNs(const QDomElement& e, const QString& ns, const QString& local)
{
    const QString v = e.attributeNS(ns, local);
    if (!v.isEmpty())
        return v;
    const QDomNamedNodeMap attrs = e.attributes();
    for (int i = 0; i < attrs.count(); ++i)
    {
        const QDomAttr a = attrs.item(i).toAttr();
        if (a.localName() == local &&
            (a.namespaceURI() == ns || a.namespaceURI().isEmpty() ||
                (ns == NS_FO && a.namespaceURI() == NS_FO_LEGACY)))
            return a.value();
    }
    return {};
}

static bool isElem(const QDomNode& n, const QString& ns, const QString& local)
{
    return n.isElement() && n.namespaceURI() == ns && n.localName() == local;
}

static QVector<QDomElement> childElements(const QDomElement& e)
{
    QVector<QDomElement> out;
    for (QDomNode c = e.firstChild(); !c.isNull(); c = c.nextSibling())
        if (c.isElement())
            out.append(c.toElement());
    return out;
}

// Version-independent descendant search (Qt renamed the *NS DOM helpers).
static void collectDescendants(
    const QDomNode& node, const QString& ns, const QString& local, QVector<QDomElement>& out)
{
    for (QDomNode c = node.firstChild(); !c.isNull(); c = c.nextSibling())
    {
        if (c.isElement() && c.namespaceURI() == ns && c.localName() == local)
            out.append(c.toElement());
        collectDescendants(c, ns, local, out);
    }
}

static QVector<QDomElement> descendants(
    const QDomNode& node, const QString& ns, const QString& local)
{
    QVector<QDomElement> out;
    collectDescendants(node, ns, local, out);
    return out;
}

static bool loadDomDocument(QDomDocument& doc, const QByteArray& data, QString* err = nullptr)
{
#if QT_VERSION >= QT_VERSION_CHECK(6, 8, 0)
    const auto result = doc.setContent(data, QDomDocument::ParseOption::UseNamespaceProcessing);
    if (err)
        *err = result.errorMessage;
    return static_cast<bool>(result);
#else
    QString e;
    int line = 0, col = 0;
    const bool ok = doc.setContent(data, true, &e, &line, &col);
    if (err)
        *err = e;
    return ok;
#endif
}

// ---------------------------------------------------------------------------
// Style store: ODF formatting lives in style:style definitions referenced by
// text:style-name / text:p@style-name, NOT inline. We parse both
// office:automatic-styles and office:styles from content.xml and styles.xml,
// plus style:default-style and font-face declarations.
// ---------------------------------------------------------------------------
struct OdtProps
{
    QMap<QString, QString> v; // key: namespaceUri|localName
    bool has(const QString& ns, const QString& local) const
    {
        return v.contains(ns + QLatin1Char('|') + local);
    }
    QString get(const QString& ns, const QString& local) const
    {
        return v.value(ns + QLatin1Char('|') + local);
    }
    void mergeFrom(const OdtProps& o)
    {
        for (auto it = o.v.constBegin(); it != o.v.constEnd(); ++it)
            v.insert(it.key(), it.value());
    }
};

struct OdtStyleDef
{
    QString name;
    QString family;
    QString parent;
    QString masterName; // style:master-page-name on the style element
    bool hasMasterName = false;
    OdtProps textProps;
    OdtProps paraProps;
    OdtProps cellProps;
};

struct OdtListLevel
{
    bool ordered = false;
    QString numFormat; // text:num-format, e.g. "1", "a", "i"
    QString bulletChar;
};

struct OdtMasterPage
{
    QString name;
    QString layoutName;
    QDomElement header;
    QDomElement footer;
    QDomElement headerLeft;
    QDomElement headerRight;
    QDomElement footerLeft;
    QDomElement footerRight;
};

struct OdtPageLayout
{
    QSizeF size;
    QMarginsF margins;
    QColor background;
    QString backgroundImageHref;
};

struct OdtStyleStore
{
    QMap<QString, OdtMasterPage> masters;
    QStringList masterOrder; // document order (first = default master)
    QMap<QString, OdtPageLayout> layouts;
    QMap<QString, OdtStyleDef> byName;
    QMap<QString, OdtProps> defaultTextByFamily; // style:default-style text-properties
    QMap<QString, QString> fontFaceFamily; // style:font-name -> svg:font-family
    QMap<QString, QMap<int, OdtListLevel>> listStyles; // style name -> level -> def
};

static OdtProps readPropsElement(const QDomElement& e)
{
    OdtProps p;
    const QDomNamedNodeMap attrs = e.attributes();
    for (int i = 0; i < attrs.count(); ++i)
    {
        const QDomAttr a = attrs.item(i).toAttr();
        const QString uri = a.namespaceURI() == NS_FO_LEGACY ? NS_FO : a.namespaceURI();
        const QString key = uri + QLatin1Char('|') + a.localName();
        p.v.insert(key, a.value());
    }
    return p;
}

static void parseStyleDocument(const QDomDocument& doc, OdtStyleStore& store)
{
    if (doc.isNull() || doc.documentElement().isNull())
        return;
    // Scope the searches to the style containers instead of traversing the
    // whole document four times (content.xml can be tens of MB).
    QVector<QDomElement> roots;
    for (const QDomElement& c : childElements(doc.documentElement()))
    {
        const QString ln = c.localName();
        if (ln == QLatin1String("automatic-styles") || ln == QLatin1String("styles") ||
            ln == QLatin1String("font-face-decls") || ln == QLatin1String("master-styles"))
            roots.append(c);
    }
    if (roots.isEmpty())
        roots.append(doc.documentElement());
    auto collectWithin = [&roots](const QString& ns, const QString& local) {
        QVector<QDomElement> out;
        for (const QDomElement& r : roots)
            collectDescendants(r, ns, local, out);
        return out;
    };
    // Font faces.
    for (const QDomElement& e : collectWithin(NS_STYLE, QStringLiteral("font-face")))
    {
        const QString name = attrNs(e, NS_STYLE, QStringLiteral("name"));
        QString fam = attrNs(e, NS_SVG, QStringLiteral("font-family"));
        if (fam.isEmpty())
            fam = e.attribute(QStringLiteral("svg:font-family"));
        if (!name.isEmpty() && !fam.isEmpty())
            store.fontFaceFamily.insert(name, fam);
    }
    // Default styles.
    for (const QDomElement& e : collectWithin(NS_STYLE, QStringLiteral("default-style")))
    {
        const QString family = attrNs(e, NS_STYLE, QStringLiteral("family"));
        for (const QDomElement& c : childElements(e))
            if (isElem(c, NS_STYLE, QStringLiteral("text-properties")))
                store.defaultTextByFamily[family].mergeFrom(readPropsElement(c));
    }
    // Named styles.
    for (const QDomElement& e : collectWithin(NS_STYLE, QStringLiteral("style")))
    {
        OdtStyleDef def;
        def.name = attrNs(e, NS_STYLE, QStringLiteral("name"));
        def.family = attrNs(e, NS_STYLE, QStringLiteral("family"));
        def.parent = attrNs(e, NS_STYLE, QStringLiteral("parent-style-name"));
        {
            const QDomNamedNodeMap attrs = e.attributes();
            for (int i = 0; i < attrs.count(); ++i)
            {
                const QDomAttr a = attrs.item(i).toAttr();
                if (a.localName() == QLatin1String("master-page-name"))
                {
                    def.hasMasterName = true;
                    def.masterName = a.value();
                }
            }
        }
        if (def.name.isEmpty())
            continue;
        for (const QDomElement& c : childElements(e))
        {
            if (isElem(c, NS_STYLE, QStringLiteral("text-properties")))
                def.textProps.mergeFrom(readPropsElement(c));
            else if (isElem(c, NS_STYLE, QStringLiteral("paragraph-properties")))
                def.paraProps.mergeFrom(readPropsElement(c));
            else if (isElem(c, NS_STYLE, QStringLiteral("table-cell-properties")))
                def.cellProps.mergeFrom(readPropsElement(c));
        }
        store.byName.insert(def.name, def);
    }
    // List styles.
    for (const QDomElement& e : collectWithin(NS_STYLE, QStringLiteral("list-style")))
    {
        const QString name = attrNs(e, NS_STYLE, QStringLiteral("name"));
        if (name.isEmpty())
            continue;
        QMap<int, OdtListLevel> levels;
        for (const QDomElement& lv : childElements(e))
        {
            const bool isNum = isElem(lv, NS_TEXT, QStringLiteral("list-level-style-number"));
            const bool isBul = isElem(lv, NS_TEXT, QStringLiteral("list-level-style-bullet"));
            if (!isNum && !isBul)
                continue;
            const int level = attrNs(lv, NS_TEXT, QStringLiteral("level")).toInt();
            if (level <= 0)
                continue;
            OdtListLevel def;
            def.ordered = isNum;
            def.numFormat = attrNs(lv, NS_TEXT, QStringLiteral("num-format"));
            def.bulletChar = attrNs(lv, NS_TEXT, QStringLiteral("bullet-char"));
            levels.insert(level, def);
        }
        if (!levels.isEmpty())
            store.listStyles.insert(name, levels);
    }
    // Page layouts.
    for (const QDomElement& e : collectWithin(NS_STYLE, QStringLiteral("page-layout")))
    {
        const QString name = attrNs(e, NS_STYLE, QStringLiteral("name"));
        if (name.isEmpty())
            continue;
        OdtPageLayout layout;
        layout.size = QSizeF(816, 1056);
        layout.margins = QMarginsF(96, 96, 96, 96);
        for (const QDomElement& c : childElements(e))
        {
            if (!isElem(c, NS_STYLE, QStringLiteral("page-layout-properties")))
                continue;
            auto apply = [&](const QString& local, auto&& setter) {
                const QString v = attrNs(c, NS_FO, local);
                if (!v.isEmpty())
                {
                    if (const qreal px = odtLengthToPx(v); px > 0)
                        setter(px);
                }
            };
            apply(QStringLiteral("page-width"), [&](qreal px) { layout.size.setWidth(px); });
            apply(QStringLiteral("page-height"), [&](qreal px) { layout.size.setHeight(px); });
            apply(QStringLiteral("margin"),
                [&](qreal px) { layout.margins = QMarginsF(px, px, px, px); });
            apply(QStringLiteral("margin-top"), [&](qreal px) { layout.margins.setTop(px); });
            apply(QStringLiteral("margin-bottom"), [&](qreal px) { layout.margins.setBottom(px); });
            apply(QStringLiteral("margin-left"), [&](qreal px) { layout.margins.setLeft(px); });
            apply(QStringLiteral("margin-right"), [&](qreal px) { layout.margins.setRight(px); });
            if (auto bg = attrNs(c, NS_FO, QStringLiteral("background-color")); !bg.isEmpty() &&
                bg.compare(QStringLiteral("transparent"), Qt::CaseInsensitive) != 0)
            {
                const QColor col(bg);
                if (col.isValid())
                    layout.background = col;
            }
        }
        // background-image lives inside page-layout-properties; only
        // stretch-repeat ones are full-page backgrounds.
        for (const QDomElement& c : descendants(e, NS_STYLE, QStringLiteral("background-image")))
        {
            if (attrNs(c, NS_STYLE, QStringLiteral("repeat"))
                    .compare(QStringLiteral("stretch"), Qt::CaseInsensitive) != 0)
                continue;
            QString href = attrNs(c, NS_XLINK, QStringLiteral("href"));
            if (href.isEmpty())
                href = c.attribute(QStringLiteral("xlink:href"));
            layout.backgroundImageHref = href;
        }
        store.layouts.insert(name, layout);
    }
    // Master pages.
    for (const QDomElement& e : collectWithin(NS_STYLE, QStringLiteral("master-page")))
    {
        OdtMasterPage mp;
        mp.name = attrNs(e, NS_STYLE, QStringLiteral("name"));
        mp.layoutName = attrNs(e, NS_STYLE, QStringLiteral("page-layout-name"));
        if (mp.name.isEmpty())
            continue;
        for (const QDomElement& c : childElements(e))
        {
            if (isElem(c, NS_STYLE, QStringLiteral("header")))
                mp.header = c;
            else if (isElem(c, NS_STYLE, QStringLiteral("footer")))
                mp.footer = c;
            else if (isElem(c, NS_STYLE, QStringLiteral("header-left")))
                mp.headerLeft = c;
            else if (isElem(c, NS_STYLE, QStringLiteral("header-right")))
                mp.headerRight = c;
            else if (isElem(c, NS_STYLE, QStringLiteral("footer-left")))
                mp.footerLeft = c;
            else if (isElem(c, NS_STYLE, QStringLiteral("footer-right")))
                mp.footerRight = c;
        }
        if (!store.masters.contains(mp.name))
            store.masterOrder.append(mp.name);
        store.masters.insert(mp.name, mp);
    }
}

// Style chain root->leaf following parent-style-name (cycle-guarded).
static QList<OdtStyleDef> styleChain(const OdtStyleStore& store, const QString& name)
{
    QList<OdtStyleDef> chain;
    QSet<QString> seen;
    QString cur = name;
    while (!cur.isEmpty() && !seen.contains(cur) && store.byName.contains(cur) && chain.size() < 32)
    {
        seen.insert(cur);
        const OdtStyleDef& d = store.byName.value(cur);
        chain.prepend(d);
        cur = d.parent;
    }
    return chain;
}

static OdtProps resolvedTextProps(const OdtStyleStore& store, const QString& name)
{
    OdtProps out;
    out.mergeFrom(store.defaultTextByFamily.value(QStringLiteral("paragraph")));
    out.mergeFrom(store.defaultTextByFamily.value(QStringLiteral("text")));
    for (const OdtStyleDef& d : styleChain(store, name))
        out.mergeFrom(d.textProps);
    return out;
}

static OdtProps resolvedParaProps(const OdtStyleStore& store, const QString& name)
{
    OdtProps out;
    for (const OdtStyleDef& d : styleChain(store, name))
        out.mergeFrom(d.paraProps);
    return out;
}

// Effective master page for a paragraph style: nearest non-empty
// style:master-page-name up the parent chain (LibreOffice writes the
// attribute on the style element and "" (unset) on most others).
static QString resolvedMasterName(const OdtStyleStore& store, const QString& name)
{
    const QList<OdtStyleDef> chain = styleChain(store, name); // root -> leaf
    for (int i = chain.size() - 1; i >= 0; --i)
        if (chain.at(i).hasMasterName && !chain.at(i).masterName.isEmpty())
            return chain.at(i).masterName;
    return {};
}

static OdtProps resolvedCellProps(const OdtStyleStore& store, const QString& name)
{
    OdtProps out;
    for (const OdtStyleDef& d : styleChain(store, name))
        out.mergeFrom(d.cellProps);
    return out;
}

// Applies resolved style:text-properties onto a char format.
static void applyTextProps(const OdtStyleStore& store, const OdtProps& p, QTextCharFormat& fmt)
{
    if (auto w = p.get(NS_FO, QStringLiteral("font-weight")); !w.isEmpty())
    {
        const QString lw = w.toLower();
        if (lw == QLatin1String("bold"))
            fmt.setFontWeight(QFont::Bold);
        else if (lw == QLatin1String("normal"))
            fmt.setFontWeight(QFont::Normal);
        else
        {
            bool ok = false;
            const int n = lw.toInt(&ok);
            if (ok)
                fmt.setFontWeight(
                    n >= 700 ? QFont::Bold : (n >= 600 ? QFont::DemiBold : QFont::Normal));
        }
    }
    if (auto s = p.get(NS_FO, QStringLiteral("font-style")); !s.isEmpty())
    {
        const QString ls = s.toLower();
        if (ls == QLatin1String("italic") || ls == QLatin1String("oblique"))
            fmt.setFontItalic(true);
        else if (ls == QLatin1String("normal"))
            fmt.setFontItalic(false);
    }
    if (auto sz = p.get(NS_FO, QStringLiteral("font-size")); !sz.isEmpty())
    {
        if (const qreal pt = odtLengthToPt(sz); pt > 0)
            fmt.setFontPointSize(pt);
    }
    QString family;
    if (auto fn = p.get(NS_STYLE, QStringLiteral("font-name")); !fn.isEmpty())
        family = store.fontFaceFamily.value(fn, fn);
    if (family.isEmpty())
    {
        if (auto ff = p.get(NS_FO, QStringLiteral("font-family")); !ff.isEmpty())
        {
            family = ff.split(QLatin1Char(',')).first().trimmed();
            family.remove(QLatin1Char('"')).remove(QLatin1Char('\''));
        }
    }
    if (!family.isEmpty())
        fmt.setFontFamilies({family});
    if (auto c = p.get(NS_FO, QStringLiteral("color")); !c.isEmpty())
    {
        const QColor col(c);
        if (col.isValid())
            fmt.setForeground(col);
    }
    if (auto c = p.get(NS_FO, QStringLiteral("background-color"));
        !c.isEmpty() && c.compare(QStringLiteral("transparent"), Qt::CaseInsensitive) != 0)
    {
        const QColor col(c);
        if (col.isValid())
            fmt.setBackground(col);
    }
    if (p.has(NS_STYLE, QStringLiteral("text-underline-style")))
    {
        const QString u = p.get(NS_STYLE, QStringLiteral("text-underline-style"));
        fmt.setFontUnderline(u.compare(QStringLiteral("none"), Qt::CaseInsensitive) != 0);
    }
    if (p.has(NS_STYLE, QStringLiteral("text-line-through-style")))
    {
        const QString u = p.get(NS_STYLE, QStringLiteral("text-line-through-style"));
        fmt.setFontStrikeOut(u.compare(QStringLiteral("none"), Qt::CaseInsensitive) != 0);
    }
    if (auto pos = p.get(NS_STYLE, QStringLiteral("text-position")); !pos.isEmpty())
    {
        if (pos.startsWith(QStringLiteral("super"), Qt::CaseInsensitive))
            fmt.setVerticalAlignment(QTextCharFormat::AlignSuperScript);
        else if (pos.startsWith(QStringLiteral("sub"), Qt::CaseInsensitive))
            fmt.setVerticalAlignment(QTextCharFormat::AlignSubScript);
        else
            fmt.setVerticalAlignment(QTextCharFormat::AlignBaseline);
    }
    if (auto tr = p.get(NS_STYLE, QStringLiteral("text-transform")); !tr.isEmpty())
    {
        const QString lt = tr.toLower();
        if (lt == QLatin1String("uppercase"))
            fmt.setFontCapitalization(QFont::AllUppercase);
        else if (lt == QLatin1String("lowercase"))
            fmt.setFontCapitalization(QFont::AllLowercase);
        else if (lt == QLatin1String("capitalize"))
            fmt.setFontCapitalization(QFont::Capitalize);
        else
            fmt.setFontCapitalization(QFont::MixedCase);
    }
}

static QTextCharFormat charFormatForStyle(
    const OdtStyleStore& store, const QString& name, const QTextCharFormat& base)
{
    QTextCharFormat fmt = base;
    if (!name.isEmpty())
        applyTextProps(store, resolvedTextProps(store, name), fmt);
    return fmt;
}

// Applies resolved style:paragraph-properties onto a block format. Returns
// alignment separately because QTextBlockFormat alignment alone is lossy for
// start/end in some Qt versions; callers use both (as the DOCX reader does).
static Qt::Alignment applyParaProps(const OdtProps& p, QTextBlockFormat& bf)
{
    Qt::Alignment align = bf.alignment();
    if (auto a = p.get(NS_FO, QStringLiteral("text-align")); !a.isEmpty())
    {
        const QString la = a.toLower();
        if (la == QLatin1String("center"))
            align = Qt::AlignCenter;
        else if (la == QLatin1String("right") || la == QLatin1String("end"))
            align = Qt::AlignRight;
        else if (la == QLatin1String("justify") || la == QLatin1String("justified"))
            align = Qt::AlignJustify;
        else
            align = Qt::AlignLeft;
    }
    auto len = [&](const QString& local) -> qreal {
        return odtLengthToPx(p.get(NS_FO, local));
    };
    if (p.has(NS_FO, QStringLiteral("margin-left")))
        bf.setLeftMargin(qMax<qreal>(0, len(QStringLiteral("margin-left"))));
    if (p.has(NS_FO, QStringLiteral("margin-right")))
        bf.setRightMargin(qMax<qreal>(0, len(QStringLiteral("margin-right"))));
    if (p.has(NS_FO, QStringLiteral("margin-top")))
        bf.setTopMargin(qMax<qreal>(0, len(QStringLiteral("margin-top"))));
    if (p.has(NS_FO, QStringLiteral("margin-bottom")))
        bf.setBottomMargin(qMax<qreal>(0, len(QStringLiteral("margin-bottom"))));
    if (p.has(NS_FO, QStringLiteral("text-indent")))
        bf.setTextIndent(len(QStringLiteral("text-indent")));
    if (auto lh = p.get(NS_FO, QStringLiteral("line-height")); !lh.isEmpty())
    {
        if (lh.endsWith(QLatin1Char('%')))
        {
            bool ok = false;
            const qreal pct = lh.chopped(1).toDouble(&ok);
            if (ok && pct > 0)
                bf.setLineHeight(pct, QTextBlockFormat::ProportionalHeight);
        }
        else if (lh.compare(QStringLiteral("normal"), Qt::CaseInsensitive) != 0)
        {
            if (const qreal px = odtLengthToPx(lh); px > 0)
                bf.setLineHeight(px, QTextBlockFormat::FixedHeight);
        }
    }
    if (auto bg = p.get(NS_FO, QStringLiteral("background-color"));
        !bg.isEmpty() && bg.compare(QStringLiteral("transparent"), Qt::CaseInsensitive) != 0)
    {
        const QColor c(bg);
        if (c.isValid())
            bf.setBackground(c);
    }
    if (p.get(NS_FO, QStringLiteral("break-before"))
            .compare(QStringLiteral("page"), Qt::CaseInsensitive) == 0)
        bf.setPageBreakPolicy(QTextFormat::PageBreak_AlwaysBefore);
    return align;
}

// Lazy zip access: index entries up front (applying the size caps from
// central-directory metadata), but only decompress entries the document
// actually references -- content.xml/styles.xml first, images on demand.
struct OdtZipAccess
{
    mz_zip_archive zip {};
    bool opened = false;
    QMap<QString, int> index; // entry name -> zip index (within caps)
    QMap<QString, QByteArray> cache; // extracted entries
    ~OdtZipAccess()
    {
        if (opened)
            mz_zip_reader_end(&zip);
    }
};

static bool openOdtZip(const QByteArray& zipData, OdtZipAccess& z, QString* errorDetail = nullptr)
{
    if (zipData.isEmpty())
    {
        if (errorDetail)
            *errorDetail = QStringLiteral("ODT data is empty");
        return false;
    }
    mz_zip_zero_struct(&z.zip);
    if (!mz_zip_reader_init_mem(&z.zip, zipData.constData(), zipData.size(), 0))
    {
        if (errorDetail)
            *errorDetail = QStringLiteral("Failed to open ODT ZIP archive");
        return false;
    }
    z.opened = true;
    constexpr mz_uint64 kMaxEntrySize = 256ull * 1024 * 1024;
    constexpr mz_uint64 kMaxTotalSize = 512ull * 1024 * 1024;
    mz_uint64 totalSize = 0;
    const mz_uint numFiles = mz_zip_reader_get_num_files(&z.zip);
    for (mz_uint i = 0; i < numFiles; ++i)
    {
        mz_zip_archive_file_stat st;
        if (!mz_zip_reader_file_stat(&z.zip, i, &st))
            continue;
        if (st.m_is_directory)
            continue;
        if (st.m_uncomp_size > kMaxEntrySize || st.m_uncomp_size > kMaxTotalSize - totalSize ||
            st.m_uncomp_size > static_cast<mz_uint64>(INT_MAX))
        {
            qWarning() << "Skipping oversized ODT ZIP entry:" << st.m_filename;
            continue;
        }
        totalSize += st.m_uncomp_size;
        z.index.insert(QString::fromUtf8(st.m_filename), static_cast<int>(i));
    }
    if (!z.index.contains(CONTENT_XML))
    {
        if (errorDetail)
            *errorDetail = QStringLiteral("ODT archive is missing content.xml");
        return false;
    }
    return true;
}

static bool hasOdtEntry(OdtZipAccess& z, const QString& name)
{
    return z.index.contains(name) || z.cache.contains(name);
}

// Extracts (and caches) one entry on demand. Returns a reference into the
// cache; callers must not hold it across further extractions of other names
// that could rehash -- QMap node references stay valid, so this is safe.
static const QByteArray& extractOdtEntry(OdtZipAccess& z, const QString& name)
{
    auto it = z.cache.find(name);
    if (it != z.cache.end())
        return it.value();
    QByteArray data;
    const auto idxIt = z.index.find(name);
    if (idxIt != z.index.end())
    {
        mz_zip_archive_file_stat st;
        if (mz_zip_reader_file_stat(&z.zip, static_cast<mz_uint>(idxIt.value()), &st))
        {
            const mz_uint size = static_cast<mz_uint>(st.m_uncomp_size);
            try
            {
                data.resize(static_cast<int>(size));
                if (!mz_zip_reader_extract_to_mem(
                        &z.zip, static_cast<mz_uint>(idxIt.value()), data.data(), size, 0))
                    data.clear();
            }
            catch (const std::bad_alloc&)
            {
                qWarning() << "Out of memory extracting ODT ZIP entry:" << name;
                data.clear();
            }
        }
    }
    return z.cache.insert(name, data).value();
}

// Page geometry from the first matching page-layout-properties in the given
// DOM document (styles.xml preferred by the caller).
static void parseOdtPageGeometryDom(
    const QDomDocument& doc, qreal& outPageW, qreal& outPageH, QMarginsF& outMargins)
{
    outPageW = 816;
    outPageH = 1056;
    outMargins = QMarginsF(96, 96, 96, 96);
    for (const QDomElement& e :
        descendants(doc, NS_STYLE, QStringLiteral("page-layout-properties")))
    {
        auto apply = [&](const QString& local, auto&& setter) {
            const QString v = attrNs(e, NS_FO, local);
            if (!v.isEmpty())
            {
                if (const qreal px = odtLengthToPx(v); px > 0)
                    setter(px);
            }
        };
        apply(QStringLiteral("page-width"), [&](qreal px) { outPageW = px; });
        apply(QStringLiteral("page-height"), [&](qreal px) { outPageH = px; });
        apply(QStringLiteral("margin"), [&](qreal px) { outMargins = QMarginsF(px, px, px, px); });
        apply(QStringLiteral("margin-top"), [&](qreal px) { outMargins.setTop(px); });
        apply(QStringLiteral("margin-bottom"), [&](qreal px) { outMargins.setBottom(px); });
        apply(QStringLiteral("margin-left"), [&](qreal px) { outMargins.setLeft(px); });
        apply(QStringLiteral("margin-right"), [&](qreal px) { outMargins.setRight(px); });
    }
}

struct OdtImageRel
{
    QByteArray data;
    QString key; // zip entry name (dedup key)
    qreal width = -1;
    qreal height = -1;
};

struct ReaderCtx;
static void insertOdtImage(
    QTextCursor& cursor, QTextDocument* doc, const OdtImageRel& rel, ReaderCtx& ctx);

static OdtImageRel resolveImageElem(
    const QDomElement& imgElem, const QDomElement& frameElem, OdtZipAccess& zip)
{
    OdtImageRel rel;
    QString href = attrNs(imgElem, NS_XLINK, QStringLiteral("href"));
    if (href.isEmpty())
        href = imgElem.attribute(QStringLiteral("xlink:href"));
    QString key = href;
    if (key.startsWith(QLatin1String("./")))
        key = key.mid(2);
    key = QDir::cleanPath(key);
    if (!key.isEmpty() && hasOdtEntry(zip, key))
    {
        rel.data = extractOdtEntry(zip, key);
        rel.key = key;
    }
    else if (!key.isEmpty() && hasOdtEntry(zip, PICTURES_DIR + key))
    {
        rel.data = extractOdtEntry(zip, PICTURES_DIR + key);
        rel.key = PICTURES_DIR + key;
    }
    // Display size: prefer the frame's svg:width/height, fall back to image.
    auto sizeOf = [&](const QDomElement& e, const QString& local) {
        QString v = attrNs(e, NS_SVG, local);
        if (v.isEmpty())
            v = attrNs(e, NS_DRAW, local);
        return v.isEmpty() ? qreal(-1) : odtLengthToPx(v);
    };
    if (!frameElem.isNull())
    {
        rel.width = sizeOf(frameElem, QStringLiteral("width"));
        rel.height = sizeOf(frameElem, QStringLiteral("height"));
    }
    if (rel.width <= 0)
        rel.width = sizeOf(imgElem, QStringLiteral("width"));
    if (rel.height <= 0)
        rel.height = sizeOf(imgElem, QStringLiteral("height"));
    return rel;
}

static bool isSafeHref(const QString& href)
{
    if (href.startsWith(QLatin1Char('#')))
        return true;
    const QString scheme = QUrl(href).scheme().toLower();
    return scheme == QLatin1String("http") || scheme == QLatin1String("https") ||
        scheme == QLatin1String("ftp") || scheme == QLatin1String("ftps") ||
        scheme == QLatin1String("mailto");
}

// ---------------------------------------------------------------------------
// Content insertion.
// ---------------------------------------------------------------------------
struct ReaderCtx
{
    const OdtStyleStore* styles = nullptr;
    OdtZipAccess* zip = nullptr;
    QTextDocument* doc = nullptr;
    bool firstBlock = true;
    QMap<QString, QString> imageNameByKey; // entry name -> shared resource name
    // Section tracking (nullptr disables: headers/footers, nested parses).
    QVector<PageSection>* sectionsAccum = nullptr;
    QString currentMaster;
    int currentSectionStart = 0;
    QMap<QString, PageSection> masterSectionCache;
};

static void finalizeOdtSection(ReaderCtx& ctx);

static void insertOdtImage(
    QTextCursor& cursor, QTextDocument* doc, const OdtImageRel& rel, ReaderCtx& ctx)
{
    // One resource per distinct picture: repeated references share it
    // instead of re-registering (and re-decoding) identical bytes.
    QString resourceName = ctx.imageNameByKey.value(rel.key);
    if (resourceName.isEmpty())
    {
        resourceName = QStringLiteral("odt_image_%1").arg(ctx.imageNameByKey.size() + 1);
        ctx.imageNameByKey.insert(rel.key.isEmpty()
                ? QStringLiteral("%1@%2").arg(rel.data.size()).arg(resourceName)
                : rel.key,
            resourceName);
        doc->addResource(QTextDocument::ImageResource, QUrl(resourceName), rel.data);
    }
    QTextImageFormat imgFmt;
    imgFmt.setName(resourceName);
    if (rel.width > 0)
        imgFmt.setWidth(rel.width);
    if (rel.height > 0)
        imgFmt.setHeight(rel.height);
    cursor.insertImage(imgFmt);
}

static void insertInlineChildren(
    const QDomElement& parent, QTextCursor& cursor, const QTextCharFormat& fmt, ReaderCtx& ctx);

static void insertInlineNode(
    const QDomNode& node, QTextCursor& cursor, const QTextCharFormat& fmt, ReaderCtx& ctx)
{
    if (node.isText())
    {
        const QString text = node.nodeValue();
        if (!text.isEmpty())
            cursor.insertText(text, fmt);
        return;
    }
    if (!node.isElement())
        return;
    const QDomElement e = node.toElement();
    const QString ns = e.namespaceURI();
    const QString ln = e.localName();

    if (ns == NS_TEXT && ln == QLatin1String("span"))
    {
        const QString sn = attrNs(e, NS_TEXT, QStringLiteral("style-name"));
        insertInlineChildren(e, cursor, charFormatForStyle(*ctx.styles, sn, fmt), ctx);
    }
    else if (ns == NS_TEXT && ln == QLatin1String("a"))
    {
        QTextCharFormat f = fmt;
        const QString href = attrNs(e, NS_XLINK, QStringLiteral("href"));
        if (!href.isEmpty() && isSafeHref(href))
        {
            f.setAnchor(true);
            f.setAnchorHref(href);
        }
        insertInlineChildren(e, cursor, f, ctx);
    }
    else if (ns == NS_TEXT && ln == QLatin1String("line-break"))
    {
        cursor.insertText(QString(QChar::LineSeparator), fmt);
    }
    else if (ns == NS_TEXT &&
        (ln == QLatin1String("page-number") || ln == QLatin1String("page-count")))
    {
        QTextCharFormat f = fmt;
        f.setProperty(kPageFieldProperty,
            ln == QLatin1String("page-number") ? QStringLiteral("PAGE")
                                               : QStringLiteral("NUMPAGES"));
        cursor.insertText(QStringLiteral("1"), f);
    }
    else if (ns == NS_TEXT && ln == QLatin1String("tab"))
    {
        cursor.insertText(QStringLiteral("\t"), fmt);
    }
    else if (ns == NS_TEXT && ln == QLatin1String("s"))
    {
        int count = attrNs(e, NS_TEXT, QStringLiteral("c")).toInt();
        if (count <= 0)
            count = 1;
        cursor.insertText(QString(count, QLatin1Char(' ')), fmt);
    }
    else if (ns == NS_DRAW && ln == QLatin1String("frame"))
    {
        const QVector<QDomElement> imgs = descendants(e, NS_DRAW, QStringLiteral("image"));
        if (!imgs.isEmpty())
        {
            const OdtImageRel rel = resolveImageElem(imgs.first(), e, *ctx.zip);
            if (!rel.data.isEmpty())
                insertOdtImage(cursor, ctx.doc, rel, ctx);
        }
        else
        {
            insertInlineChildren(e, cursor, fmt, ctx); // e.g. text-box content
        }
    }
    else if (ns == NS_DRAW && ln == QLatin1String("image"))
    {
        const OdtImageRel rel = resolveImageElem(e, QDomElement(), *ctx.zip);
        if (!rel.data.isEmpty())
            insertOdtImage(cursor, ctx.doc, rel, ctx);
    }
    else if (ns == NS_TEXT && ln == QLatin1String("note"))
    {
        // Footnotes have no QTextDocument home yet; skip rather than inline
        // footnote bodies into the paragraph text.
        return;
    }
    else if (ns == NS_TEXT && (ln == QLatin1String("p") || ln == QLatin1String("h")))
    {
        // Nested paragraph (text-box): line separator + its content.
        cursor.insertText(QString(QChar::LineSeparator), fmt);
        insertInlineChildren(e, cursor, fmt, ctx);
    }
    else
    {
        // Transparent wrappers (bookmark spans, ruby, etc.): descend.
        insertInlineChildren(e, cursor, fmt, ctx);
    }
}

static void insertInlineChildren(
    const QDomElement& parent, QTextCursor& cursor, const QTextCharFormat& fmt, ReaderCtx& ctx)
{
    for (QDomNode c = parent.firstChild(); !c.isNull(); c = c.nextSibling())
        insertInlineNode(c, cursor, fmt, ctx);
}

// Starts a new block (or formats the first) with the paragraph's resolved
// properties; returns the base char format for run insertion.
static QTextCharFormat beginParagraph(
    const QDomElement& pElem, QTextCursor& cursor, ReaderCtx& ctx, bool isHeading, int outlineLevel)
{
    const QString styleName = attrNs(pElem, NS_TEXT, QStringLiteral("style-name"));
    QTextBlockFormat bf;
    Qt::Alignment align = Qt::AlignLeft;
    OdtProps paraProps;
    if (!styleName.isEmpty())
    {
        paraProps = resolvedParaProps(*ctx.styles, styleName);
        align = applyParaProps(paraProps, bf);
    }
    // Master-page change starts a new section at this paragraph.
    if (ctx.sectionsAccum)
    {
        QString masterName = paraProps.get(NS_STYLE, QStringLiteral("master-page-name"));
        if (masterName.isEmpty())
            masterName = resolvedMasterName(*ctx.styles, styleName);
        if (ctx.currentMaster.isEmpty())
        {
            // First paragraph decides the opening section (no finalize).
            ctx.currentMaster = masterName;
        }
        else if (!masterName.isEmpty() && masterName != ctx.currentMaster &&
            ctx.styles->masters.contains(masterName))
        {
            const int startBlock = ctx.firstBlock ? 0 : cursor.block().blockNumber() + 1;
            finalizeOdtSection(ctx);
            ctx.currentMaster = masterName;
            ctx.currentSectionStart = startBlock;
        }
    }
    // Direct attributes used by some generators (kept for compatibility).
    if (auto a = attrNs(pElem, NS_FO, QStringLiteral("text-align")); !a.isEmpty())
    {
        const QString la = a.toLower();
        align = (la == QLatin1String("center"))
            ? Qt::AlignCenter
            : ((la == QLatin1String("right") || la == QLatin1String("end"))
                      ? Qt::AlignRight
                      : ((la == QLatin1String("justify")) ? Qt::AlignJustify : Qt::AlignLeft));
    }
    if (attrNs(pElem, NS_FO, QStringLiteral("break-before"))
            .compare(QStringLiteral("page"), Qt::CaseInsensitive) == 0)
        bf.setPageBreakPolicy(QTextFormat::PageBreak_AlwaysBefore);
    bf.setAlignment(align);
    if (!styleName.isEmpty())
        bf.setProperty(QTextFormat::UserProperty, styleName);

    if (ctx.firstBlock)
    {
        cursor.setBlockFormat(bf);
        ctx.firstBlock = false;
    }
    else
    {
        cursor.insertBlock(bf);
    }

    // Start clean: insertBlock() inherits the previous block's char format,
    // which would leak run properties into unstyled text of this paragraph.
    // resolvedTextProps() already layers style:default-style underneath.
    QTextCharFormat base = charFormatForStyle(*ctx.styles, styleName, QTextCharFormat());
    if (isHeading)
    {
        // Fallback only when the style gave us no explicit size/weight.
        const OdtProps tp = resolvedTextProps(*ctx.styles, styleName);
        if (!tp.has(NS_FO, QStringLiteral("font-size")))
            base.setFontPointSize(16.0 - qBound(1, outlineLevel, 6) * 1.5);
        if (!tp.has(NS_FO, QStringLiteral("font-weight")))
            base.setFontWeight(QFont::Bold);
    }
    cursor.setCharFormat(base);
    return base;
}

static void processList(const QDomElement& listElem,
    QTextCursor& cursor,
    ReaderCtx& ctx,
    int level,
    QMap<QPair<QString, int>, QTextList*>& listsByKey);

static void processBlockChildren(const QDomElement& container, QTextCursor& cursor, ReaderCtx& ctx);

static void processParagraphElem(
    const QDomElement& e, QTextCursor& cursor, ReaderCtx& ctx, QTextList* listForBlock = nullptr)
{
    const bool isHeading = isElem(e, NS_TEXT, QStringLiteral("h"));
    int level = 1;
    if (isHeading)
    {
        const int ol = attrNs(e, NS_TEXT, QStringLiteral("outline-level")).toInt();
        if (ol > 0)
            level = qBound(1, ol, 6);
    }
    const QTextCharFormat base = beginParagraph(e, cursor, ctx, isHeading, level);
    if (listForBlock)
        listForBlock->add(cursor.block());
    insertInlineChildren(e, cursor, base, ctx);
}

static void processListItem(const QDomElement& item,
    QTextCursor& cursor,
    ReaderCtx& ctx,
    const QString& listStyleName,
    int level,
    QMap<QPair<QString, int>, QTextList*>& listsByKey)
{
    const QPair<QString, int> key(listStyleName, level);
    bool sawParagraph = false;
    for (const QDomElement& child : childElements(item))
    {
        if (isElem(child, NS_TEXT, QStringLiteral("list")))
        {
            processList(child, cursor, ctx, level + 1, listsByKey);
        }
        else if (isElem(child, NS_TEXT, QStringLiteral("p")) ||
            isElem(child, NS_TEXT, QStringLiteral("h")))
        {
            // Ensure the list object exists before adding its first block.
            QTextList* list = listsByKey.value(key);
            if (!list)
            {
                // beginParagraph creates the block; createList then applies
                // to it. We therefore peek the format first via a temp pass:
                // simplest is to create the block manually here.
                const QString sn = attrNs(child, NS_TEXT, QStringLiteral("style-name"));
                QTextBlockFormat bf;
                Qt::Alignment al = Qt::AlignLeft;
                if (!sn.isEmpty())
                    al = applyParaProps(resolvedParaProps(*ctx.styles, sn), bf);
                bf.setAlignment(al);
                if (!sn.isEmpty())
                    bf.setProperty(QTextFormat::UserProperty, sn);
                if (ctx.firstBlock)
                {
                    cursor.setBlockFormat(bf);
                    ctx.firstBlock = false;
                }
                else
                {
                    cursor.insertBlock(bf);
                }
                QTextListFormat lf;
                lf.setIndent(level + 1);
                QTextListFormat::Style st = QTextListFormat::ListDisc;
                const QMap<int, OdtListLevel> lvls = ctx.styles->listStyles.value(listStyleName);
                const OdtListLevel def = lvls.value(level + 1);
                if (def.ordered)
                {
                    const QString f = def.numFormat;
                    if (f == QLatin1String("a"))
                        st = QTextListFormat::ListLowerAlpha;
                    else if (f == QLatin1String("A"))
                        st = QTextListFormat::ListUpperAlpha;
                    else if (f == QLatin1String("i"))
                        st = QTextListFormat::ListLowerRoman;
                    else if (f == QLatin1String("I"))
                        st = QTextListFormat::ListUpperRoman;
                    else
                        st = QTextListFormat::ListDecimal;
                }
                lf.setStyle(st);
                list = cursor.createList(lf);
                listsByKey.insert(key, list);
                const QTextCharFormat base = charFormatForStyle(*ctx.styles, sn, QTextCharFormat());
                cursor.setCharFormat(base);
                insertInlineChildren(child, cursor, base, ctx);
            }
            else
            {
                processParagraphElem(child, cursor, ctx, list);
            }
            sawParagraph = true;
        }
        else
        {
            processBlockChildren(child, cursor, ctx);
        }
    }
    if (!sawParagraph && childElements(item).isEmpty())
    {
        // Empty item: still produce a list block.
        if (!ctx.firstBlock)
            cursor.insertBlock();
        ctx.firstBlock = false;
        if (!listsByKey.contains(key))
        {
            QTextListFormat lf;
            lf.setStyle(QTextListFormat::ListDisc);
            lf.setIndent(level + 1);
            listsByKey.insert(key, cursor.createList(lf));
        }
        else
        {
            listsByKey.value(key)->add(cursor.block());
        }
    }
}

static void processList(const QDomElement& listElem,
    QTextCursor& cursor,
    ReaderCtx& ctx,
    int level,
    QMap<QPair<QString, int>, QTextList*>& listsByKey)
{
    const QString styleName = attrNs(listElem, NS_TEXT, QStringLiteral("style-name"));
    for (const QDomElement& child : childElements(listElem))
    {
        if (isElem(child, NS_TEXT, QStringLiteral("list-item")))
            processListItem(child, cursor, ctx, styleName, level, listsByKey);
        else if (isElem(child, NS_TEXT, QStringLiteral("list")))
            processList(child, cursor, ctx, level + 1, listsByKey);
    }
}

// --- tables ---------------------------------------------------------------

struct OdtCellData
{
    QVector<QDomElement> paragraphs; // may include nested list/table? paragraphs only handled inline
    QVector<QDomElement> blocks; // direct block children (p/h/list/table)
    int colSpan = 1;
    int rowSpan = 1;
    bool covered = false;
    QString styleName;
};

static void collectTableRows(const QDomElement& tableElem, QVector<QVector<OdtCellData>>& rows)
{
    for (const QDomElement& child : childElements(tableElem))
    {
        if (isElem(child, NS_TABLE, QStringLiteral("table-row")))
        {
            QVector<OdtCellData> row;
            int repeatedRows =
                attrNs(child, NS_TABLE, QStringLiteral("number-rows-repeated")).toInt();
            if (repeatedRows <= 0)
                repeatedRows = 1;
            if (repeatedRows > 100)
                repeatedRows = 1; // filler rows in real files; don't materialize thousands
            for (const QDomElement& cellElem : childElements(child))
            {
                const bool isCell = isElem(cellElem, NS_TABLE, QStringLiteral("table-cell"));
                const bool isCovered =
                    isElem(cellElem, NS_TABLE, QStringLiteral("covered-table-cell"));
                if (!isCell && !isCovered)
                    continue;
                OdtCellData cell;
                cell.covered = isCovered;
                cell.styleName = attrNs(cellElem, NS_TABLE, QStringLiteral("style-name"));
                cell.colSpan = qBound(1,
                    attrNs(cellElem, NS_TABLE, QStringLiteral("number-columns-spanned")).toInt(),
                    100);
                cell.rowSpan = qBound(1,
                    attrNs(cellElem, NS_TABLE, QStringLiteral("number-rows-spanned")).toInt(),
                    500);
                int repeatedCols =
                    attrNs(cellElem, NS_TABLE, QStringLiteral("number-columns-repeated")).toInt();
                if (repeatedCols <= 0)
                    repeatedCols = 1;
                if (repeatedCols > 100)
                    repeatedCols = 100;
                for (const QDomElement& bc : childElements(cellElem))
                    cell.blocks.append(bc);
                for (int r = 0; r < repeatedCols; ++r)
                    row.append(cell);
            }
            for (int r = 0; r < repeatedRows; ++r)
                rows.append(repeatedRows > 1 ? row : row);
        }
        else if (isElem(child, NS_TABLE, QStringLiteral("table-row-group")) ||
            isElem(child, NS_TABLE, QStringLiteral("table-header-row-group")) ||
            isElem(child, NS_TABLE, QStringLiteral("table-column-group")))
        {
            if (!isElem(child, NS_TABLE, QStringLiteral("table-column-group")))
                collectTableRows(child, rows);
        }
    }
}

static void processTable(const QDomElement& tableElem, QTextCursor& cursor, ReaderCtx& ctx)
{
    QVector<QVector<OdtCellData>> srcRows;
    collectTableRows(tableElem, srcRows);
    if (srcRows.isEmpty())
        return;

    constexpr int kMaxRows = 500;
    constexpr int kMaxCols = 100;
    if (srcRows.size() > kMaxRows)
        srcRows.resize(kMaxRows);

    // Lay cells onto a grid honoring row spans from above.
    struct Placed
    {
        OdtCellData cell;
        int col = 0;
    };
    QVector<QVector<Placed>> grid;
    QMap<QPair<int, int>, bool> occupied;
    int cols = 0;
    for (int r = 0; r < srcRows.size(); ++r)
    {
        QVector<Placed> grow;
        int c = 0;
        for (const OdtCellData& cell : srcRows.at(r))
        {
            while (occupied.contains(qMakePair(r, c)))
                ++c;
            if (c >= kMaxCols)
                break;
            Placed p;
            p.cell = cell;
            p.col = c;
            grow.append(p);
            for (int dc = 0; dc < cell.colSpan; ++dc)
                for (int dr = 1; dr < cell.rowSpan; ++dr)
                    occupied.insert(qMakePair(r + dr, c + dc), true);
            cols = qMax(cols, c + cell.colSpan);
            c += cell.colSpan;
        }
        grid.append(grow);
    }
    cols = qMin(cols, kMaxCols);
    const int rows = grid.size();
    if (cols <= 0 || rows <= 0)
        return;

    QTextTable* table = cursor.insertTable(rows, cols);
    ctx.firstBlock = false;

    struct Merge
    {
        int r, c, rs, cs;
    };
    QVector<Merge> merges;

    for (int r = 0; r < rows; ++r)
    {
        for (const Placed& p : grid.at(r))
        {
            if (p.cell.covered)
                continue;
            const int c = p.col;
            if (c >= cols)
                continue;
            QTextTableCell cellObj = table->cellAt(r, c);
            if (!p.cell.styleName.isEmpty())
            {
                const OdtProps cp = resolvedCellProps(*ctx.styles, p.cell.styleName);
                if (auto bg = cp.get(NS_FO, QStringLiteral("background-color")); !bg.isEmpty())
                {
                    const QColor col(bg);
                    if (col.isValid())
                    {
                        QTextTableCellFormat cf = cellObj.format().toTableCellFormat();
                        cf.setBackground(col);
                        cellObj.setFormat(cf);
                    }
                }
            }
            QTextCursor cellCursor = cellObj.firstCursorPosition();
            bool firstPara = true;
            for (const QDomElement& bc : p.cell.blocks)
            {
                if (isElem(bc, NS_TEXT, QStringLiteral("list")))
                {
                    QMap<QPair<QString, int>, QTextList*> tmp;
                    if (!firstPara)
                        cellCursor.insertBlock();
                    firstPara = false;
                    // Lists inside cells: reuse top-level machinery on a
                    // sub-cursor via a shim context (firstBlock handled by
                    // insertBlock above; processList may insertBlock again
                    // for its first item -- acceptable minor extra block in
                    // the rare empty-first-para case).
                    ReaderCtx sub = ctx;
                    sub.firstBlock = false;
                    processList(bc, cellCursor, sub, 0, tmp);
                    ctx.firstBlock = false;
                }
                else if (isElem(bc, NS_TEXT, QStringLiteral("p")) ||
                    isElem(bc, NS_TEXT, QStringLiteral("h")))
                {
                    if (firstPara)
                    {
                        firstPara = false;
                        // Reuse beginParagraph logic without its firstBlock
                        // document-level handling by temporarily clearing.
                        const bool saved = ctx.firstBlock;
                        ctx.firstBlock = true;
                        // beginParagraph will setBlockFormat on current block.
                        const QTextCharFormat base = beginParagraph(bc,
                            cellCursor,
                            ctx,
                            isElem(bc, NS_TEXT, QStringLiteral("h")),
                            attrNs(bc, NS_TEXT, QStringLiteral("outline-level")).toInt());
                        ctx.firstBlock = saved;
                        insertInlineChildren(bc, cellCursor, base, ctx);
                    }
                    else
                    {
                        const QString sn = attrNs(bc, NS_TEXT, QStringLiteral("style-name"));
                        QTextBlockFormat bf;
                        Qt::Alignment al = Qt::AlignLeft;
                        if (!sn.isEmpty())
                            al = applyParaProps(resolvedParaProps(*ctx.styles, sn), bf);
                        bf.setAlignment(al);
                        if (!sn.isEmpty())
                            bf.setProperty(QTextFormat::UserProperty, sn);
                        cellCursor.insertBlock(bf);
                        const QTextCharFormat base =
                            charFormatForStyle(*ctx.styles, sn, QTextCharFormat());
                        cellCursor.setCharFormat(base);
                        insertInlineChildren(bc, cellCursor, base, ctx);
                    }
                }
                else if (isElem(bc, NS_TABLE, QStringLiteral("table")))
                {
                    // Nested tables are not representable in QTextTable cells
                    // created this way; flatten their paragraphs as text.
                    for (const QDomElement& pe : descendants(bc, NS_TEXT, QStringLiteral("p")))
                    {
                        if (!firstPara)
                            cellCursor.insertBlock();
                        firstPara = false;
                        insertInlineChildren(pe, cellCursor, cellCursor.charFormat(), ctx);
                    }
                }
            }
            if (p.cell.colSpan > 1 || p.cell.rowSpan > 1)
                merges.append({r, c, p.cell.rowSpan, p.cell.colSpan});
        }
    }
    for (const Merge& m : merges)
    {
        const int rs = qMin(m.rs, rows - m.r);
        const int cs = qMin(m.cs, cols - m.c);
        if (rs > 1 || cs > 1)
            table->mergeCells(m.r, m.c, rs, cs);
    }
    // Move cursor to just after the table if a following block exists.
    cursor.setPosition(table->lastPosition() + 1);
}

static void processBlockChildren(const QDomElement& container, QTextCursor& cursor, ReaderCtx& ctx)
{
    for (const QDomElement& child : childElements(container))
    {
        if (isElem(child, NS_TEXT, QStringLiteral("p")) ||
            isElem(child, NS_TEXT, QStringLiteral("h")))
        {
            processParagraphElem(child, cursor, ctx);
        }
        else if (isElem(child, NS_TEXT, QStringLiteral("list")))
        {
            QMap<QPair<QString, int>, QTextList*> lists;
            processList(child, cursor, ctx, 0, lists);
        }
        else if (isElem(child, NS_TABLE, QStringLiteral("table")))
        {
            processTable(child, cursor, ctx);
        }
        else if (isElem(child, NS_TEXT, QStringLiteral("section")) ||
            isElem(child, NS_OFFICE, QStringLiteral("text")) ||
            isElem(child, NS_OFFICE, QStringLiteral("body")) ||
            isElem(child, NS_TEXT, QStringLiteral("list-item")))
        {
            processBlockChildren(child, cursor, ctx);
        }
        else if (isElem(child, NS_DRAW, QStringLiteral("frame")))
        {
            if (!ctx.firstBlock)
                cursor.insertBlock();
            ctx.firstBlock = false;
            insertInlineNode(child, cursor, cursor.charFormat(), ctx);
        }
        // anything else (annotations, shapes metadata) is skipped
    }
}

static std::shared_ptr<QTextDocument> buildOdtHeaderFooterDoc(
    const QDomElement& elem, ReaderCtx& ctx)
{
    if (elem.isNull())
        return nullptr;
    auto doc = std::make_shared<QTextDocument>();
    QTextCursor cursor(doc.get());
    ReaderCtx sub = ctx;
    sub.doc = doc.get();
    sub.firstBlock = true;
    sub.sectionsAccum = nullptr;
    processBlockChildren(elem, cursor, sub);
    return doc;
}

static void finalizeOdtSection(ReaderCtx& ctx)
{
    if (!ctx.sectionsAccum)
        return;
    if (ctx.currentMaster.isEmpty())
    {
        if (ctx.styles->masterOrder.isEmpty())
            return;
        ctx.currentMaster = ctx.styles->masterOrder.first();
    }
    auto cached = ctx.masterSectionCache.find(ctx.currentMaster);
    if (cached != ctx.masterSectionCache.end())
    {
        PageSection sec = cached.value();
        sec.startBlock = ctx.currentSectionStart;
        ctx.sectionsAccum->append(sec);
        return;
    }
    PageSection sec;
    sec.startBlock = ctx.currentSectionStart;
    sec.masterName = ctx.currentMaster;
    const OdtStyleStore& store = *ctx.styles;
    const auto mit = store.masters.find(ctx.currentMaster);
    if (mit != store.masters.end())
    {
        const OdtMasterPage& mp = mit.value();
        const auto lit = store.layouts.find(mp.layoutName);
        if (lit != store.layouts.end())
        {
            sec.pageSize = lit.value().size;
            sec.margins = lit.value().margins;
            sec.background = lit.value().background;
            const QString href = lit.value().backgroundImageHref;
            if (!href.isEmpty() && ctx.zip)
            {
                QString key = href;
                if (key.startsWith(QLatin1String("./")))
                    key = key.mid(2);
                key = QDir::cleanPath(key);
                if (hasOdtEntry(*ctx.zip, key))
                {
                    sec.backgroundImage = extractOdtEntry(*ctx.zip, key);
                    sec.backgroundImageName = key;
                }
            }
        }
        sec.header = buildOdtHeaderFooterDoc(mp.header.isNull() ? mp.headerRight : mp.header, ctx);
        sec.footer = buildOdtHeaderFooterDoc(mp.footer.isNull() ? mp.footerRight : mp.footer, ctx);
        sec.evenHeader = buildOdtHeaderFooterDoc(mp.headerLeft, ctx);
        sec.evenFooter = buildOdtHeaderFooterDoc(mp.footerLeft, ctx);
    }
    ctx.masterSectionCache.insert(ctx.currentMaster, sec);
    ctx.sectionsAccum->append(sec);
}

bool OdtConverter::loadFromOdt(const QByteArray& zipData,
    QTextDocument* doc,
    QMarginsF& outMargins,
    QColor& outPageBackground,
    QVector<PageSection>* outSections)
{
    OdtZipAccess zip;
    QString errorDetail;
    if (!openOdtZip(zipData, zip, &errorDetail))
    {
        qWarning() << "ODT load failed:" << errorDetail;
        return false;
    }

    const QByteArray contentXml = extractOdtEntry(zip, CONTENT_XML);
    const bool hasStyles = hasOdtEntry(zip, STYLES_XML);
    const QByteArray stylesXml = hasStyles ? extractOdtEntry(zip, STYLES_XML) : QByteArray();

    // Single DOM parse each. The DOM parser itself rejects malformed XML
    // before we touch the target document, so no separate validation pass
    // is needed (the previous stream-validation pass just doubled cost).
    QDomDocument contentDoc;
    {
        QString err;
        if (!loadDomDocument(contentDoc, contentXml, &err))
        {
            qDebug() << "DOM parse failed for content.xml:" << err;
            return false;
        }
    }
    QDomDocument stylesDoc;
    const bool haveStylesDoc = hasStyles && loadDomDocument(stylesDoc, stylesXml);

    OdtStyleStore store;
    parseStyleDocument(contentDoc, store);
    if (haveStylesDoc)
        parseStyleDocument(stylesDoc, store);

    qreal pgW = 816, pgH = 1056;
    QMarginsF margins(96, 96, 96, 96);
    parseOdtPageGeometryDom(haveStylesDoc ? stylesDoc : contentDoc, pgW, pgH, margins);

    // office:text via the direct body/text path (no full-document search).
    QDomElement officeText;
    for (const QDomElement& c : childElements(contentDoc.documentElement()))
    {
        if (isElem(c, NS_OFFICE, QStringLiteral("body")))
        {
            for (const QDomElement& tc : childElements(c))
                if (isElem(tc, NS_OFFICE, QStringLiteral("text")))
                    officeText = tc;
        }
    }
    if (officeText.isNull())
    {
        const QVector<QDomElement> texts =
            descendants(contentDoc, NS_OFFICE, QStringLiteral("text"));
        if (!texts.isEmpty())
            officeText = texts.first();
    }
    if (officeText.isNull())
        return false;

    doc->clear();
    QTextCursor cursor(doc);
    QVector<PageSection> sectionAccum;
    ReaderCtx ctx;
    ctx.styles = &store;
    ctx.zip = &zip;
    ctx.doc = doc;
    ctx.sectionsAccum = &sectionAccum;
    ctx.currentMaster = store.masters.contains(QStringLiteral("Default"))
        ? QStringLiteral("Default")
        : (store.masters.isEmpty() ? QString {} : store.masters.firstKey());
    ctx.currentSectionStart = 0;
    cursor.beginEditBlock();
    processBlockChildren(officeText, cursor, ctx);
    finalizeOdtSection(ctx);
    cursor.endEditBlock();

    {
        QVector<PageSection> deduped;
        for (const PageSection& sec : sectionAccum)
        {
            if (!deduped.isEmpty() && deduped.last().startBlock == sec.startBlock)
                deduped.last() = sec;
            else
                deduped.append(sec);
        }
        sectionAccum = deduped;
    }
    if (outSections)
        *outSections = sectionAccum;
    if (!sectionAccum.isEmpty())
    {
        pgW = sectionAccum.first().pageSize.width();
        pgH = sectionAccum.first().pageSize.height();
        margins = sectionAccum.first().margins;
    }

    doc->setPageSize(QSizeF(pgW, pgH));
    outMargins = margins;
    outPageBackground = QColor(Qt::white);
    return true;
}
