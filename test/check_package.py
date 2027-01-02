#!/usr/bin/env python3
"""Structural checker for DOCX/ODT packages (stdlib only).

Validates what a strict consumer (Word/LibreOffice) would reject:
  * every XML part is well-formed
  * DOCX: every part is covered by [Content_Types].xml; every internal
    relationship target exists; every r:id/r:embed reference resolves
  * ODT: mimetype is first/stored/correct; manifest entries exist;
    every zip entry is listed in the manifest

Usage: python3 test/check_package.py file.docx [file.odt ...]
Exit code 0 iff all files pass.
"""
import posixpath
import sys
import zipfile
import xml.etree.ElementTree as ET

R_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
REL_NS = "http://schemas.openxmlformats.org/package/2006/relationships"
CT_NS = "http://schemas.openxmlformats.org/package/2006/content-types"
MANIFEST_NS = "urn:oasis:names:tc:opendocument:xmlns:manifest:1.0"
ODT_MIME = "application/vnd.oasis.opendocument.text"


def local(tag):
    return tag.rsplit("}", 1)[-1]


def rels_path_for(part):
    d = posixpath.dirname(part)
    b = posixpath.basename(part)
    return posixpath.join(d, "_rels", b + ".rels") if d else posixpath.join("_rels", b + ".rels")


def check_docx(z, errors):
    names = set(z.namelist())
    ct_root = ET.fromstring(z.read("[Content_Types].xml"))
    defaults = {e.get("Extension").lower() for e in ct_root if local(e.tag) == "Default"}
    overrides = {e.get("PartName") for e in ct_root if local(e.tag) == "Override"}
    for name in names:
        if name.endswith("/") or name == "[Content_Types].xml" or name.endswith(".rels"):
            continue
        ext = name.rsplit(".", 1)[-1].lower() if "." in name else ""
        if ("/" + name) not in overrides and ext not in defaults:
            errors.append(f"part not covered by [Content_Types].xml: {name}")
    # Relationships: targets exist; collect ids per source part.
    ids_by_rels = {}
    for name in names:
        if not name.endswith(".rels"):
            continue
        root = ET.fromstring(z.read(name))
        if name == "_rels/.rels":
            base = ""
        else:
            # word/_rels/document.xml.rels -> word/
            base = posixpath.dirname(posixpath.dirname(name))
        ids = set()
        for rel in root:
            if local(rel.tag) != "Relationship":
                continue
            ids.add(rel.get("Id"))
            if rel.get("TargetMode") == "External":
                continue
            target = rel.get("Target") or ""
            if target.startswith("/"):
                resolved = target.lstrip("/")
            else:
                resolved = posixpath.normpath(posixpath.join(base, target)) if base else target
            if resolved not in names:
                errors.append(f"{name}: target missing: {target} (resolved {resolved})")
        ids_by_rels[name] = ids
    # r:id references resolve in the owning part's rels.
    for name in names:
        if not name.endswith(".xml") or name == "[Content_Types].xml":
            continue
        root = ET.fromstring(z.read(name))
        refs = set()
        for el in root.iter():
            for attr, val in el.attrib.items():
                if attr.startswith(f"{{{R_NS}}}") and local(attr) in ("id", "embed", "link"):
                    refs.add(val)
        if not refs:
            continue
        rp = rels_path_for(name)
        have = ids_by_rels.get(rp, set())
        for ref in sorted(refs):
            if ref not in have:
                errors.append(f"{name}: dangling {ref} (no such id in {rp})")


def check_odt(z, errors):
    infos = z.infolist()
    if not infos or infos[0].filename != "mimetype":
        errors.append("mimetype is not the first zip entry")
    elif infos[0].compress_type != zipfile.ZIP_STORED:
        errors.append("mimetype entry is not stored uncompressed")
    elif z.read("mimetype").decode("utf8", "replace") != ODT_MIME:
        errors.append("mimetype content is not the ODT text mime type")
    root = ET.fromstring(z.read("META-INF/manifest.xml"))
    ns = f"{{{MANIFEST_NS}}}"
    if root.tag != ns + "manifest":
        errors.append(f"manifest root element is {root.tag}, expected {{{MANIFEST_NS}}}manifest")
    listed = set()
    for entry in root:
        if local(entry.tag) != "file-entry":
            continue
        path = entry.get(ns + "full-path") or entry.get("full-path") or ""
        listed.add(path.lstrip("/"))
        if path in ("/", "") or path.endswith("/"):
            continue  # root entry / directory entries have no zip file
        if path.lstrip("/") not in z.namelist():
            errors.append(f"manifest entry missing from zip: {path}")
    for info in infos:
        if info.filename.endswith("/") or info.filename == "META-INF/manifest.xml":
            continue
        if info.filename == "mimetype":
            continue  # represented by the "/" entry, per ODF convention
        if info.filename not in listed:
            errors.append(f"zip entry not listed in manifest: {info.filename}")


def check(path):
    errors = []
    try:
        z = zipfile.ZipFile(path)
    except Exception as e:
        return [f"not a zip file: {e}"]
    names = z.namelist()
    for name in names:
        if name.endswith((".xml", ".rels")):
            try:
                ET.fromstring(z.read(name))
            except Exception as e:
                errors.append(f"malformed XML in {name}: {e}")
    try:
        if "[Content_Types].xml" in names:
            check_docx(z, errors)
        elif "META-INF/manifest.xml" in names:
            check_odt(z, errors)
        else:
            errors.append("neither DOCX nor ODT package structure recognized")
    except Exception as e:
        errors.append(f"structural check crashed: {e}")
        return errors
    return errors


def main():
    if len(sys.argv) < 2:
        print(__doc__)
        return 2
    failed = False
    for path in sys.argv[1:]:
        errs = check(path)
        if errs:
            failed = True
            print(f"FAIL {path}")
            for e in errs:
                print(f"  - {e}")
        else:
            print(f"PASS {path}")
    return 1 if failed else 0


if __name__ == "__main__":
    raise SystemExit(main())
