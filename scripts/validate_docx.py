#!/usr/bin/env python3
"""Check DOCX semantic links and generated control tags."""
import argparse
import re
import sys
import zipfile
from pathlib import Path

from lxml import etree  # type: ignore[reportAttributeAccessIssue]


W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
A = "http://schemas.openxmlformats.org/drawingml/2006/main"
R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
REL = "http://schemas.openxmlformats.org/package/2006/relationships"


def w(tag: str) -> str:
    return f"{{{W}}}{tag}"


def a(tag: str) -> str:
    return f"{{{A}}}{tag}"


def r(tag: str) -> str:
    return f"{{{R}}}{tag}"


FIELD_TARGETS = (
    ("REF", re.compile(r"\bREF\s+([^\s\\]+)")),
    ("PAGEREF", re.compile(r"\bPAGEREF\s+([^\s\\]+)")),
)
TOC_PAGE_MARKER = "MD2GOST_TOC_"


def word_xml_parts(parts: dict[str, bytes]) -> dict[str, etree._Element]:
    roots = {}
    for name, data in parts.items():
        if not re.fullmatch(r"word/(document|header\d+|footer\d+)\.xml", name):
            continue
        roots[name] = etree.fromstring(data)
    return roots


def relationships(parts: dict[str, bytes], part_name: str) -> dict[str, etree._Element]:
    directory, filename = part_name.rsplit("/", 1)
    relations_name = f"{directory}/_rels/{filename}.rels"
    if relations_name not in parts:
        return {}
    root = etree.fromstring(parts[relations_name])
    return {item.get("Id"): item for item in root.iter(f"{{{REL}}}Relationship") if item.get("Id")}


def validate_docx(path: Path) -> list[str]:
    """Return semantic validation errors for one DOCX file."""
    try:
        with zipfile.ZipFile(path) as document:
            parts = {item.filename: document.read(item.filename) for item in document.infolist()}
    except (OSError, zipfile.BadZipFile) as exc:
        return [f"cannot read DOCX: {exc}"]

    if "word/document.xml" not in parts:
        return ["missing word/document.xml"]

    try:
        roots = word_xml_parts(parts)
    except etree.XMLSyntaxError as exc:
        return [f"invalid Word XML: {exc}"]

    errors = []
    bookmarks = set()
    for name, root in roots.items():
        starts = list(root.iter(w("bookmarkStart")))
        end_ids = {bookmark.get(w("id")) for bookmark in root.iter(w("bookmarkEnd"))}
        start_ids = set()
        for bookmark in starts:
            anchor = bookmark.get(w("name")) or ""
            if not anchor:
                errors.append(f"{name}: bookmark without a name")
                continue
            identifier = bookmark.get(w("id"))
            if not identifier:
                errors.append(f"{name}: bookmark '{anchor}' without an id")
            elif identifier in start_ids:
                errors.append(f"{name}: duplicate bookmark id '{identifier}'")
            else:
                start_ids.add(identifier)
                if identifier not in end_ids:
                    errors.append(f"{name}: bookmark '{anchor}' has no matching end")
            if anchor in bookmarks:
                errors.append(f"duplicate bookmark '{anchor}'")
            bookmarks.add(anchor)
            if anchor.startswith("nonum_"):
                errors.append(f"unremoved control bookmark '{anchor}'")
        for identifier in end_ids - start_ids:
            errors.append(f"{name}: bookmark end '{identifier}' has no matching start")

    for name, root in roots.items():
        try:
            relations = relationships(parts, name)
        except etree.XMLSyntaxError as exc:
            errors.append(f"{name}: invalid relationship XML: {exc}")
            relations = {}
        for field in root.iter(w("fldSimple")):
            instruction = field.get(w("instr")) or ""
            for field_type, pattern in FIELD_TARGETS:
                match = pattern.search(instruction)
                if match and match.group(1) not in bookmarks:
                    errors.append(f"{name}: missing {field_type} target '{match.group(1)}'")
        for hyperlink in root.iter(w("hyperlink")):
            anchor = hyperlink.get(w("anchor"))
            if anchor and anchor not in bookmarks:
                errors.append(f"{name}: missing hyperlink target '{anchor}'")
        for image in root.iter(a("blip")):
            identifier = image.get(r("embed"))
            if not identifier:
                errors.append(f"{name}: image without an embed relationship")
            elif identifier not in relations:
                errors.append(f"{name}: missing image relationship '{identifier}'")
            elif not (relations[identifier].get("Type") or "").endswith("/image"):
                errors.append(f"{name}: image relationship '{identifier}' is not an image")
        text = "".join(node.text or "" for node in root.iter(w("t")))
        if "[-]" in text:
            errors.append(f"{name}: unremoved heading tag '[-]'")
        if TOC_PAGE_MARKER in text:
            errors.append(f"{name}: unremoved TOC page marker")

    return errors


def main() -> int:
    parser = argparse.ArgumentParser(description="Check DOCX semantic links and control tags")
    parser.add_argument("document", type=Path, help="DOCX file to check")
    args = parser.parse_args()

    errors = validate_docx(args.document)
    if errors:
        for error in errors:
            print(f"DOCX validation: ERROR: {error}", file=sys.stderr)
        return 1
    print("DOCX validation: OK")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
