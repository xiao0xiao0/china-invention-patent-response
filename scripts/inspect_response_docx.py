#!/usr/bin/env python3
"""Read-only package checks for Chinese patent-response DOCX files."""

from __future__ import annotations

import argparse
import json
import re
import sys
import zipfile
from pathlib import Path
from xml.etree import ElementTree as ET


NS = {
    "a": "http://schemas.openxmlformats.org/officeDocument/2006/extended-properties",
    "m": "http://schemas.openxmlformats.org/officeDocument/2006/math",
    "o": "urn:schemas-microsoft-com:office:office",
    "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
    "w": "http://schemas.openxmlformats.org/wordprocessingml/2006/main",
}


def read_xml(archive: zipfile.ZipFile, name: str) -> ET.Element | None:
    try:
        return ET.fromstring(archive.read(name))
    except KeyError:
        return None


def count_xpath(root: ET.Element | None, path: str, ns: dict[str, str]) -> int:
    return 0 if root is None else len(root.findall(path, ns))


def main() -> int:
    parser = argparse.ArgumentParser(
        description="Inspect a DOCX package without starting Word or MathType."
    )
    parser.add_argument("docx", type=Path)
    parser.add_argument(
        "--actual-pages",
        type=int,
        help="Actual pages observed from Word/PDF/rendering; used only for comparison.",
    )
    args = parser.parse_args()

    path = args.docx.expanduser().resolve()
    if not path.is_file():
        parser.error(f"file not found: {path}")
    if path.suffix.lower() != ".docx":
        parser.error("input must be a .docx file")

    result: dict[str, object] = {
        "file": str(path),
        "size_bytes": path.stat().st_size,
        "actual_pages_supplied": args.actual_pages,
        "warnings": [],
    }

    try:
        with zipfile.ZipFile(path) as archive:
            names = set(archive.namelist())
            document = read_xml(archive, "word/document.xml")
            if document is None or document.tag != f"{{{NS['w']}}}document" or document.find("w:body", NS) is None:
                result["warnings"].append("Missing or unsupported Word document body in word/document.xml.")
                print(json.dumps(result, ensure_ascii=False, indent=2))
                return 2
            app = read_xml(archive, "docProps/app.xml")
            rels = read_xml(archive, "word/_rels/document.xml.rels")

            cached_pages = None
            if app is not None:
                pages_node = app.find("a:Pages", NS)
                if pages_node is not None and pages_node.text:
                    try:
                        cached_pages = int(pages_node.text)
                    except ValueError:
                        result["warnings"].append("DOCX cached page value is not an integer.")

            external_links = 0
            if rels is not None:
                for rel in list(rels):
                    rel_type = rel.attrib.get("Type", "")
                    if (
                        rel.attrib.get("TargetMode") == "External"
                        and rel_type.endswith("/hyperlink")
                    ):
                        external_links += 1

            xml_text = "".join(document.itertext())

            placeholders = sorted(
                set(
                    re.findall(
                        r"(?:\[TODO[^\]]*\]|\【待[^】]*】|TODO|TBD|待补充|待核验)",
                        xml_text,
                        flags=re.IGNORECASE,
                    )
                )
            )
            media = sorted(name for name in names if name.startswith("word/media/"))
            embeddings = sorted(
                name for name in names if name.startswith("word/embeddings/")
            )

            result.update(
                {
                    "cached_pages_docprops": cached_pages,
                    "paragraphs": count_xpath(document, ".//w:p", NS),
                    "tables": count_xpath(document, ".//w:tbl", NS),
                    "sections": count_xpath(document, ".//w:sectPr", NS),
                    "media_files": len(media),
                    "embedded_objects": len(embeddings),
                    "external_hyperlinks": external_links,
                    "omath_expressions": count_xpath(document, ".//m:oMath", NS),
                    "omath_paragraphs": count_xpath(document, ".//m:oMathPara", NS),
                    "ole_objects": count_xpath(document, ".//w:object", NS),
                    "equation_dsmt4_markers": count_xpath(
                        document, ".//o:OLEObject[@ProgID='Equation.DSMT4']", NS
                    ),
                    "insertions": count_xpath(document, ".//w:ins", NS),
                    "deletions": count_xpath(document, ".//w:del", NS),
                    "replacement_characters": xml_text.count("\ufffd"),
                    "placeholders": placeholders,
                }
            )

            if placeholders:
                result["warnings"].append("Unresolved placeholders were found.")
            if result["replacement_characters"]:
                result["warnings"].append("Unicode replacement characters were found.")
            if args.actual_pages is None:
                result["warnings"].append(
                    "No actual page count supplied; cached DOCX pages are not authoritative."
                )
            elif cached_pages is not None and cached_pages != args.actual_pages:
                result["warnings"].append(
                    "Cached DOCX page count differs from the supplied actual page count."
                )
    except ET.ParseError as exc:
        result["warnings"].append(f"Malformed XML in the DOCX package: {exc}")
        print(json.dumps(result, ensure_ascii=False, indent=2))
        return 2
    except zipfile.BadZipFile:
        result["warnings"].append("The file is not a valid ZIP/DOCX package.")
        print(json.dumps(result, ensure_ascii=False, indent=2))
        return 2

    print(json.dumps(result, ensure_ascii=False, indent=2))
    return 1 if result["warnings"] and result.get("placeholders") else 0


if __name__ == "__main__":
    sys.exit(main())
