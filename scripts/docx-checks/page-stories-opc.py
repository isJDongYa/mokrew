# Mokrew
# Copyright (c) 2026 Chen Jiandong
# SPDX-License-Identifier: LicenseRef-Mokrew-1.0
#
# Licensed under the Mokrew License 1.0.
# Free for personal, non-commercial use. Commercial use requires prior authorization.
# Third-party materials retain their own terms.
# https://github.com/isJDongYa/mokrew/blob/main/LICENSE
"""Reopen compiled page stories with the independent python-docx OPC reader."""

from pathlib import Path
import sys

from docx.opc.package import OpcPackage

WORD_PART = "application/vnd.openxmlformats-officedocument.wordprocessingml."
TRANSITIONAL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
STRICT = "http://purl.oclc.org/ooxml/officeDocument/relationships"
CASES = (
    (
        "docx-22-page-stories-ast.docx",
        "/word/document.xml",
        TRANSITIONAL,
        {
            "/word/header3.xml": "header",
            "/word/footer2.xml": "footer",
            "/word/footer3.xml": "footer",
            "/word/settings.xml": "settings",
        },
        ("/word/footer2.xml", "https://example.com/relay-inspection-log"),
    ),
    (
        "docx-37-strict-page-stories-ast.docx",
        "/brief.xml",
        STRICT,
        {"/header1.xml": "header", "/header2.xml": "header", "/settings.xml": "settings"},
        ("/brief.xml", "https://example.org/canal#service"),
    ),
    (
        "docx-69-compiled-header-ast.docx",
        "/word/document.xml",
        TRANSITIONAL,
        {"/word/header2.xml": "header", "/word/settings.xml": "settings"},
        ("/word/header2.xml", "https://example.org/tidal-gate#observations"),
    ),
)

def validate(filename, main_path, namespace, story_parts, hyperlink):
    package = OpcPackage.open(filename)
    parts = {str(part.partname): part for part in package.iter_parts()}
    assert parts[main_path].content_type == WORD_PART + "document.main+xml"
    assert any(
        not rel.is_external
        and rel.reltype == namespace + "/officeDocument"
        and str(rel.target_part.partname) == main_path
        for rel in package.rels.values()
    )
    for path, role in story_parts.items():
        assert parts[path].content_type == WORD_PART + role + "+xml"
        assert any(
            not rel.is_external
            and rel.reltype == namespace + "/" + role
            and str(rel.target_part.partname) == path
            for rel in parts[main_path].rels.values()
        )
    source, url = hyperlink
    assert any(
        rel.is_external and rel.reltype == namespace + "/hyperlink" and rel.target_ref == url
        for rel in parts[source].rels.values()
    )
    for rel in package.iter_rels():
        if not rel.is_external:
            assert str(rel.target_part.partname) in parts
    print("Independent OPC reader opened", filename.name, "with", len(parts), "reachable parts")

if __name__ == "__main__":
    directory = Path(sys.argv[1])
    for name, *checks in CASES:
        validate(directory / name, *checks)
