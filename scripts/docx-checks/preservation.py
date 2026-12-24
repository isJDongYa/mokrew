# Mokrew
# Copyright (c) 2026 Chen Jiandong
# SPDX-License-Identifier: LicenseRef-Mokrew-1.0
#
# Licensed under the Mokrew License 1.0.
# Free for personal, non-commercial use. Commercial use requires prior authorization.
# Third-party materials retain their own terms.
# https://github.com/isJDongYa/mokrew/blob/main/LICENSE
"""Verify the native DOCX witnesses in a completed docx-core directory.

Run python3 scripts/docx-checks/preservation.py <output>/docx-core.
Uses only the Python standard library and the documents written by this run.
"""
from collections import Counter
from hashlib import sha256
from io import BytesIO
import json
from pathlib import Path
import posixpath
import sys
from xml.etree import ElementTree as ET
from zipfile import ZipFile, ZIP_DEFLATED

MAIN = "word/document.xml"
RELS = "word/_rels/document.xml.rels"
WORD = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
REL = "{http://schemas.openxmlformats.org/package/2006/relationships}"
PROBE = "{urn:mokrew:docx:probe}"

def require(ok, message):
    if not ok:
        raise ValueError(message)

def unpack(data):
    with ZipFile(BytesIO(data)) as archive:
        names = archive.namelist()
        require(len(set(names)) == len(names), "duplicate ZIP part")
        require(archive.testzip() is None, "CRC")
        return {name: archive.read(name) for name in names if not name.endswith("/")}

def repack(parts):
    buffer = BytesIO()
    with ZipFile(buffer, "w", compression=ZIP_DEFLATED) as archive:
        for name, data in parts.items():
            archive.writestr(name, data)
    return buffer.getvalue()

def inspect(data):
    parts = unpack(data)
    body = ET.fromstring(parts[MAIN])
    require(body.tag == WORD + "document", "unexpected document namespace")
    types = ET.fromstring(parts["[Content_Types].xml"])
    defaults = {n.get("Extension").lower(): n.get("ContentType") for n in types if n.get("Extension")}
    overrides = {n.get("PartName").lstrip("/"): n.get("ContentType") for n in types if n.get("PartName")}
    for path in parts:
        if path != "[Content_Types].xml":
            require(path in overrides or path.split(".")[-1].lower() in defaults, "missing type for " + path)
    links = {}
    for owner, raw in parts.items():
        if not owner.endswith(".rels"):
            continue
        base = posixpath.dirname(posixpath.dirname(owner))
        for node in ET.fromstring(raw):
            key = owner + "#" + node.attrib["Id"]
            require(key not in links, "duplicate relationship " + key)
            links[key] = dict(node.attrib)
            if node.get("TargetMode") == "External":
                continue
            target = node.get("Target").split("#")[0]
            path = posixpath.normpath(posixpath.join(base, target)).lstrip("/")
            require(path in parts, "missing target " + key + " " + path)
    markers = {}
    for family in ["bookmark", "commentRange", "perm"]:
        start, end = (Counter(n.get(WORD + "id") for n in body.iter(WORD + family + side))
                      for side in ["Start", "End"])
        require(start == end and None not in start, "unpaired " + family)
        markers[family] = dict(start)
    hidden = [(node.tag, sorted(node.attrib.items())) for node in body.iter() if node.tag.startswith(PROBE)]
    return {
        "digest": sha256(data).hexdigest(),
        "parts": {name: sha256(raw).hexdigest() for name, raw in sorted(parts.items())},
        "namespace": body.tag, "relationships": links, "markers": markers, "extensions": hidden,
        "textDigest": sha256("".join(n.text or "" for n in body.iter(WORD + "t")).encode()).hexdigest(),
        "counts": {kind: sum(1 for _ in body.iter(WORD + kind)) for kind in ["tbl", "tr", "tc", "p"]},
    }

def compare(before, after):
    require(before["textDigest"] == after["textDigest"], "visible text")
    for key in ["extensions", "relationships", "markers", "namespace", "counts", "parts"]:
        require(before[key] == after[key], "changed " + key)

def main(folder):
    cases = ["04-overlap.docx", "docx-16-core-extensions.docx", "20-cold-twice.docx",
             "23-after-removal.docx", "54-protected-edges.docx", "18-rich-style-undo.docx"]
    records = {name: inspect((folder / name).read_bytes()) for name in cases}
    require(records[cases[0]]["markers"]["commentRange"], "comment range absent")
    require(len(records[cases[1]]["extensions"]) == 3, "lost extension")
    require(records[cases[2]]["counts"] == {"p": 41, "tr": 10, "tc": 28, "tbl": 3}, "nested structure changed")
    require("word/media/extra.png" in records[cases[3]]["parts"], "new image missing")
    require("word/media/image1.png" not in records[cases[3]]["parts"], "unused image retained")
    require(records[cases[4]]["markers"]["perm"], "permission range absent")
    failures = []
    for name, mode, expected in [(cases[1], "extension", "changed extensions"),
                                 (cases[3], "unused-relation", "changed relationships"),
                                 (cases[0], "comment-end", "unpaired commentRange")]:
        parts = unpack((folder / name).read_bytes())
        owner = RELS if mode == "unused-relation" else MAIN
        root = ET.fromstring(parts[owner])
        if mode == "unused-relation":
            # The added edge is never referenced from document.xml.
            victim = ET.SubElement(root, REL + "Relationship", Id="rUnusedAudit", Target="media/extra.png",
                                   Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image")
        else:
            tag = WORD + "commentRangeEnd" if mode == "comment-end" else PROBE + "property"
            victim = next(root.iter(tag))
        parts[owner] = ET.tostring(root)
        before = inspect(repack(parts))
        parent = next(node for node in root.iter() if victim in node)
        parent.remove(victim)
        parts[owner] = ET.tostring(root)
        text = "".join(n.text or "" for n in ET.fromstring(parts[MAIN]).iter(WORD + "t"))
        require(sha256(text.encode()).hexdigest() == before["textDigest"], "bad corruption control")
        try:
            compare(before, inspect(repack(parts)))
        except ValueError as exc:
            require(str(exc) == expected, str(exc))
            failures.append({"file": name, "removed": mode, "detected": str(exc), "sameBodyText": True})
        else:
            raise AssertionError("undetected corruption " + mode)
    target = folder / "independent-structure.json"
    target.write_text(json.dumps({"witnesses": records, "mutations": failures}, ensure_ascii=False, indent=2) + "\n")
    print("DOCX-K-260", len(records), "native packages checked,", len(failures), "corruptions detected")

if __name__ == "__main__":
    main(Path(sys.argv[1]))
