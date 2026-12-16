"""Verify physical round-two slide and all unrelated parts after the desktop regression."""
from pathlib import Path
import hashlib
import json
import os
import xml.etree.ElementTree as ET
from zipfile import ZipFile


def sha(b):
    return hashlib.sha256(b).hexdigest()


def characters(xml):
    root = ET.fromstring(xml)
    shape = root.find(".//{*}sp")
    assert shape.find(".//{*}cNvPr").get("id") == "2"
    result = []
    for run in shape.find(".//{*}p").findall("{*}r"):
        style = run.find("{*}rPr")
        for char in run.findtext("{*}t"):
            result.append([char, style.find("{*}latin").get("typeface"), style.get("sz"),
                           style.get("b"), style.find(".//{*}srgbClr").get("val")])
    return result


if not __debug__:
    raise RuntimeError("Enable Python assertions")
folder = Path("tmp/arch07/round2/files")
session = json.loads((folder / "session.json").read_text())
steps = {s["step"]: s for s in session["steps"]}
assert session["build"] == sha(Path("dist/tree/tree-lock.json").read_bytes())
assert steps["ui-transaction"]["events"][0]["command"] == steps["agent-transaction"]["events"][0]["command"]
assert steps["reopen"]["value"] == steps["ui-live"]["value"] == steps["agent-live"]["value"] == "ALPHA 417273"
source = Path(os.environ["MOKREW_TEST1_DIR"]) / "__echoink_document_fixtures__/pptx" / session["name"]
output = folder / session["name"]
assert session["original"] == sha(source.read_bytes())
assert steps["verified"]["output"] == sha(output.read_bytes())
slide = "ppt/slides/slide1.xml"
with ZipFile(source) as original, ZipFile(output) as saved:
    assert saved.testzip() is None
    assert sorted(original.namelist()) == sorted(saved.namelist())
    assert len(saved.namelist()) == len(set(saved.namelist()))
    assert all("ppt/slides/slide%d.xml" % i in saved.namelist() for i in range(1, 41))
    hashes = {name: [sha(original.read(name)), sha(saved.read(name))] for name in original.namelist()}
    assert [key for key, (a, b) in hashes.items() if a != b] == [slide]
    before = characters(original.read(slide))
    after = characters(saved.read(slide))
    assert "".join(v[0] for v in after) == "ALPHA 417273"
    assert after[:-3] == before
    assert all(v[1:] == ["Arial", "4600", "1", "006A7C"] for v in after[6:])
result = dict(source=session["original"], output=steps["verified"]["output"], build=session["build"],
              before=before, after=after, parts=hashes)
(folder / "parts.json").write_text(json.dumps(result, indent=2) + "\n")
print("verified", len(hashes)-1, "unchanged parts, including all 39 untouched slides")
