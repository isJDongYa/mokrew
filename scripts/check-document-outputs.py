"""Reopen 417 outputs outside Mokrew after desktop, recovery and provider tests.

Set MOKREW_TEST1_DIR and pass each built checkout as an argument. Uses pypdf
only for independent PDF verification. No document runtime is loaded.
Pass --adapters to verify the additional v1 adapter results.
"""
import hashlib
import json
import os
from pathlib import Path
import sys
import xml.etree.ElementTree as ET
from zipfile import ZipFile


def read(path):
    return json.loads(path.read_text(encoding="utf-8"))


def digest(path):
    return hashlib.sha256(path.read_bytes()).hexdigest()


def value(node, attr):
    return node.attrib["{http://schemas.openxmlformats.org/wordprocessingml/2006/main}" + attr]


def text(node):
    return "".join(t.text or "" for t in node.iterfind(".//{*}t"))


def word(archive, number):
    root = ET.fromstring(archive.read("word/document.xml"))
    paras = root.find(".//{*}body").findall("{*}p")
    assert [text(p) for p in paras] == ["ALPHA " + number, "CONTROL   /   Second paragraph"]
    runs = paras[0].findall("{*}r")
    assert runs[0].find("{*}rPr/{*}b") is not None
    assert "".join(map(text, runs[1:])) == number
    for run in runs[1:]:
        assert value(run.find("{*}rPr/{*}color"), "val") == "006A7C"
        assert value(run.find("{*}rPr/{*}sz"), "val") == "52"
    return {"paragraphs": list(map(text, paras)), "numberStyle": ["006A7C", 52]}


def sheet(archive, number):
    root = ET.fromstring(archive.read("xl/worksheets/sheet1.xml"))
    cells = {c.attrib["r"]: c for c in root.iterfind(".//{*}c")}
    formulas = [cells[key].findtext("{*}f") for key in ("A1", "B1", "C1")]
    assert formulas == [None, "A1+1", "B1*2"]
    cache = [int(cells[key].findtext("{*}v")) for key in ("A1", "B1", "C1")]
    n = int(number)
    assert cache == [n, n+1, (n+1)*2], cache
    assert [text(cells[key]) for key in ("A2", "B2", "C2")] == ["INPUT", "PLUS ONE", "DOUBLE"]
    return {"formulas": formulas, "values": cache}


def presentation(archive, number):
    slide = ET.fromstring(archive.read("ppt/slides/slide1.xml"))
    names = [(n.attrib["id"], n.attrib["name"]) for n in slide.iterfind(".//{*}cNvPr")]
    assert names == [("1", ""), ("2", "Native marker"), ("3", "Angle control"),
                     ("4", "Rectangle 3"), ("5", "Rectangle 4")]
    positions = [(off.attrib["x"], off.attrib["y"]) for off in slide.iterfind(".//{*}off")]
    assert positions == [("914400", "1325880"), ("1051560", "3063240"),
                         ("1051560", "3063240"), ("2057400", "3063240")]
    title = text(slide.find(".//{*}sp"))
    assert title == "ALPHA " + number
    return {"title": title, "names": names, "positions": positions}


def inspect(path, fmt, number):
    if fmt == "pdf":
        from pypdf import PdfReader
        reader = PdfReader(path, strict=True)
        assert len(reader.pages) == 1
        lines = reader.pages[0].extract_text().splitlines()
        assert lines == ["ALPHA " + number, "CONTROL  /  Native page text"], lines
        return {"pages": 1, "lines": lines}
    with ZipFile(path) as archive:
        assert archive.testzip() is None
        assert len(set(archive.namelist())) == len(archive.namelist())
        return {"docx": word, "xlsx": sheet, "pptx": presentation}[fmt](archive, number)


def check(worktree):
    ev = worktree / "tmp/arch07"
    ui = ev / "session417/files"
    session = read(ui / "session.json")
    fmt = Path(session["name"]).suffix[1:]
    original = {"docx": "D417", "xlsx": "X417", "pptx": "P417", "pdf": "R417"}[fmt] + "." + fmt
    fixture = Path(os.environ["MOKREW_TEST1_DIR"]) / "__echoink_document_fixtures__" / fmt / session["name"]
    recovery = Path((ev / "recovery.log").read_text().splitlines()[0])
    rebind = Path((ev / "rebind.log").read_text().splitlines()[0])
    receipt = read(recovery / "verified.json")
    report = read(rebind / "report.json")
    phases = {step["phase"]: step for step in report["steps"]}
    assert session["steps"][-1]["step"] == "verified"
    assert report["steps"][-1]["phase"] == "snapshot-verified"
    lock = digest(worktree / "dist/tree/tree-lock.json")
    assert lock == session["build"] == report["build"] == receipt["build"]
    assert session["original"] == receipt["original"] == digest(fixture)
    assert session["steps"][-1]["output"] == receipt["output"]
    snapshot = phases["snapshot-verified"]
    latest = "419" if fmt == "docx" else "4172"
    replaced = "414" if fmt == "docx" else "4174"
    results = {}
    for role, path, number, sha in [
        ("desktop", ui / session["name"], latest, receipt["output"]),
        ("recovery", recovery / "project" / original, latest, receipt["output"]),
        ("replacement", rebind / ("replacement-" + original), replaced, phases["verified"]["sha"]),
        ("frozen", rebind / ("frozen-" + original), "417", snapshot["version"]),
        ("current", rebind / "workspace" / original, latest, snapshot["latest"]),
    ]:
        assert digest(path) == sha, path
        results[role] = dict(path=str(path), sha256=sha, content=inspect(path, fmt, number))
    assert results["desktop"]["content"] == results["current"]["content"]
    assert digest(fixture) == session["original"]
    output = dict(format=fmt, build=lock, source=str(fixture), original=digest(fixture), results=results)
    (ev / "outputs.json").write_text(json.dumps(output, indent=2, ensure_ascii=False) + "\n")
    print(fmt, lock[:12], len(results), "outputs verified")


def check_adapters(worktree):
    ev = worktree / "tmp/arch07"
    folder = Path((ev / "adapter.log").read_text().splitlines()[0])
    report = read(folder / "report.json")
    assert report["steps"][-1]["stage"] == "verified"
    fmt = report["format"]
    lock = digest(worktree / "dist/tree/tree-lock.json")
    assert lock == report["build"]
    assert report["sha"] == digest(Path(report["source"]))
    stages = {step["stage"]: step for step in report["steps"]}
    data = {
        "docx": [("typing.docx", "reopen", "417273")],
        "xlsx": [("data-a.xlsx", "reopen-data-a", "4172"), ("data-b.xlsx", "reopen-data-b", "4179")],
        "pptx": [("title.pptx", "reopen", "4172")],
    }
    results = {}
    for name, stage, number in data.get(fmt, ()):
        path = folder / "workspace" / name
        expected = stages[stage]["state"]["disk"]
        assert digest(path) == expected
        results[name] = dict(sha256=expected, content=inspect(path, fmt, number))
    if fmt == "pdf":
        from pypdf import PdfReader
        path = folder / "workspace/restricted.pdf"
        assert digest(path) == stages["recheck"]["protected"]
        pdf = PdfReader(path, strict=True)
        assert pdf.is_encrypted
        assert not int(pdf.trailer["/Encrypt"]["/P"]) & 16
        names = [s["name"] for s in report["steps"] if s["stage"] == "denied"]
        assert names == ["retired-resource", "text", "image", "ocr", "search", "attachment"]
        results[path.name] = dict(sha256=digest(path), encrypted=True, copy=False, denied=names)
    assert results
    result = dict(format=fmt, build=lock, results=results)
    (folder / "outputs.json").write_text(json.dumps(result, indent=2) + "\n")
    print(fmt, lock[:12], len(results), "adapter files verified")


if __name__ == "__main__":
    if not __debug__ or len(sys.argv) < 2:
        sys.exit("Run with Python assertions enabled and supply one or more checkout paths")
    adapters = sys.argv[1] == "--adapters"
    paths = sys.argv[2:] if adapters else sys.argv[1:]
    if not paths:
        sys.exit("Supply a built checkout to verify")
    for checkout in paths:
        (check_adapters if adapters else check)(Path(checkout).resolve())
