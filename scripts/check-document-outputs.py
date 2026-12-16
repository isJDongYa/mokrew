"""Reopen 417 outputs outside Mokrew after desktop, recovery and provider tests.

Set MOKREW_TEST1_DIR and pass each built checkout as an argument. Uses pypdf
only for independent PDF verification. No document runtime is loaded.
Pass --assemblies after the nine assembly runs and the ordinary output checks,
with DOCX, XLSX, PPTX and PDF checkouts in that order.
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


def combined_file(path, fmt, together):
    if fmt == "pdf":
        from pypdf import PdfReader
        reader = PdfReader(path, strict=True)
        assert together and len(reader.pages) == 2
        ids = [p.indirect_reference.idnum for p in reader.pages]
        assert len(set(ids)) == 2
        for page in reader.pages:
            assert list(page.mediabox) == [0, 0, 600, 720]
            assert page.extract_text().splitlines() == ["ALPHA 417", "CONTROL  /  Native page text"]
        return dict(pageObjects=ids)
    if fmt == "xlsx":
        return inspect(path, fmt, "4172")
    with ZipFile(path) as archive:
        assert archive.testzip() is None
        assert len(archive.namelist()) == len(set(archive.namelist()))
        if fmt == "docx":
            doc = ET.fromstring(archive.read("word/document.xml"))
            paragraphs = list(map(text, doc.findall("./{*}body/{*}p")))
            assert paragraphs == ["ALPHA 417", "CONTROL   /   Second paragraph",
                                  "Combined witness" if together else "Still editable"], paragraphs
            return dict(paragraphs=paragraphs)
        assert fmt == "pptx" and together
        title = presentation(archive, "417")
        deck = ET.fromstring(archive.read("ppt/presentation.xml"))
        rels = ET.fromstring(archive.read("ppt/_rels/presentation.xml.rels"))
        slides = deck.findall("./{*}sldIdLst/{*}sldId")
        assert len(slides) == len({s.attrib["id"] for s in slides}) == 3
        mapping = {r.attrib["Id"]: r.attrib["Target"] for r in rels
                   if r.attrib["Type"].endswith("/slide") and r.get("TargetMode") != "External"}
        key = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id"
        parts = [mapping[s.attrib[key]] for s in slides]
        assert parts == [f"slides/slide{i}.xml" for i in range(1, 4)], parts
        control, added = [ET.fromstring(archive.read("ppt/" + p)) for p in parts[1:]]
        assert text(control) == "CONTROL 417"
        assert added.find("{*}cSld").attrib["name"] == "Combined witness"
        return dict(**title, parts=parts)


def check_assemblies(checkouts):
    """Compare the isolated and combined providers with the current four builds."""
    names = {"docx": "D417.docx", "xlsx": "X417.xlsx", "pptx": "P417.pptx", "pdf": "R417.pdf"}
    assert len(checkouts) == len(names), "Expected DOCX, XLSX, PPTX and PDF checkouts in order"
    roots = dict(zip(names, map(Path, checkouts)))
    host = Path(__file__).resolve().parents[1]
    evidence = host / "tmp/arch07"
    builds = {k: digest(w / "dist/tree/tree-lock.json") for k, w in roots.items()}
    samples = {}
    for k, w in roots.items():
        session = read(w / "tmp/arch07/session417/files/session.json")
        original = Path(os.environ["MOKREW_TEST1_DIR"]) / "__echoink_document_fixtures__" / k / session["name"]
        samples[k] = digest(original)
        assert session["original"] == samples[k] and session["build"] == builds[k]
        assert session["steps"][-1]["step"] == "verified"
        # A stale unmodified input must fail the same checks as the output.
        try:
            combined_file(original, k, True)
        except AssertionError:
            pass
        else:
            raise AssertionError(f"Combined output check accepted unedited {k}")

    def load(mode):
        log = (evidence / (mode + ".log")).read_text().splitlines()
        assert log[-1] == mode + " passed", mode
        folder = Path(log[0])
        report = read(folder / "report.json")
        assert report["mode"] == mode and report["success"]
        assert report["steps"][0] == dict(event="originals", **samples)
        return folder, report

    results = {}
    for k, name in names.items():
        folder, report = load(k)
        assert report["assembly"] == report["host"] == builds[k]
        saved = folder / ("saved-" + name)
        sha = digest(saved)
        assert sha == report["steps"][-1]["sha"]
        assert sha == read(roots[k] / "tmp/arch07/outputs.json")["results"]["desktop"]["sha256"]
        result = inspect(saved, k, "419" if k == "docx" else "4172")
        results[k] = {k: dict(path=str(saved), sha256=sha, content=result)}

    for mode in ["together", *("without-" + k for k in names)]:
        folder, report = load(mode)
        assert report["host"] == digest(host / "dist/tree/tree-lock.json")
        assert report["assembly"] == digest(folder / "assembly/tree-lock.json")
        absent = mode.removeprefix("without-")
        assert report["sources"] == {k: v for k, v in builds.items() if k != absent}
        if mode == "together":
            writes = {step["f"]: step["sha"] for step in report["steps"] if step["event"] == "publish"}
            opens = {step["f"]: step["sha"] for step in report["steps"] if step["event"] == "reopen"}
            assert writes.keys() == names.keys() and opens == writes
        else:
            missing, other = report["steps"][-2:]
            assert missing["event"] == "absent" and missing["format"] == absent
            assert other["event"] == "unaffected" and other["other"] in report["sources"]
            writes = {other["other"]: other["sha"]}
        results[mode] = {}
        for k, name in names.items():
            file = folder / "workspace" / name
            sha = digest(file)
            if k not in writes:
                assert sha == samples[k], (mode, file)
                continue
            assert sha == writes[k] and sha != samples[k]
            content = combined_file(file, k, mode == "together")
            results[mode][k] = dict(path=str(file), sha256=sha, content=content)
    index = evidence / "assembly-outputs.json"
    index.write_text(json.dumps(dict(builds=builds, rejectedOriginals=samples, results=results), indent=2) + "\n")
    print(len(results), "assemblies,", sum(map(len, results.values())), "saved files verified")


if __name__ == "__main__":
    if not __debug__ or len(sys.argv) < 2:
        sys.exit("Run with Python assertions enabled and supply one or more checkout paths")
    if sys.argv[1] == "--assemblies":
        check_assemblies(sys.argv[2:])
        sys.exit(0)
    adapters = sys.argv[1] == "--adapters"
    paths = sys.argv[2:] if adapters else sys.argv[1:]
    if not paths:
        sys.exit("Supply a built checkout to verify")
    for checkout in paths:
        (check_adapters if adapters else check)(Path(checkout).resolve())
