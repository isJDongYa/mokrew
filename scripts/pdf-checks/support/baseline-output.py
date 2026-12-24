# Mokrew
# Copyright (c) 2026 Chen Jiandong
# SPDX-License-Identifier: LicenseRef-Mokrew-1.0
#
# Licensed under the Mokrew License 1.0.
# Free for personal, non-commercial use. Commercial use requires prior authorization.
# Third-party materials retain their own terms.
# https://github.com/isJDongYa/mokrew/blob/main/LICENSE
"""Independent review of generated artifacts in the declared, fixed PDF cohort."""
import hashlib
import json
import math
import subprocess
import sys
from pathlib import Path
import pikepdf
import pymupdf
from PIL import Image, ImageChops, ImageDraw

source, destination = map(Path, sys.argv[1:3])
cohort = json.loads((Path(__file__).resolve().parents[2]/"pdf-core-baseline.json").read_text())
policy = cohort["pixelPolicy"]
scale = policy["scale"]


def raster(page):
    pix = page.get_pixmap(matrix=pymupdf.Matrix(scale, scale), alpha=False)
    return Image.frombytes("RGB", (pix.width, pix.height), pix.samples)


def flatten(image):
    rgba = image.convert("RGBA")
    background = Image.new("RGB", rgba.size, "white")
    background.paste(rgba, mask=rgba.getchannel("A"))
    return background


def error_mask(left, right):
    r, g, b = ImageChops.difference(left, right).split()
    peak = ImageChops.lighter(r, ImageChops.lighter(g, b))
    return peak.point(lambda v: 255 if v > policy["channelDelta"] else 0)


def fraction(mask):
    return mask.histogram()[255] / (mask.width * mask.height)


def compare(page, path):
    oracle = raster(page)
    actual = flatten(Image.open(path))
    if actual.size != oracle.size:
        return {"ok": False, "dimensions": [actual.size, oracle.size]}
    delta = error_mask(oracle, actual)
    n, w, h = policy["grid"], delta.width, delta.height
    cells = [fraction(delta.crop((i*w//n, j*h//n, (i+1)*w//n, (j+1)*h//n))) for i in range(n) for j in range(n)]
    # Spatial diagnostics stay separate from the pass criteria. A font difference
    # still fails the same threshold as any other mismatch.
    outside = delta.copy()
    draw = ImageDraw.Draw(outside)
    for block in page.get_text("rawdict", flags=pymupdf.TEXT_PRESERVE_WHITESPACE)["blocks"]:
        for line in block.get("lines", []):
            for span in line["spans"]:
                for char in span["chars"]:
                    box = pymupdf.Rect(char["bbox"]) * page.rotation_matrix
                    draw.rectangle([math.floor(box.x0 * scale), math.floor(box.y0 * scale),
                                    math.ceil(box.x1 * scale), math.ceil(box.y1 * scale)], fill=0)
    ok = fraction(delta) <= policy["maxGlobalFraction"] and max(cells) <= policy["maxZoneFraction"]
    if not ok:
        delta.save(path.with_suffix(".diff.png"))
        oracle.save(path.with_suffix(".reference.png"))
    return {"ok": ok, "fraction": fraction(delta), "worst": max(cells), "zone": cells.index(max(cells)),
            "pixels": delta.histogram()[255], "outsideCharacters": outside.histogram()[255],
            "size": oracle.size, "oracle": hashlib.sha256(oracle.tobytes()).hexdigest()}


def reopen(item, path, original):
    check = subprocess.run([sys.argv[3], "--check", str(path)], capture_output=True, timeout=20)
    with pikepdf.open(source / item["name"], attempt_recovery=False) as src:
        original_warnings = src.check_pdf_syntax()
    with pikepdf.open(path, attempt_recovery=False) as doc:
        syntax = doc.check_pdf_syntax()
    with pymupdf.open(path) as d:
        page = item["page"] - 1
        before, after = original[page], d[page]
        hits = after.search_for(item["toText"])
        old = before.search_for(item["fromText"])
        expected = pymupdf.Rect(item["originTopLeft"])
        if len(old) != 1 or abs(old[0] - expected) > 0.01:
            raise ValueError("Original target does not match the declared source rectangle")
        spans = [s for b in before.get_text("dict", flags=pymupdf.TEXT_PRESERVE_WHITESPACE)["blocks"]
                 for line in b.get("lines", []) for s in line["spans"] if s["text"] == item["fromText"]]
        if len(spans) != 1:
            raise ValueError("Expected one standard-font text run")
        width = pymupdf.get_text_length(item["toText"], spans[0]["font"], spans[0]["size"])
        replacement = pymupdf.Rect(expected.x0, expected.y0, expected.x0 + width, expected.y1)
        written = len(hits) == 1 and abs(hits[0] - replacement) <= 0.1 and not after.search_for(item["fromText"])
        untouched = 0
        if old and hits:
            if before.rect != after.rect or before.rotation_matrix != after.rotation_matrix:
                raise ValueError("Page geometry changed")
            region = (expected | replacement) * before.rotation_matrix
            pad = policy["writePaddingPt"]
            delta = ImageChops.difference(raster(before), raster(after))
            cut = [math.floor((region.x0-pad)*scale), math.floor((region.y0-pad)*scale),
                   math.ceil((region.x1+pad)*scale), math.ceil((region.y1+pad)*scale)]
            ImageDraw.Draw(delta).rectangle(cut, fill="black")
            untouched = all(raster(a).tobytes() == raster(b).tobytes()
                            for i, (a,b) in enumerate(zip(original,d)) if i != page) and delta.getbbox() is None
        ok = not d.is_repaired and len(original) == len(d) and not syntax and check.returncode == 0
        return {"ok": ok, "qpdf": check.returncode, "warnings": syntax[:3], "originalWarnings": original_warnings[:3], "repaired": d.is_repaired,
                "expected": list(replacement), "actual": [list(hit) for hit in hits],
                "written": written, "untouched": bool(untouched), "pages": len(d)}


results = {}
for item in cohort["sampled"]:
    name = item["name"]
    stem = Path(name).stem
    row = results[name] = {}
    with pymupdf.open(source/name) as doc:
        for kind, ext in [("render","png"), ("write","pdf")]:
            path = destination / (stem+"."+ext)
            try:
                row[kind] = compare(doc[0],path) if kind == "render" else reopen(item,path,doc)
            except Exception as e:
                row[kind] = {"ok": False, "error": str(e)[:240]}
(destination/"oracle.json").write_text(json.dumps(results,ensure_ascii=False,indent=2)+"\n")
