# Mokrew
# Copyright (c) 2026 Chen Jiandong
# SPDX-License-Identifier: LicenseRef-Mokrew-1.0
#
# Licensed under the Mokrew License 1.0.
# Free for personal, non-commercial use. Commercial use requires prior authorization.
# Third-party materials retain their own terms.
# https://github.com/isJDongYa/mokrew/blob/main/LICENSE
"""Reconcile real reader output with manually fixed source annotations. Do not override pixel gates."""
import hashlib
import json
import subprocess
import sys
from pathlib import Path

import pypdf
import pymupdf
from PIL import Image, ImageChops, ImageDraw

source, dest = map(Path, sys.argv[1:])
oracle = json.loads((dest / "oracle.json").read_text())
report = []
for label in json.loads((dest / "annotation.json").read_text()):
    name, code = label["name"], label["code"]
    left, right = source / name, dest / name
    output = {"code": code, "name": name, "readers": []}
    for path, word in [(left, label["fromText"]), (right, label["toText"])]:
        doc = pypdf.PdfReader(path, strict=True)
        page = doc.pages[0]
        rows = []
        def inspect(text, cm, tm, font, size):
            if text.strip() == word:
                rows.append([*tm[4:], size, str(font["/BaseFont"])[1:]])
        extracted = page.extract_text(visitor_text=inspect)
        assert rows == [[label["x"], label["y"], label["size"], label["font"]]], (name, rows)
        if code == "84":
            for grid in label["grids"]:
                for row in grid:
                    for value in row:
                        if value:
                            assert value.replace("Harbor manifest", word) in extracted
        if code == "88":
            assert extracted.index("Proceed at slack tide.") < extracted.index(word)
            assert label["sequence"].index("Proceed at slack tide.") > 0
            output["order"] = "stream starts with concluding sentence, structure order begins with title"
        with pymupdf.open(path) as other:
            assert len(doc.pages) == len(other)
            matches = [span for block in other[0].get_text("dict")["blocks"]
                       for line in block.get("lines", []) for span in line["spans"] if word == span["text"]]
            assert len(matches) == 1, (name, word, matches)
            span = matches[0]
            expected = [label["x"] - float(page.cropbox.left), float(page.cropbox.top) - label["y"]]
            assert all(abs(u-v) < 0.01 for u,v in zip(span["origin"],expected))
            assert abs(span["size"] - label["size"]) < 0.01
            output["readers"].append(dict(raw=rows,origin=span["origin"],size=span["size"],font=span["font"],
                textDigest=hashlib.sha256(extracted.encode()).hexdigest()))
    measure = oracle[name]
    render, write = measure["render"], measure["write"]
    assert write["written"] and write["untouched"]
    output.update(render="pass" if render["ok"] else "review", syntax="pass" if write["ok"] else "warning",
                  pixels=render["pixels"],outside=render["outsideCharacters"],face=label["fontEvidence"])
    assert render["ok"] and write["ok"] and write["qpdf"] == 0 and not write["warnings"]
    if code == "67":
        warnings = [r.split(", object ")[-1] for r in write["originalWarnings"]]
        assert len(warnings) == 1 and "Resources is missing" in warnings[0]
        with pymupdf.open(left) as a, pymupdf.open(right) as b:
            assert a.xref_object(28) == b.xref_object(28)
            assert a.xref_object(29) == b.xref_object(29)
            assert a.xref_stream_raw(29) == b.xref_stream_raw(29)
            assert "/Resources" not in a.xref_object(28)
            assert a.xref_get_key(2, "Resources")[0] == "null"
            assert b.xref_get_key(2, "Resources") == ("dict", "<<>>")
            assert a.xref_get_key(2, "Kids") == b.xref_get_key(2, "Kids")
            output["originalWarning"] = warnings[0]
            output["unchangedObject"] = a.xref_object(28)
    # Poppler is a second rasterizer, independent of the editor and the text extraction tools.
    prefix = dest / (left.stem + ".poppler")
    subprocess.run(["pdftoppm","-cropbox","-f","1","-l","1","-singlefile","-r","144","-png",str(left),str(prefix)],check=True)
    pop = Image.open(str(prefix) + ".png").convert("RGB")
    original = Image.open(right.with_suffix(".png")).convert("RGBA")
    canvas = Image.new("RGB", original.size, "white")
    canvas.paste(original,mask=original.getchannel("A"))
    assert canvas.size == pop.size
    with pymupdf.open(left) as pdf:
        p = pdf[0]
        pix = p.get_pixmap(matrix=pymupdf.Matrix(2,2))
        ref = Image.frombytes("RGB", canvas.size, pix.samples)
        def differences(a,b):
            channels = ImageChops.difference(a,b).split()
            peak = ImageChops.lighter(ImageChops.lighter(*channels[:2]),channels[2])
            return sum(peak.histogram()[33:])
        output["popplerVsApp"] = differences(canvas,pop)
        output["popplerVsReference"] = differences(ref,pop)
        assert differences(canvas,ref) == render["pixels"]
        if code == "57":
            image_id = p.get_images()[0][0]
            assert pdf.xref_get_key(image_id,"Interpolate")[0] == "null"
            pixels = pymupdf.Pixmap(pdf,image_id)
            source_image = Image.frombytes("RGB",(100,60),pixels.samples)
            assert len(source_image.getcolors()) == 2
            enlarged = source_image.resize((200,120),Image.Resampling.NEAREST)
            output["edges"] = []
            for x in [100,500]:
                bounds = (x,260,x+200,380)
                a, b = canvas.crop(bounds),ref.crop(bounds)
                assert differences(a,enlarged) == 0
                assert differences(a,b) == 240
                assert ImageChops.difference(a,b).getbbox() == (99,0,101,120)
                output["edges"].append(dict(box=bounds,nearest=differences(a,enlarged),reader=differences(a,b),
                    poppler=differences(a,pop.crop(bounds)),appColors=len(a.getcolors()),referenceColors=len(b.getcolors())))
            assert render["outsideCharacters"] == 480
        else:
            assert render["outsideCharacters"] == 0
    report.append(output)
(dest / "review.json").write_text(json.dumps(report,ensure_ascii=False,indent=2))
