# Mokrew
# Copyright (c) 2026 Chen Jiandong
# SPDX-License-Identifier: LicenseRef-Mokrew-1.0
#
# Licensed under the Mokrew License 1.0.
# Free for personal, non-commercial use. Commercial use requires prior authorization.
# Third-party materials retain their own terms.
# https://github.com/isJDongYa/mokrew/blob/main/LICENSE
"""Read the saved annotation graph independently with strict pypdf parsing."""
import hashlib
import io
import json
import sys
import wave
from pathlib import Path

from pypdf import PdfReader


def digest(payload):
    return hashlib.sha256(payload).hexdigest()


def data(spec):
    return spec["/EF"]["/UF"].get_data()


def clips(refs, output):
    assert len(refs) == 2
    results = []
    for index, pointer in enumerate(refs):
        item = pointer.get_object()
        assert item["/Subtype"] == "/Screen" and "/AA" not in item
        action = item["/A"]
        assert action["/S"] == "/Rendition" and action["/OP"] == 0
        assert action.raw_get("/AN").idnum == pointer.idnum
        rendition = action["/R"]
        settings = rendition["/P"]["/MH"]
        assert not settings["/A"].value and settings["/C"].value
        clip = rendition["/C"]
        assert clip["/S"] == "/MCD"
        spec = clip["/D"]
        asset = spec["/EF"]["/UF"]
        assert asset["/Type"] == "/EmbeddedFile" and asset["/Subtype"] == "/" + clip["/CT"]
        body = data(spec)
        assert asset["/Params"]["/Size"] == len(body)
        assert item["/AP"]["/N"]["/Subtype"] == "/Form"
        (output / f"extracted-{index}.bin").write_bytes(body)
        results.append(dict(name=str(spec["/UF"]), mime=str(clip["/CT"]), digest=digest(body), rect=list(item["/Rect"])))
    return results


def annotations(reader, refs):
    items = [ref.get_object() for ref in refs]
    movie, sound, screen, u3d, prc, step, rich, mark, water, projection, trap = items
    legacy = data(movie["/Movie"]["/F"])
    assert legacy.startswith(b"nut/multimedia container")
    video = data(screen["/A"]["/R"]["/C"]["/D"])
    assert video[4:8] == b"ftyp"
    audio = data(screen["/AA"]["/PV"]["/R"]["/C"]["/D"])
    with wave.open(io.BytesIO(audio), "rb") as wav:
        assert (wav.getnchannels(), wav.getframerate(), wav.getnframes()) == (1, 8000, 1000)
    content = rich["/RichMediaContent"]
    models = [u3d["/3DD"]["/3DD"].get_data(), prc["/3DD"].get_data(), step["/3DD"].get_data(),
              data(content["/Assets"]["/Names"][1].get_object())]
    assert models[0].startswith(b"U3D\0") and models[1].startswith(b"PRC") and models[2].startswith(b"ISO-10303-21;")
    assert json.loads(models[3])["accessors"][0]["count"] == 3
    # Inspect the original and reopened dictionaries independently of the effective preview.
    for container in (u3d["/3DD"]["/3DD"], prc["/3DD"], step["/3DD"]):
        view = container["/VA"][1].get_object()
        camera = view["/P"]
        assert view["/XN"] == "Harbor oblique" and "/CS" not in camera
        assert (camera["/N"], camera["/F"], camera["/FOV"]) == (2, 90, 35)
    poster = movie["/Movie"]["/Poster"].get_data()
    snapshot = content["/Views"][0].get_object()["/Snapshot"].get_data()
    form = trap["/AP"]["/N"]["/Active"]
    streams = [legacy, video, audio, sound["/Sound"].get_data(), *models, poster, snapshot, form.get_data()]
    return dict(payloads=list(map(digest, streams)), rects=[list(item["/Rect"]) for item in items],
                names=[str(item["/Subtype"]) for item in items], states=list(map(str, trap["/AnnotStates"])),
                trap=str(form["/TrapStyles"]), versions=[ref.idnum for ref in trap["/Version"]],
                trapModel=str(form["/PCM"]), dimensionType=str(projection["/ExData"]["/M3DREF"]["/Subtype"]),
                lang=str(reader.root_object["/Lang"]))


pdf = PdfReader(sys.argv[1], strict=True)
references = pdf.pages[0]["/Annots"]
print(json.dumps(clips(references, Path(sys.argv[2])) if len(sys.argv) == 3 else annotations(pdf, references)))
