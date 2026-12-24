# Mokrew
# Copyright (c) 2026 Chen Jiandong
# SPDX-License-Identifier: LicenseRef-Mokrew-1.0
#
# Licensed under the Mokrew License 1.0.
# Free for personal, non-commercial use. Commercial use requires prior authorization.
# Third-party materials retain their own terms.
# https://github.com/isJDongYa/mokrew/blob/main/LICENSE
"""Read the soft mask, its XMP and associated file independently of the editor."""
import hashlib
import json
import sys
import xml.etree.ElementTree as ET
import zlib

import pikepdf


def digest(data):
    return hashlib.sha256(data).hexdigest()


expected = json.loads(sys.argv[2])
with pikepdf.open(sys.argv[1]) as pdf:
    mask = pdf.pages[0].Resources.XObject.Detector.SMask
    assert list(map(float, mask.Matte)) == expected["matte"]
    xml = mask.Metadata.read_bytes()
    assert digest(xml) == expected["metadataSha256"]
    title = ET.fromstring(xml).find(".//{http://purl.org/dc/elements/1.1/}title//{http://www.w3.org/1999/02/22-rdf-syntax-ns#}li")
    assert title is not None and title.text == expected["metadataTitle"]
    if "attachedName" in expected:
        note = mask.AF[0]
        assert str(note.F) == expected["attachedName"]
        assert str(note.AFRelationship) == "/Supplement"
        assert digest(note.EF.F.read_bytes()) == expected["noteSha256"]
    else:
        assert mask.get("/AF") is None
    if expected["external"]:
        assert not mask.read_raw_bytes()
        assert list(map(str, mask.FFilter)) == ["/FlateDecode"]
        params = mask.FDecodeParms[0]
        assert [params.Predictor, params.BitsPerComponent, params.Colors] == [2, 8, 1]
        packed = mask.F.EF.F.read_bytes()
        assert digest(packed) == expected["storedSha256"]
        pixels = bytearray(zlib.decompress(packed))
        stride = int(params.Columns)
        assert stride == expected["width"]
        for offset in range(len(pixels)):
            if offset % stride:
                pixels[offset] = (pixels[offset] + pixels[offset - 1]) % 256
    else:
        pixels = mask.read_bytes()
    assert len(pixels) == expected["width"] * expected["height"]
    assert digest(pixels) == expected["alphaSha256"]
    sys.stdout.buffer.write(pixels)
