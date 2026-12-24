# Mokrew
# Copyright (c) 2026 Chen Jiandong
# SPDX-License-Identifier: LicenseRef-Mokrew-1.0
#
# Licensed under the Mokrew License 1.0.
# Free for personal, non-commercial use. Commercial use requires prior authorization.
# Third-party materials retain their own terms.
# https://github.com/isJDongYa/mokrew/blob/main/LICENSE
"""Verify raster evidence from the PDF late delivery test without a PDF renderer."""
import hashlib
import json
import math
import sys
from pathlib import Path

from PIL import Image, ImageChops

folder = Path(sys.argv[1])
report = json.loads((folder / "report.json").read_text())
assert report["format"] == "pdf"
images = {}
evidence = {}
for stage in report["events"]:
    if "reads" not in stage:
        continue
    label = stage["event"]
    assert len(stage["reads"]) == 2
    for read in stage["reads"]:
        item = read["image"]
        file = folder / item["file"]
        assert hashlib.sha256(file.read_bytes()).hexdigest() == item["sha"]
        rgb = Image.open(file).convert("RGB")
        assert list(rgb.size) == item["pixels"]
        cx, cy = [a / b for a, b in zip(rgb.size, item["size"])]
        x, y, width, height = item["box"]
        # The PDF text origin is on the baseline, at the lower left.
        title = [math.floor(x * cx), math.floor(rgb.height - (y + height) * cy),
                 math.ceil((x + width) * cx), math.ceil(rgb.height - y * cy)]
        assert item["contentSource"]["operatorIndex"] == 12
        assert item["contentSource"]["streamReference"] == [8, 0]
        if label in images:
            assert ImageChops.difference(rgb, images[label]).getbbox() is None
            assert evidence[label]["title"] == title
        images[label] = rgb
        evidence[label] = dict(title=title, sha=item["sha"], value=stage["value"])
assert ImageChops.difference(images["after"], images["newer-before-delivery"]).getbbox() is None
changed = ImageChops.difference(images["after"], images["before"]).getbbox()
assert changed is not None
left, top, right, bottom = evidence["after"]["title"]
assert left <= changed[0] < changed[2] <= right
assert top <= changed[1] < changed[3] <= bottom
assert changed[2] > evidence["before"]["title"][2]
evidence["difference"] = changed
(folder / "pixels.json").write_text(json.dumps(evidence, indent=2) + "\n")
print("six resource images verified", changed)
