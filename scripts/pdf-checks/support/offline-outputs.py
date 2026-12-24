# Mokrew
# Copyright (c) 2026 Chen Jiandong
# SPDX-License-Identifier: LicenseRef-Mokrew-1.0
#
# Licensed under the Mokrew License 1.0.
# Free for personal, non-commercial use. Commercial use requires prior authorization.
# Third-party materials retain their own terms.
# https://github.com/isJDongYa/mokrew/blob/main/LICENSE
"""Read-only corroboration of cold-start desktop files and local-only requests."""
import hashlib
import json
from pathlib import Path
import re
import sys

from PIL import Image
import pikepdf
import pymupdf

root = Path(sys.argv[1])
build = Path(sys.argv[2])
digest = lambda path: hashlib.sha256(path.read_bytes()).hexdigest()
tag = digest(build / "tree-lock.json")
assert (root.parent / "build.sha256").read_text().strip() == tag
packages = build / "node_modules/@mokrew"
web = packages / "growth.web/dist/ui"
docs = packages / "growth.documents/dist"
files = list((packages / "growth.document.pdf/dist").rglob("*.js"))
files.extend((docs / "tools").rglob("*.js"))
for folder, patterns in [(web, ["pdf*.js", "office-pdf*.js", "document-view.js"]),
                         (docs, ["pdf*.js", "documents.js"])]:
    for pattern in patterns:
        files.extend(folder.glob(pattern))
assert len(files) > 100
# Narrow check of account and commerce gates in the selected build. The
# network deny log and end-to-end calls are the independent runtime tests.
keywords = r"accountId|premium|purchase|entitlement|licenseKey|paywall|会员|账户|账号|购买|在线许可"
for file in files:
    assert not re.search(keywords, file.read_text(), re.I), file.name
network = {}
for name in ["network", "electron-network"]:
    data = json.loads((root / (name + ".json")).read_text())
    assert sorted(r["host"] for r in data["probes"]) == ["192.0.2.1", "2001:db8::1"]
    assert {r["result"] for r in data["probes"]} == {"ERR_OFFLINE"}
    assert [r["host"] for r in data["rejected"]] == ["192.0.2.1", "2001:db8::1"]
    hosts = sorted({r["host"] for r in data["requests"]})
    assert set(hosts) <= {"localhost", "127.0.0.1", "::1", "[::1]"}
    network[name] = dict(hosts=hosts, count=len(data["requests"]))
runs = json.loads((root / "offline.json").read_text())
assert [row["actor"] for row in runs] == ["user", "command", "agent"]
assert len({r["saved"] for r in runs}) == 1
assert len({r["result"]["source"] for r in runs}) == 1
assert len({r["result"]["png"] for r in runs}) == 1
outputs = []
for row in runs:
    actor = row["actor"]
    pdf, png = root / (actor + ".pdf"), root / (actor + ".png")
    assert digest(pdf) == row["saved"]
    assert digest(png) == row["result"]["png"]
    with pikepdf.open(pdf) as file:
        assert file.check_pdf_syntax() == []
        assert len(file.pages) == 1
    with pymupdf.open(pdf) as file:
        native = file[0].get_text()
        assert "Plain RED Italic" in native and "BOLD" not in native
    with Image.open(png) as page:
        assert page.size == (496, 672)
        assert abs(page.info["dpi"][0] - 96) < 0.1
        rgb = page.convert("RGB").split()
        assert len({c.tobytes() for c in rgb}) == 1
        assert rgb[0].getextrema()[0] < 90
    outputs.append(dict(actor=actor, pdf=digest(pdf), png=digest(png), text=native))
report = dict(outputs=outputs, network=network, build=tag, inspected=len(files), search=keywords,
              paths={str(file.relative_to(packages)): digest(file) for file in sorted(files)})
(root / "independent.json").write_text(json.dumps(report, indent=2))
print(root.parent.name, len(files), "modules,", network, "3 identical PDF and PNG outputs")
