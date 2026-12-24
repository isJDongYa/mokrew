# Mokrew
# Copyright (c) 2026 Chen Jiandong
# SPDX-License-Identifier: LicenseRef-Mokrew-1.0
#
# Licensed under the Mokrew License 1.0.
# Free for personal, non-commercial use. Commercial use requires prior authorization.
# Third-party materials retain their own terms.
# https://github.com/isJDongYa/mokrew/blob/main/LICENSE
"""Minimal, deterministic fixture with separated and touching transparency."""
from pathlib import Path
import hashlib
import io
import sys
import pikepdf as pk

data = pk.Pdf.new()
font = data.make_indirect(pk.Dictionary(Type=pk.Name.Font, Subtype=pk.Name.Type1, BaseFont=pk.Name.Helvetica))
group = data.make_stream(b'q 0 0 1 rg 0 0 120 78 re f /Half gs 1 0 0 rg 55 22 100 74 re f Q')
group.Type = pk.Name.XObject
group.Subtype = pk.Name.Form
group.BBox = [0, 0, 155, 96]
group.Resources = pk.Dictionary(ExtGState=pk.Dictionary(Half=pk.Dictionary(ca=0.5, CA=0.5)))
group.Group = pk.Dictionary(S=pk.Name.Transparency, CS=pk.Name.DeviceRGB, I=True, K=False)
for top in (272, 100):
    page = data.add_blank_page(page_size=(420, 320))
    page.Resources = pk.Dictionary(Font=pk.Dictionary(F=font), XObject=pk.Dictionary(Panel=group))
    page.Contents = data.make_stream((
        f'q 0.1 0.3 0.5 rg BT /F 22 Tf 58 {top} Td (Vector title 417) Tj ET Q\n'
        'q 1 0 0 1 95 55 cm /Panel Do Q').encode())
buf = io.BytesIO()
data.save(buf, min_version='1.4', deterministic_id=True)
content = buf.getvalue()
digest = hashlib.sha256(content).hexdigest()
samples, output=map(Path,sys.argv[1:3])
assert not output.resolve().is_relative_to(samples.resolve())
out = output/'mixed-source.pdf'
out.write_bytes(content)
source=samples/('arch07-mixed-print-' + digest[:14] + '.pdf')
assert source.read_bytes() == content
print(source.name,digest)

# White ink covers the first title after it was painted. A renderer which
# treats white pixels as empty can wrongly emit visible text on top.
with pk.open(out) as overlay:
    page = overlay.pages[0]
    page.Contents = overlay.make_stream(page.Contents.read_bytes() + b'\nq 1 1 1 rg 20 245 205 59 re f Q')
    buf = io.BytesIO()
    overlay.save(buf, deterministic_id=True)
content = buf.getvalue()
digest = hashlib.sha256(content).hexdigest()
covered = output/'white-source.pdf'
covered.write_bytes(content)
source=samples/('arch07-white-overlay-' + digest[:14] + '.pdf')
assert source.read_bytes() == content
print(source.name,digest)
