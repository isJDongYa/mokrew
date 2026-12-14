"""Build explicit font coverage, spacing and affine glyph witnesses."""
from pathlib import Path
import hashlib
import io
import sys
import pymupdf as fitz
from fontTools import subset
from fontTools.ttLib import TTFont

target = Path(sys.argv[1]) / 'pdf-core-mokrew-k086-font-boundaries-20261214-cd72.pdf'
source = fitz.Font(fontname='china-s').buffer
document = fitz.open()

def section(text, available, size=22):
    font = TTFont(io.BytesIO(source), recalcTimestamp=False)
    selector = subset.Subsetter()
    selector.populate(text=available)
    selector.subset(font)
    assert set(map(ord, available)) <= set(font.getBestCmap())
    data = io.BytesIO()
    font.save(data)
    page = document.new_page(width=510, height=420)
    page.insert_font(fontname='LocalCN', fontbuffer=data.getvalue())
    page.insert_text((35, 56), text, fontsize=size, fontname='LocalCN')

section('北京', '北京')
section('王明', '王明')
section('合同 2026-12-14', '合同金额￥，．－元日月年日期税率％货号件千克 AB-0123456789０１２３４５６７８９', 16)
page = document.new_page(width=1280, height=420)
page.insert_text((20, 35), 'Metric', fontname='cour', fontsize=7)
long = 'AB 1234 ' * 27 + 'END'
program = f"""BT /cour 7 Tf 0.15 Tc 0.55 Tw 92 Tz 2 Ts 1 0 0 1 25 360 Tm ({long}) Tj ET
BT /cour 18 Tf 2 Tc 4 Tw 85 Tz 3 Ts 1 0.21 0.34 1 36 238 Tm [(LEFT) -130 ( A B) 60 ( RIGHT)] TJ ET
BT /cour 18 Tf 1 Tc 3 Tw -90 Tz 0 Ts 1 0 0 1 590 160 Tm (MIRROR AB) Tj ET
BT /cour 18 Tf 1 Tc 3 Tw 100 Tz 0 Ts 0 1 -1 0 730 55 Tm (ROTATE) Tj ET
BT /cour 18 Tf 1 Tc 3 Tw 100 Tz 0 Ts 1 0.4 0.28 1 850 100 Tm (SKEW AB) Tj ET
"""
document.update_stream(page.get_contents()[0], program.encode('ascii'))
payload = document.tobytes(garbage=4, deflate=True, no_new_id=True)
with fitz.open(stream=payload, filetype='pdf') as check:
    assert [p.get_text().strip() for p in list(check)[:3]] == ['北京', '王明', '合同 2026-12-14']
if target.exists():
    assert target.read_bytes() == payload
else:
    with target.open('xb') as stream:
        stream.write(payload)
print(target.name, len(payload), hashlib.sha256(payload).hexdigest())

# Keep an unshared pair as a control. At garbage=4 the first two streams
# in the previous file share character codes but have different font maps.
document = fitz.open()
section('北京', '北京')
section('王明', '王明')
target = Path(sys.argv[1]) / 'pdf-core-mokrew-k087-private-subsets-20261214-b853.pdf'
payload = document.tobytes(garbage=1, deflate=True, no_new_id=True)
with fitz.open(stream=payload, filetype='pdf') as check:
    assert check[0].get_contents() != check[1].get_contents()
if target.exists():
    assert target.read_bytes() == payload
else:
    with target.open('xb') as stream:
        stream.write(payload)
print(target.name, len(payload), hashlib.sha256(payload).hexdigest())

# Keep a reversible Unicode entry for 海, but point the CID at .notdef.
document = fitz.open()
section('北京', '北京海')
ref = document[0].get_fonts()[0][0]
child = int(document.xref_get_key(ref, 'DescendantFonts')[1].strip('[]').split()[0])
program = document.extract_font(ref)[3]
subset_font = TTFont(io.BytesIO(program))
code = subset_font.getGlyphID(subset_font.getBestCmap()[ord('海')])
cidmap = b''.join((0 if i == code else i).to_bytes(2, 'big') for i in range(len(subset_font.getGlyphOrder())))
link = document.get_new_xref()
document.update_object(link, '<<>>')
document.update_stream(link, cidmap)
document.xref_set_key(child, 'CIDToGIDMap', f'{link} 0 R')
target = Path(sys.argv[1]) / 'pdf-core-mokrew-k086-missing-gid-20261214-f934.pdf'
payload = document.tobytes(garbage=1, deflate=True, no_new_id=True)
if target.exists():
    assert target.read_bytes() == payload
else:
    with target.open('xb') as stream:
        stream.write(payload)
print(target.name, len(payload), hashlib.sha256(payload).hexdigest())
