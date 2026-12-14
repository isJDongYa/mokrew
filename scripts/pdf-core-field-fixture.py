"""Create only the missing shared CID field fixture, with no system font dependency."""
from io import BytesIO
from pathlib import Path
import hashlib
import sys

import pikepdf as p
import pymupdf
from fontTools import subset
from fontTools.ttLib import TTFont

name = 'pdf-core-mokrew-k155-cid-widgets-20261214-8caf.pdf'
path = Path(sys.argv[1]) / name
font = TTFont(BytesIO(pymupdf.Font(fontname='china-s').buffer))
selection = subset.Subsetter()
selection.populate(text='汉京中e\u0301')
selection.subset(font)
buf = BytesIO()
font.save(buf)
base = pymupdf.open()
base.new_page(width=288, height=180).insert_font(fontname='City', fontbuffer=buf.getvalue())
base.new_page(width=288, height=180)
doc = p.Pdf.open(BytesIO(base.tobytes(deflate=True)))
D, A, N = p.Dictionary, p.Array, p.Name
resources = doc.pages[0].Resources
raw_glyph = font.getGlyphID(font.getBestCmap()[ord('京')])
parent = doc.make_indirect(D(T='contact', FT=N.Tx, Ff=2, MaxLen=3, DA='/City 15 Tf 0 g'))
child = doc.make_indirect(D(Parent=parent, T='city', V='京', DV='汉', Kids=A()))
parent.Kids = A([child])
doc.Root.AcroForm = D(Fields=A([parent]), DR=resources, DA='/City 15 Tf 0 g', NeedAppearances=False)
for i, page in enumerate(doc.pages):
    x = 24 + i*30
    appearance = doc.make_stream(f'BT /City 15 Tf 0 g 2 11 Td <{raw_glyph:04x}> Tj ET'.encode())
    appearance.Type, appearance.Subtype = N.XObject, N.Form
    appearance.Resources = resources
    appearance.BBox = A([0, 0, 145, 28])
    widget = doc.make_indirect(D(Type=N.Annot, Subtype=N.Widget, F=4, Rect=A([x, 80, x+145, 108]),
                                 P=page.obj, Parent=child, AP=D(N=appearance)))
    child.Kids.append(widget)
    page.Annots = A([widget])
    page.Contents = doc.make_stream(b'0.5 w 20 76 222 36 re S')
result = BytesIO()
doc.save(result)
raw = result.getvalue()
with p.Pdf.open(BytesIO(raw), attempt_recovery=False) as verify:
    assert not verify.check_pdf_syntax() and len(verify.pages) == 2
with pymupdf.open(stream=raw,filetype='pdf') as actual:
    assert [list(page.widgets())[0].field_value for page in actual] == ['京', '京']
with path.open('xb') as output:
    output.write(raw)
print(path.name, len(raw), hashlib.sha256(raw).hexdigest())
