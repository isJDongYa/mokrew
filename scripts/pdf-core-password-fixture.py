"""Fictitious inherited password field next to a normal form field."""
import sys,hashlib
from pathlib import Path
from io import BytesIO
import pikepdf as p

doc=p.Pdf.new()
page=doc.add_blank_page(page_size=(320,180))
D,N,A=p.Dictionary,p.Name,p.Array
font=doc.make_indirect(D(Type=N.Font,Subtype=N.Type1,BaseFont=N.Helvetica))
parent=doc.make_indirect(D(FT=N.Tx,Ff=8192,T='account',V='PRIVATE_PARENT',DV='PRIVATE_DEFAULT'))
child=doc.make_indirect(D(Parent=parent,T='token',V='PRIVATE_CURRENT',RV='<body>PRIVATE_RICH</body>'))
widget=doc.make_indirect(D(Type=N.Annot,Subtype=N.Widget,Parent=child,P=page.obj,F=4,Rect=A([30,92,140,116]),
                          Contents='PRIVATE_NOTE'))
parent.Kids=A([child])
child.Kids=A([widget])
public=doc.make_indirect(D(Type=N.Annot,Subtype=N.Widget,P=page.obj,F=4,FT=N.Tx,Rect=A([168,92,300,116]),
                           T='route',V='verified',DV='pending'))
page.Annots=A([widget,public])
doc.Root.AcroForm=doc.make_indirect(D(Fields=A([parent,public]),DA='/Helv 12 Tf 0 g',DR=D(Font=D(Helv=font))))
buf=BytesIO()
doc.save(buf,deterministic_id=True)
raw=buf.getvalue()
with p.open(BytesIO(raw),attempt_recovery=False) as check:assert not check.check_pdf_syntax()
f=Path(sys.argv[1])/'pdf-core-mokrew-k028-password-widgets-20261214-c82a.pdf'
with f.open('xb') as h:h.write(raw)
print(f.name,len(raw),hashlib.sha256(raw).hexdigest())
