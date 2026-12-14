"""Generate four independent reading-order witnesses with explicit MCID ownership."""
from pathlib import Path
import io
import hashlib
import sys
from pikepdf import Pdf, Dictionary as D, Array as A, Name as N, String as S

directory=Path(sys.argv[1])
dest=directory/'pdf-core-mokrew-k106-reading-order-20261214-1c86.pdf'
doc=Pdf.new()
font=doc.make_indirect(D(Type=N.Font,Subtype=N.Type1,BaseFont=N.Courier,Encoding=N.WinAnsiEncoding))
with Pdf.open(directory/'pdf-core-mokrew-k087-private-subsets-20261214-b853.pdf') as native:
    vertical=doc.copy_foreign(native.pages[1].Resources.Font.LocalCN)
vertical.Encoding=N('/Identity-V')
vertical.DescendantFonts[0].DW2=A([880,-1000])
pages=[]
def draw(text,x,y,size=13):
    return f'BT /F {size} Tf {x} {y} Td ({text}) Tj ET\n'
def page(program):
    p=doc.add_blank_page(page_size=(640,730))
    p.Resources=D(Font=D(F=font,V=vertical))
    p.Contents=doc.make_stream(program.encode('ascii'))
    pages.append(p.obj)
    return p.obj

main=draw('ANNUAL SERVICE REPORT FOR ALL DIVISIONS',34,680,21)
for i in range(3):
    y=615-26*i
    main+=draw('Left '+str(i+1),34,y)+draw('Right '+str(i+1),283,y)+draw('Note '+str(i+1),493,y,10)
main+='BT /V 18 Tf 607 558 Td <00020001> Tj ET\n'
main+=draw('[1] Audited amounts',34,43,9)
page(main)
page(draw('PAYMENT',45,629,20)+draw('DRAFT',54,629,18)+draw('Unit',45,550)+draw('32.00',250,550)+draw('7',470,550)
     +draw('Alpha',45,400)+draw('Beta',45,376))
def mark(num,text,y,actual=''):
    span=' /ActualText ('+actual+')' if actual else ''
    return f'/P << /MCID {num}{span} >> BDC '+draw(text,36,y)+'EMC\n'
good=page(mark(1,'INK',640,'Net fee')+'/Artifact BMC '+draw('STAMP',32,680)+'EMC\n'+mark(0,'INVOICE',580))
bad=page(mark(0,'TOP',650)+mark(0,'TWIN',620)+mark(1,'BOTTOM',450)+mark(3,'ORPHAN',132))
good.StructParents=0
bad.StructParents=1
root=doc.make_indirect(D(Type=N.StructTreeRoot))
def element(p,mcid,alt=None):
    obj=D(Type=N.StructElem,S=N.P,P=root,Pg=p,K=mcid)
    if alt:
        obj.Alt=S(alt)
    return doc.make_indirect(obj)
a,b=element(good,0),element(good,1,'Fee in CNY')
c,d,e,f=element(bad,0),element(bad,1),element(bad,0),element(bad,2)
root.K=A([a,b,d,c,e,f])
root.ParentTree=doc.make_indirect(D(Nums=A([0,A([a,b]),1,A([c,c,f,None])])))
root.ParentTreeNextKey=2
doc.Root.StructTreeRoot=root
doc.Root.MarkInfo=D(Marked=True)
buffer=io.BytesIO()
doc.save(buffer,deterministic_id=True,compress_streams=True)
data=buffer.getvalue()
if dest.exists():
    assert dest.read_bytes()==data
else:
    with dest.open('xb') as file:
        file.write(data)
print(dest.name,len(data),hashlib.sha256(data).hexdigest())
