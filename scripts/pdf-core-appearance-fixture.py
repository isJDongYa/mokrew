"""K156. Plain PDF operators make state color and Courier advances independent oracles."""
from io import BytesIO
from pathlib import Path
import sys
import hashlib
import pikepdf as p

path = Path(sys.argv[1]) / 'pdf-core-mokrew-k156-appearance-states-20261214-29d1.pdf'
pdf = p.Pdf.new()
page = pdf.add_blank_page(page_size=(400,280))
D, A, N = p.Dictionary, p.Array, p.Name
font = pdf.make_indirect(D(Type=N.Font,Subtype=N.Type1,BaseFont=N.Courier,Encoding=N.WinAnsiEncoding,
                           FirstChar=32,LastChar=126,Widths=A([600]*95)))
dr = D(Font=D(Cour=font))
da = '/Cour 12 Tf 0 g'
colors = {'N':'0.75 0.875 1','R':'1 0.875 0.25','D':'1 0.625 0.5'}

def ap(w,h,paint):
    stream = pdf.make_stream(paint.encode('ascii'))
    stream.update(D(Type=N.XObject,Subtype=N.Form,BBox=A([0,0,w,h]),Resources=dr))
    return stream

def note(value,y,q,flags=0):
    profiles = D()
    for k,bg in colors.items():
        ops = f'q {bg} rg 0 0 224 64 re f 0 G 2 w 1 1 222 62 re S Q\n'
        profiles['/'+k] = ap(224,64,ops+f'/Tx BMC q BT {da} 2 50 Td ({value}) Tj ET Q EMC')
    return pdf.make_indirect(D(Type=N.Annot,Subtype=N.Widget,P=page.obj,F=4,FT=N.Tx,T=value,
                  Rect=A([24,y,248,y+64]),DA=da,Q=q,Ff=flags,V=value,AP=profiles,BS=D(W=2,S=N.S)))
right = note('Dispatch',194,2,4096)
center = note('Count',108,1)
untouched = note('Seal',22,0)
states = D()
for k,bg in {'N':'0 0.6 0','R':'0.9 0.6 0','D':'0.9 0 0'}.items():
    frame = 'q 0 G 2 w 1 1 38 38 re S Q'
    tick = f'q {bg} rg 5 5 30 30 re f Q'
    states['/'+k] = D(Off=ap(40,40,frame),Yes=ap(40,40,frame+' '+tick))
button = pdf.make_indirect(D(Type=N.Annot,Subtype=N.Widget,P=page.obj,T='Done',
     FT=N.Btn,V=N.Off,AS=N.Off,F=4,Rect=A([300,194,340,234]),AP=states))
page.Annots=A([right,center,untouched,button])
pdf.Root.AcroForm=pdf.make_indirect(D(Fields=page.Annots,DR=dr,DA=da,NeedAppearances=False))
buf=BytesIO()
pdf.save(buf,deterministic_id=True)
raw=buf.getvalue()
with p.open(BytesIO(raw),attempt_recovery=False) as opened:
    assert len(opened.pages)==1 and len(opened.pages[0].Annots)==4
with path.open('xb') as output:
    output.write(raw)
print(path.name,len(raw),hashlib.sha256(raw).hexdigest())
