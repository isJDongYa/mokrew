"""Independently open the produced form and rotated text documents."""
from pathlib import Path
import json,sys,os,hashlib
import pikepdf
out,ui=map(Path,sys.argv[1:3])
fixture=Path(os.environ['MOKREW_TEST1_DIR'])/'__echoink_document_fixtures__'/'pdf'
results=json.loads((out/'revisions.json').read_text())
digest=lambda b:hashlib.sha256(b).hexdigest()
def fields(path):
    with pikepdf.open(path,attempt_recovery=False) as f:
        form={str(m.T):m for m in f.Root.AcroForm.Fields}
        n,btn=form['Amount'],form['Approved']
        assert set(btn.AP.N.keys())=={'/Off','/Yes'}
        values=[str(v[0])for v,op in pikepdf.parse_content_stream(n.AP.N)if str(op)=='Tj']
        assert values==[str(n.V)] and str(n.DV)=='417'
        assert str(btn.V)==str(btn.AS) and str(btn.V) in btn.AP.N
        return dict(value=str(n.V),default=str(n.DV),paint=values,current=str(btn.V),state=str(btn.AS),
                    appearance={k:digest(s.read_raw_bytes()) for k,s in btn.AP.N.items()})
def operators(path,word):
    with pikepdf.open(path,attempt_recovery=False) as f:
        assert len(f.pages)==32
        rows=[(str(op),[str(v) for v in args]) for args,op in pikepdf.parse_content_stream(f.pages[0])]
        places=[i for i,r in enumerate(rows) if r==('Tj',[word])]
        assert len(places)==1
        i=places[0]
        assert rows[i-1]==('Tm',['1','0','0','1','-49','-4'])
        assert rows[i-3]==('rg',['1','1','1'])
        assert rows[i-5]==('re',['-62','-23','150','50'])
        assert rows[i-7]==('rg',['0.02','0.25','0.3'])
        assert next(v for k,v in reversed(rows[:i]) if k=='Tf')[1]=='17'
        data={'index':i,'frame':rows[i-9:i+4],'others':[digest(q.obj.Contents.read_raw_bytes()) for q in list(f.pages)[1:]]}
        rows[i]=('Tj',['<target>'])
        return data,rows
proof={}
for case in results['reports']:
    key=case['field']
    src=fixture/case['name']
    dest=ui/('sourceRevision-'+key)/'files'/case['name']
    assert digest(src.read_bytes())==case['original']
    assert digest(dest.read_bytes())==case['saved']
    if key=='rotate':
        original,control=operators(src,'ROTATED 27')
        after,modified=operators(dest,'ROTATED 327')
        assert original['others']==after['others'] and control==modified
        proof[key]=dict(original=original,after=after,count=len(control))
    else:
        before=fields(src)
        after=fields(dest)
        assert before['appearance']==after['appearance']
        assert (before['value'],before['state'])==('417','/Off')
        assert (after['value'],after['state'])==(('842','/Off') if key=='Amount' else ('417','/Yes'))
        proof[key]=dict(before=before,after=after)
        if key=='Amount':
            assert digest((out/'reset.pdf').read_bytes())==case['reset']
            restored=fields(out/'reset.pdf')
            assert restored==before
            proof[key]['reset']=restored
(out/'independent.json').write_text(json.dumps(dict(build=results['build'],proof=proof),indent=2))
print('Verified field values, defaults, original appearance bytes, reset and 32 pages of rotated text.')
