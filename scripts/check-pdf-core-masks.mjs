import {test} from 'node:test';
import assert from 'node:assert/strict';
import {execFileSync} from 'node:child_process';
import {readFileSync,writeFileSync} from 'node:fs';
import {join} from 'node:path';
import {engine,out,sample,sha,save,read,compile,parse} from './pdf-core-runtime.mjs';

const {createPdf2DocumentSession:open,previewPdfDocumentAstCommand:stage}=await engine('editing/pdfDocumentSession');
const file='pdf-42-native-image-filters-and-stencils.pdf',shared='pdf-29-shared-image-and-soft-mask.pdf';
const python=process.env.MOKREW_PDF_VERIFY_PYTHON??'python3';
const images=ast=>read(ast,{scope:'objects',page:1,limit:100}).items.filter(i=>i.type==='image').map(i=>i.item);
test('PDF-K-133 retain native soft and hard masks and resolve color keys before replacing source colors',()=>{
  const report=[];
  for(const [name,kind] of [['Soft','RGB'],['Soft','RGBA'],['Explicit','JPEG'],['Explicit','RGBA'],['Key','RGB'],['Key','RGBA'],['MainScan','RGB']]){
    const source=name==='MainScan'?shared:file;
    const original=sample(source),s=open(source,original),a=s.ast();
    const all=images(a),index=all.findIndex(r=>r.name===name),target=all[index];
    const png=execFileSync(python,['-c',`from PIL import Image
import sys
kind=sys.argv[1]
im=Image.new("RGBA" if kind=="RGBA" else "RGB",(4,8),(0,0,255,128) if kind=="RGBA" else (0,0,255))
im.save(sys.stdout.buffer,format="JPEG" if kind=="JPEG" else "PNG")`,kind]);
    const command={operation:'replaceImageOccurrence',pageNumber:1,imageName:target.name,target:target.editTarget,
      mimeType:kind==='JPEG'?'image/jpeg':'image/png',fit:'preserve',dataBase64:png.toString('base64')};
    const preview=stage(a,command);
    assert.equal(s.ast(),a);
    const id=name+'-'+kind;
    const predicted=join(out,id+'-preview.pdf'),saved=join(out,id+'.pdf');
    writeFileSync(predicted,compile(preview));
    s.apply(command);
    const b=s.ast();
    assert.deepEqual(images(b).map(i=>i.transform),all.map(i=>i.transform));
    s.undo();assert.equal(s.ast(),a);
    s.redo();assert.equal(s.ast(),b);
    writeFileSync(saved,compile(b));
    s.close();
    const after=images(parse(readFileSync(saved)));
    assert.deepEqual(after.map(i=>i.transform),all.map(i=>i.transform));
    assert.equal(after[index].width,4);
    assert.equal(after[index].height,8);
    const verify=JSON.parse(execFileSync(python,['-c',`import json,sys,pikepdf,pymupdf
path,preview,saved,name,kind,alias=sys.argv[1:]
with pikepdf.open(path) as s,pikepdf.open(saved,attempt_recovery=False) as d:
 assert not d.check_pdf_syntax()
 old=s.pages[0].Resources.XObject['/'+name]
 new=d.pages[0].Resources.XObject['/'+alias]
 if name!='Key' and kind!='RGBA':
  key='/Mask' if name=='Explicit' else '/SMask'
  assert old[key].objgen==new[key].objgen and old[key].read_bytes()==new[key].read_bytes()
  alpha=list(new[key].read_bytes()[:12])
 else:
  alpha=list(new.SMask.read_bytes())
  assert len(alpha)==32
  base=[[0,128],[255,0]] if name=='Soft' else [[0,255],[255,0]] if name=='Key' else [[255,0,0,255],[0,255,0,0]]
  factor=128 if kind=='RGBA' else 255
  expected=[round(base[y//4][x*len(base[0])//4]*factor/255) for y in range(8) for x in range(4)]
  assert alpha==expected,(alpha,expected)
with pymupdf.open(path) as a,pymupdf.open(preview) as b,pymupdf.open(saved) as c:
 pix=lambda p:p.get_pixmap(alpha=False).samples
 assert len(a)==len(b)==len(c)
 assert all(pix(x)==pix(y) for x,y in zip(b,c))
 changes=[i+1 for i in range(len(c)) if pix(a[i])!=pix(c[i])]
 assert changes==[1],changes
print(json.dumps(dict(changed=changes,mask=alpha)))`,join(process.argv[2],source),predicted,saved,name,kind,after[index].name],{encoding:'utf8'}));
    report.push({source,original:sha(original),id,alias:after[index].name,verify,after:sha(readFileSync(saved))});
    save('masks',report);
  }
});
