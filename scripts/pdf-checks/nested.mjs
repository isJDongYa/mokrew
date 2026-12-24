/*!
 * Mokrew
 * Copyright (c) 2026 Chen Jiandong
 * SPDX-License-Identifier: LicenseRef-Mokrew-1.0
 *
 * Licensed under the Mokrew License 1.0.
 * Free for personal, non-commercial use. Commercial use requires prior authorization.
 * Third-party materials retain their own terms.
 * https://github.com/isJDongYa/mokrew/blob/main/LICENSE
 */
import {test} from 'node:test';
import assert from 'node:assert/strict';
import {execFileSync} from 'node:child_process';
import {readFileSync,writeFileSync} from 'node:fs';
import {join} from 'node:path';
import { compile, engine, fixtures, out, parse, read, sample, save, sha, verifier } from './support/runtime.mjs';

const name='pdf-core-mokrew-k132-nested-shared-20261214-4b9f.pdf';
const {createPdf2DocumentSession:open,previewPdfDocumentAstCommand:stage}=await engine('editing/pdfDocumentSession');
const images=(a,opts={})=>read(a,{scope:'objects',lastPage:2,...opts}).items.filter(i=>i.type==='image');
const keys=a=>images(a).map(i=>i.item.resourceId.split(':').slice(1,3).join(' '));
const original=['7 0','7 0','8 0','7 0'];
const changed=['7 0','12 0','8 0','7 0'];
function verify(file,desktop=false){
  const obs=execFileSync(verifier,['-c',`
import json,sys,os,subprocess,pikepdf,pymupdf
from PIL import Image,ImageChops
src,path,desktop=sys.argv[1:]
subprocess.run([os.environ.get('MOKREW_TEST_QPDF', 'qpdf'),'--check',path],check=True,capture_output=True)
def pixels(page):
 p=page.get_pixmap(matrix=pymupdf.Matrix(2,2),alpha=False)
 return Image.frombytes("RGB",(p.width,p.height),p.samples)
a,b=pymupdf.open(src),pymupdf.open(path)
assert not b.is_repaired and len(a)==len(b)==2
diff=ImageChops.difference(pixels(a[0]),pixels(b[0]))
box=diff.getbbox()
assert box==(370,192,490,272),box
assert pixels(a[1]).tobytes()==pixels(b[1]).tobytes()
assert pixels(b[0]).getpixel((400,240))==((45,157,87) if desktop=='true' else (0,0,255))
with pikepdf.open(src) as before, pikepdf.open(path,attempt_recovery=False) as after:
 assert not after.check_pdf_syntax()
 for key in (7,8,9,10):
  assert before.get_object(key,0).read_raw_bytes()==after.get_object(key,0).read_raw_bytes()
 raw=before.get_object(7,0).read_raw_bytes()
 assert sum(o.read_raw_bytes()==raw for o in after.objects if isinstance(o,pikepdf.Stream))==1
 resources=after.pages[0].Resources.XObject
 assert resources.Outer.objgen==resources.MokrewForm1.objgen==(9,0)
 isolated=resources.MokrewForm2.Resources.XObject.MokrewForm1
 local=isolated.Resources.XObject
 assert local.I.objgen==(7,0) and local.MokrewImage1.objgen==(8,0)
 assert local.MokrewImage2.objgen==(12,0)
 print(json.dumps(dict(diff=box,pages=len(a),originalCopies=1,instances=[i['xref'] for p in b for i in p.get_image_info(xrefs=True)])))
`,join(fixtures,name),file,String(desktop)],{encoding:'utf8'});
  return {...JSON.parse(obs),sha:sha(readFileSync(file))};
}
test('PDF-K-005/064/065/131/132/133 a clipped, twice-nested image in two forms isolates only its second occurrence',()=>{
  const data=sample(name);
  const s=open(name,data);
  const a=s.ast();
  const before=images(a);
  assert.deepEqual(keys(a),original);
  assert.equal(new Set(before.map(v=>v.occurrenceId)).size,4);
  assert.deepEqual(before.map(v=>v.rect),[[25,104,85,144],[185,104,245,144],[10,10,30,30],[25,104,85,144]]);
  assert.equal(images(a,{rect:[245.1,120,248,122]}).length,0);
  const path=before[1].item.formPath;
  assert.deepEqual(path.calls.map(c=>[c.streamObjectNumber,c.formObjectNumber,c.operatorIndex]),[[5,9,6],[9,10,2]]);
  assert.equal(path.leaf.imageObjectNumber,7);
  const target=before[1].item.replacementTarget;
  assert.ok(target.nodeId && target.documentId);
  assert.ok(!JSON.stringify(read(a,{scope:'objects'},{readOnly:true})).includes('replacementTarget'));
  const png=execFileSync(verifier,['-c','from PIL import Image; import sys;Image.new("RGB",(18,9),(0,0,255)).save(sys.stdout.buffer,format="PNG")']);
  const edit={operation:'replaceImageOccurrence',pageNumber:1,imageName:'I',target,
    mimeType:'image/png',dataBase64:png.toString('base64')};
  for(const poison of [
    t=>t.nested.calls[1].operatorIndex++,t=>t.nested.leaf.imageObjectNumber++,
    t=>t.nested.calls[0].formName='MokrewForm1',t=>t.revision++,t=>t.documentId='wrong'
  ]){
    const fake=structuredClone(edit);
    poison(fake.target);
    assert.throws(()=>s.apply(fake));
    assert.equal(s.ast(),a);
  }
  for(const fit of ['preserve','contain','cover']){
    const candidate=stage(a,{...edit,fit});
    assert.deepEqual(keys(candidate),changed);
    assert.equal(s.ast(),a);
  }
  const preview=stage(a,edit);
  s.apply(edit);
  const b=s.ast();
  assert.deepEqual(keys(b),changed);
  assert.deepEqual(compile(preview),compile(b));
  assert.throws(()=>s.apply(edit),/stale/);
  s.undo();
  assert.equal(s.ast(),a);
  assert.deepEqual(keys(a),original);
  assert.deepEqual(compile(a),data);
  s.redo();
  assert.equal(s.ast(),b);
  const filename=join(out,'nested.pdf');
  writeFileSync(filename,compile(s.ast()));
  s.close();
  const saved=readFileSync(filename);
  assert.deepEqual(saved.subarray(0,data.length),data);
  assert.deepEqual(keys(parse(saved)),changed);
  const obs=verify(filename);
  save('nested',{source:name,sourceSha:sha(data),path,original,changed,obs,
    ...(process.env.MOKREW_NESTED_DESKTOP?{desktop:verify(process.env.MOKREW_NESTED_DESKTOP,true)}:{})});
});

test('PDF-K-005/006/131/132/133 explicit definition scope checks all instances before changing the native image object',()=>{
  const png=execFileSync(verifier,['-c','from PIL import Image; import sys;Image.new("RGB",(8,36),(0,0,255)).save(sys.stdout.buffer,format="PNG")']);
  const results=[];
  for(const filename of ['pdf-57-canal-shared-image-occurrences.pdf',name]){
    const input=sample(filename);
    const session=open(filename,input);
    const a=session.ast(),items=images(a);
    const uses=items.filter(i=>i.item.definition?.objectNumber===7);
    assert.equal(uses.length,3);
    const approved=uses.map(i=>i.item.instanceKey);
    const edit={operation:'replaceImageDefinition',documentId:a.documentId,revision:a.revision,
      ...uses[0].item.definition,expectedInstances:approved,mimeType:'image/png',dataBase64:png.toString('base64')};
    for(const update of [{expectedInstances:approved.slice(1)},{expectedInstances:[...approved,approved[1]]},
      {expectedInstances:['bad',...approved.slice(1)]},{dataBase64:'AAAA'},{documentId:'wrong'},{revision:a.revision+1}]){
      assert.throws(()=>session.apply({...edit,...update}));
      assert.equal(session.ast(),a);
      assert.deepEqual(compile(session.ast()),input);
    }
    const predicted=stage(a,edit);
    assert.equal(session.ast(),a);
    session.apply(edit);
    const modified=session.ast();
    assert.deepEqual(read(modified,{scope:'compilation'}).objects.map(i=>i.key),['7 0']);
    assert.deepEqual(compile(predicted),compile(modified));
    const observed=images(modified);
    assert.deepEqual(observed.map(i=>i.item.instanceKey),items.map(i=>i.item.instanceKey));
    for (const [index,v] of observed.entries()) {
      if(approved.includes(v.item.instanceKey)) assert.deepEqual([v.item.width,v.item.height],[8,36]);
      else assert.equal(v.item.width,items[index].item.width);
    }
    session.undo();
    assert.equal(session.ast(),a);
    session.redo();
    assert.equal(session.ast(),modified);
    const file=join(out,'definition-'+filename);
    writeFileSync(file,compile(modified));
    session.close();
    const reopened=parse(readFileSync(file));
    assert.deepEqual(images(reopened).filter(v=>v.item.width===8).map(i=>i.item.instanceKey),approved);
    const rects=uses.map(v=>[v.page,v.rect]);
    execFileSync(verifier,['-c',`
import json,sys,pymupdf
from PIL import Image,ImageChops,ImageDraw
a,b=[pymupdf.open(x) for x in sys.argv[1:3]]
assert not b.is_repaired
def pixels(p):
 pix=p.get_pixmap(matrix=pymupdf.Matrix(2,2),alpha=False)
 return Image.frombytes("RGB",(pix.width,pix.height),pix.samples)
for n,(p,q) in enumerate(zip(a,b),1):
 actual=pixels(q)
 diff=ImageChops.difference(pixels(p),actual)
 for idx,r in json.loads(sys.argv[3]):
  if idx!=n:continue
  box=pymupdf.Rect(r)*p.transformation_matrix
  x0,y0,x1,y1=[round(v*2) for v in box]
  assert actual.getpixel(((x0+x1)//2,(y0+y1)//2))==(0,0,255)
  ImageDraw.Draw(diff).rectangle((x0,y0,x1-1,y1-1),fill="black")
 assert not diff.getbbox(),diff.getbbox()
`,join(fixtures,filename),file,JSON.stringify(rects)]);
    results.push({filename,source:sha(input),approved,rects,output:sha(readFileSync(file))});
  }
  save('definition',results);
});

test('PDF-K-006/035/133 portrait replacement, abandoned previews and bad bytes keep the prior AST',()=>{
  const filename='pdf-57-canal-shared-image-occurrences.pdf';
  const data=sample(filename);
  const png=execFileSync(verifier,['-c','from PIL import Image; import sys;Image.new("RGB",(10,30),(0,0,255)).save(sys.stdout.buffer,format="PNG")']);
  const results=[];
  for(const fit of ['preserve','contain','cover']){
    const s=open(filename,data);
    const a=s.ast(),target=images(a)[1].item;
    const edit={operation:'replaceImageOccurrence',pageNumber:1,imageName:target.name,target:target.editTarget,fit,
      mimeType:'image/png',dataBase64:png.toString('base64')};
    const predicted=stage(a,edit);
    assert.equal(s.ast(),a);
    assert.equal(sha(compile(a)),sha(data));
    assert.throws(()=>s.apply({...edit,dataBase64:png.subarray(0,16).toString('base64')}));
    assert.equal(s.ast(),a);
    s.apply(edit);
    const b=s.ast();
    s.undo();
    assert.equal(s.ast(),a);
    s.redo();
    assert.equal(s.ast(),b);
    const saved=join(out,'portrait-'+fit+'.pdf');
    const preview=join(out,'candidate-'+fit+'.pdf');
    writeFileSync(saved,compile(b));
    writeFileSync(preview,compile(predicted));
    s.close();
    const reopened=parse(readFileSync(saved));
    assert.equal(images(reopened)[1].item.height,30);
    const box=JSON.parse(execFileSync(verifier,['-c',`
import sys,json,pymupdf
from PIL import Image, ImageChops
a,b,c=[pymupdf.open(path) for path in sys.argv[1:4]]
def pix(p):
 x=p.get_pixmap(matrix=pymupdf.Matrix(2,2),alpha=False)
 return Image.frombytes("RGB",(x.width,x.height),x.samples)
assert all(pix(x).tobytes()==pix(y).tobytes() for x,y in zip(b,c))
assert pix(a[1]).tobytes()==pix(b[1]).tobytes()
im=pix(b[0]);bbox=ImageChops.difference(pix(a[0]),im).getbbox()
assert bbox==(500,260,700,380),bbox
assert im.getpixel((600,320))==(0,0,255)
assert im.getpixel((520,320))==((255,255,255) if sys.argv[4]=='contain' else (0,0,255))
print(json.dumps(bbox))
`,join(fixtures,filename),saved,preview,fit],{encoding:'utf8'}));
    results.push({fit,box,sha:sha(readFileSync(saved)),candidate:sha(readFileSync(preview))});
  }
  save('portrait',{filename,results});
});
