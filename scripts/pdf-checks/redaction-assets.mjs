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
import { fixtures, out, parse, read, sample, save, setup, sha, verifier } from './support/runtime.mjs';
import test from 'node:test';
import assert from 'node:assert/strict';
import { readFileSync, writeFileSync, copyFileSync } from 'node:fs';
import { execFileSync } from 'node:child_process';
import { join } from 'node:path';

const ligature='pdf-ui-ligature-native-hit-20261210.pdf';
const alternate='arlington-alternate-image-selection/pdf20-alternate-image-selection.pdf';
const printing='pdf-core-mokrew-k196-alternate-thumb-20261214-b637.pdf';
const independent=(file,script)=>JSON.parse(execFileSync(verifier,['-c',
  'import pikepdf as pk,pymupdf as mu,sys,json\npdf=pk.open(sys.argv[1],attempt_recovery=False)\nassert not pdf.check_pdf_syntax()\n'+script,file],{encoding:'utf8'}));
async function redaction(ctx,name,dest,marks,expectShared=false,style={}) {
  const bytes=sample(name),path=join(ctx.project,'input.pdf');
  copyFileSync(join(fixtures,name),path);
  const {id}=await ctx.send('document.open',{path,editor:true});
  await ctx.send('document.mode',{id,edit:true});
  const preview=async(view,markIds)=>(await ctx.send('document.preview',{id,view,markIds})).content;
  const ids=async()=>(await preview('text-redaction-options')).marks.map(item=>item.id);
  const status=()=>ctx.send('document.status',{id});
  for (const [i,[x,y,width,height]] of marks.entries()) {
    const edit={operation:'addRedactAnnotation',pageNumber:1,x,y,width,height,text:'test area',...style};
    await ctx.send('document.pdfEdit',{id,revision:(await status()).revision,edit});
    if(i===0){
      await ctx.send('document.command',{id,direction:'undo'});
      assert.equal((await ids()).length,0);
      await ctx.send('document.command',{id,direction:'redo'});
      assert.equal((await ids()).length,1);
      if(expectShared) await assert.rejects(preview('redaction-plan',await ids()),/shared|alias/);
    }
  }
  const chosen=await ids(),before=await status();
  const plan=await preview('redaction-plan',chosen);
  assert.equal(plan.stage,'planned');
  const {base64,...report}=await preview('content-redacted-copy',chosen);
  assert.equal(report.stage,'compiled-and-reopened');
  assert.deepEqual(report.coverage,plan.coverage);
  assert.deepEqual(await status(),before);
  assert.deepEqual(readFileSync(path),bytes);
  const file=join(out,dest+'.pdf');
  writeFileSync(file,Buffer.from(base64,'base64'),{flag:'wx'});
  const reopened=readFileSync(file);
  assert.equal(sha(reopened),report.digest);
  const ast=parse(reopened);
  assert.equal(ast.model.xref.revisions.length,1);
  assert.deepEqual(ast.model.objectReferences.unresolved,[]);
  const copy=join(ctx.project,'delivered.pdf');
  copyFileSync(file,copy);
  const other=await ctx.send('document.open',{path:copy,editor:true});
  const verify=async checks=>(await ctx.send('document.preview',{id:other.id,view:'redacted-copy-verification',digest:report.digest,checks})).content;
  assert.equal((await verify(report.checks)).contentMatches,true);
  assert.equal((await verify(report.checks.map(row=>({...row,images:'tampered'})))).contentMatches,false);
  return {name,source:sha(bytes),marks,report,file,ast};
}

test('PDF-K-085/194 a partial position in a ligature removes the source code as one unit',()=>setup(async ctx=>{
  const source=read(parse(sample(ligature)),{scope:'text'}).items;
  const fi=source[1];
  assert.equal(fi.text,'fi');
  assert.equal(fi.reason,'ligature');
  assert.deepEqual(fi.glyphs.map(g=>[g.start,g.end,g.byteStart,g.byteEnd]),[[0,2,0,1]]);
  const {ast,...evidence}=await redaction(ctx,ligature,'ligature',[[40,112,32,61]]);
  const actual=read(ast,{scope:'text'}).items;
  const positions=items=>items.map(i=>[i.text,i.x,i.y]);
  assert.deepEqual(positions(actual),positions([source[0],source[2]]));
  const witness=independent(evidence.file,`
p=pdf.pages[0]
assert all(b'\\x80' not in bytes(v) for a,op in pk.parse_content_stream(p) if str(op)=='Tj' for v in a)
assert b'\\x80' not in b''.join(s.read_bytes() for s in p.Contents)
doc=mu.open(sys.argv[1])
lines=doc[0].get_text().strip().splitlines()
assert lines==['Native single-glyph ligature','Ordinary caption'], lines
print(json.dumps(lines))`);
  save('ligature',{...evidence,witness,positions:positions(actual)});
}));

test('PDF-K-196 screen, print, mask and thumbnail bytes are checked separately after reopening the actual copy',()=>setup(async ctx=>{
  const {ast,...evidence}=await redaction(ctx,printing,'alternate',[[20,20,80,80]]);
  const {images,imageMasks,alternateImages,removedThumbnails}=evidence.report;
  assert.deepEqual([images,imageMasks,alternateImages,removedThumbnails],[1,1,1,1]);
  const witness=independent(evidence.file,`
p=pdf.pages[0]
assert '/Thumb' not in p.obj
base=p.Resources.XObject.Screen
other=base.Alternates[0].Image
assert base.Alternates[0].DefaultForPrinting
result=[]
for item,rgb in [(base,[198,56,42]),(other,[40,48,203]),(other.SMask,[170])]:
 w,h=item.Width,item.Height
 assert item.read_bytes()==(bytes(len(rgb)*w//2)+bytes(rgb)*(w//2))*h
 result.append([w,h,w*h//2,rgb])
assert pdf.pages[1].Thumb.read_bytes()==bytes([51,179,204])*15
assert len([o for o in pdf.objects if isinstance(o,pk.Stream) and o.get('/Subtype')=='/Image'])==4
for o in pdf.objects:
 if isinstance(o,pk.Stream): assert bytes([235,70,103])*15 not in o.read_bytes()
doc=mu.open(sys.argv[1])
for x in (base.objgen[0],other.objgen[0],other.SMask.objgen[0]):
 pix=mu.Pixmap(doc,x)
 assert all(v==0 for v in pix.pixel(1,1)) and all(v>0 for v in pix.pixel(pix.width-2,1))
print(json.dumps(result))`);
  save('alternate',{...evidence,witness});
}));

test('PDF-K-196 shared print alternatives require coverage of every parent placement',()=>setup(async ctx=>{
  const {ast,...evidence}=await redaction(ctx,alternate,'shared-print',[12,74,136,198].map(x=>[x,12,26,58]),true);
  assert.equal(evidence.report.alternateImages,4);
  const witness=independent(evidence.file,`
seen=set()
for b in pdf.pages[0].Resources.XObject.values():
 for im in [b]+[alt.Image for alt in b.Alternates]:
  seen.add(im.objgen[0])
  data,w,h=im.read_bytes(),im.Width,im.Height
  assert w%2==0 and len(data)==w*h*3
  for row in range(h):
   assert data[3*w*row:3*w*row+3*w//2]==bytes(3*w//2)
   assert any(data[3*w*row+3*w//2:3*w*(row+1)])
assert len(seen)==8
print(json.dumps(sorted(seen)))`);
  save('shared-print',{...evidence,witness});
}));

const privateDoc='pdf-core-mokrew-k195-198-duplicated-private-20261214-8e32.pdf';
test('PDF-K-195 duplicate visible, nonpainting, closed-layer text and ActualText are removed together',()=>setup(async ctx=>{
  const {ast,...evidence}=await redaction(ctx,privateDoc,'duplicates',[[53,221,165,31]]);
  const witness=independent(evidence.file,`
p=pdf.pages[0]
alltext=[str(a[0]) for a,op in pk.parse_content_stream(p) if str(op)=='Tj']
assert alltext==['PUBLIC-195','KEEP-HIDDEN-195'],alltext
payload=b''.join(o.read_bytes() for o in pdf.objects if isinstance(o,pk.Stream))
assert b'DUPLICATE-195' not in payload and b'ALIAS-195' not in payload
assert str(pdf.Root.AcroForm.Fields[0].DV)=='DEFAULT-198'
assert str(p.Annots[0].Contents)=='NOTE-198'
print(json.dumps(alltext))`);
  const original=independent(join(fixtures,privateDoc),`
values=[str(a[0]) for a,op in pk.parse_content_stream(pdf.pages[0]) if str(op)=='Tj']
assert values.count('DUPLICATE-195')==3
assert b'ALIAS-195' in pdf.pages[0].Contents.read_bytes()
print(json.dumps(values))`);
  const {glyphHits,invisibleGlyphHits}=evidence.report.coverage[0];
  assert.deepEqual([glyphHits,invisibleGlyphHits],[2*'DUPLICATE-195'.length,'DUPLICATE-195'.length]);
  save('duplicates',{...evidence,original,witness});
}));

for(const repeat of [false,true])test('PDF-U13-015 the redacted copy contains a new caption-only image, repeat='+repeat,()=>setup(async ctx=>{
  const name=repeat?'repeat-caption':'single-caption';
  const style={fillColor:[34/255,68/255,102/255],overlayText:'REVIEW',repeatOverlayText:repeat,
    defaultAppearance:'/Helv 12 Tf 1 g',justification:1};
  const {ast,...result}=await redaction(ctx,privateDoc,name,[[53,221,165,31]],false,style);
  const witness=independent(result.file,`
page=pdf.pages[0]
text=[str(a[0]) for a,op in pk.parse_content_stream(page) if str(op)=='Tj']
assert text==['PUBLIC-195','KEEP-HIDDEN-195'],text
assert not any(an.get('/Subtype')=='/Redact' for an in page.Annots)
payload=b''.join(o.read_bytes() for o in pdf.objects if isinstance(o,pk.Stream))
for forbidden in [b'DUPLICATE-195',b'ALIAS-195',b'REVIEW']:
 assert forbidden not in payload
label,=[v for k,v in page.Resources.XObject.items() if k.startswith('/RedactionCaption')]
assert (label.Width,label.Height)==(330,62)
import numpy as np
from PIL import Image
pixels=np.frombuffer(label.read_bytes(),dtype='uint8').reshape((62,330,3))
assert (pixels[:,:,:]==[34,68,102]).all(axis=-1).mean()>.5
letters=(pixels.min(axis=-1)>160)
assert letters.any()
if ${repeat?1:0}:assert letters[:,:80].any() and letters[:,240:].any()
else:assert not letters[:,:80].any() and not letters[:,240:].any()
document=mu.open(sys.argv[1])
p=document[0]
rect=mu.Rect(53,221,218,252)*p.transformation_matrix
pix=p.get_pixmap(dpi=144,clip=rect)
rendered=np.frombuffer(pix.samples,dtype='uint8').reshape((pix.height,pix.width,3))
error=float(np.abs(pixels.astype('int16')-rendered).mean())
assert error<1,error
print(json.dumps(dict(text=text,ink=int(letters.sum()),error=error)))
`);
  save(name,{...result,witness});
}));
