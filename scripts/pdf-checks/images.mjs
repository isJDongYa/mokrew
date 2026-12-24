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
import { canvas as rasterCanvas } from './support/raster.mjs';
import { installed } from '../document-check.mjs';
import { compile, engine, out, parse, read, sample, save, setup, sha, verifier } from './support/runtime.mjs';
import test from 'node:test';
import assert from 'node:assert/strict';
import { execFileSync } from 'node:child_process';
import { mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';

const shared='pdf-57-canal-shared-image-occurrences.pdf';
const nested='pdf-core-mokrew-k132-nested-shared-20261214-4b9f.pdf';
const rotated='pdf-47-viewport-physical-scale.pdf';
const python=(source,...args)=>execFileSync(verifier,['-c',source,...args],{encoding:'utf8'}).trim();
const captured=[];
async function extract({send,runtime},input,filename) {
  let r=await send('tool.invoke',{name:'document_render',input});
  if(r.detailResource) r=JSON.parse(runtime.resources.bytes(r.detailResource));
  if(!r.ok) throw new Error(r.text);
  const {pdfImage:meta}=JSON.parse(r.text);
  const bytes=runtime.resources.bytes(r.resources[0]);
  assert.equal(sha(bytes),meta.sha256);
  assert.equal(meta.bytes,bytes.length);
  assert.equal(meta.mode,input.imageMode);
  if(meta.mimeType==='image/png') {
    assert.equal(bytes.readUInt32BE(16),meta.width);
    assert.equal(bytes.readUInt32BE(20),meta.height);
  }
  if(filename) {
    writeFileSync(join(out,filename),bytes);
    captured.push({filename,...meta});
  }
  return meta;
}

test('PDF-K-139/134 two non-destructive clips, native source and per-occurrence output',()=>setup(async ctx=>{
  let {id,path}=await ctx.open(shared);
  const list=async()=>ctx.query(id,'objects',{page:1});
  const initial=await list();
  const resource=initial.items[0].item.resourceId;
  const currentLink=async()=>(await ctx.send('document.preview',{id,page:1})).content.pages[0].images[0].imageUrl.replace(/^echo-resource:/,'');
  const oldLink=await currentLink();
  assert.match(oldLink,/^pdf-revision:/);
  const load=resource=>ctx.send('document.resource',{id,resource});
  const asset=await load(oldLink);
  const saved=(await ctx.tool('document_read',{path,pdf:{scope:'objects',page:1}})).content;
  const fromPath=await extract(ctx,{path,snapshot:saved.snapshot,imageMode:'placement',page:1,dpi:72,
    resource:saved.items[0].item.resourceId,occurrenceId:saved.items[0].item.occurrenceId});
  assert.equal(fromPath.width,100);
  const render=(q,imageMode,options={},name)=>extract(ctx,{id,snapshot:q.snapshot,resource,imageMode,...options},name);
  const before=await render(initial,'encoded',{},'shared.bin');
  assert.equal(before.includesPlacement,false);
  assert.equal(before.sha256,python(`import sys,pikepdf,hashlib
with pikepdf.open(sys.argv[1]) as p:print(hashlib.sha256(p.get_object(7,0).read_raw_bytes()).hexdigest())`,path));
  const decoded=await render(initial,'decoded',{},'decoded.png');
  assert.deepEqual([decoded.width,decoded.height],[100,60]);
  assert.equal(decoded.encodedSha256,before.sha256);
  const instance=(q,i,name)=>render(q,'placement',{occurrenceId:q.items[i].item.occurrenceId,dpi:72},name);
  const first=await instance(initial,0,'full.png');
  assert.deepEqual([first.width,first.height],[100,60]);
  const crop=async(index,left,right)=>{
    const q=await list();
    const args={id,revision:(await ctx.send('document.status',{id})).revision,edit:{operation:'setImageCrop',
      pageNumber:1,imageName:q.items[index].item.name,target:q.items[index].item.editTarget,left,right,top:0,bottom:0}};
    if(index)await ctx.tool('document_edit',args);
    else await ctx.send('document.pdfEdit',args);
  };
  await crop(0,0,.5);
  await assert.rejects(load(oldLink),/过期/);
  const movedLink=await currentLink();
  assert.notEqual(oldLink,movedLink);
  assert.deepEqual(await load(movedLink),asset);
  await assert.rejects(render(initial,'encoded'),/快照/);
  await crop(1,.5,0);
  const cut=await list();
  assert.deepEqual(cut.items.map(i=>i.rect),[[50,180,100,240],[300,180,350,240]]);
  const left=await instance(cut,0,'left.png'),right=await instance(cut,1,'right.png');
  assert.notEqual(left.sha256,right.sha256);
  for (const meta of [left,right]) {
    assert.equal(meta.encodedSha256,before.sha256);
    assert.ok(meta.includesPlacement&&meta.includesPageContent&&meta.clipCount>0);
    assert.deepEqual([meta.width,meta.height],[50,60]);
  }
  await assert.rejects(render(cut,'placement',{occurrenceId:cut.items[0].item.occurrenceId+'-forged'}));
  await assert.rejects(render(cut,'encoded',{resource:resource.replace(':7:',':5:')}));
  await assert.rejects(render(cut,'encoded',{page:2}),/页面/);
  await assert.rejects(render(cut,'decoded',{dpi:100}),/分辨率/);
  await assert.rejects(extract(ctx,{id,resource,imageMode:'encoded'}),/快照/);
  for(const [direction,width] of [['undo',100],['redo',50]]){
    await ctx.send('document.command',{id,direction});
    assert.equal((await instance(await list(),1)).width,width);
  }
  assert.deepEqual(readFileSync(path),sample(shared));
  await ctx.send('document.save',{id});
  await ctx.send('document.discard',{id});
  writeFileSync(join(out,'two-clips.pdf'),readFileSync(path));
  id=(await ctx.send('document.open',{path,editor:true})).id;
  const resumed=await list();
  await assert.rejects(load(oldLink),/过期/);
  await assert.rejects(extract(ctx,{path,snapshot:saved.snapshot,resource,imageMode:'encoded'}),/快照/);
  assert.equal((await instance(resumed,0)).sha256,left.sha256);
  assert.equal((await instance(resumed,1)).sha256,right.sha256);
  assert.equal((await render(resumed,'encoded')).sha256,before.sha256);
  assert.equal((await render(resumed,'decoded')).sha256,decoded.sha256);
  const remote=await ctx.query(id,'objects',{page:2});
  assert.equal((await render(remote,'encoded',{page:2,resource:remote.items[0].item.resourceId})).sha256,before.sha256);
  python(`from PIL import Image
from pathlib import Path
import sys,pymupdf as fitz
d=Path(sys.argv[1])
f=Image.open(d/'full.png').convert('RGB')
p=fitz.open(d/'two-clips.pdf')
for x,name in [(0,'left'),(50,'right')]:
 i=Image.open(d/(name+'.png')).convert('RGB')
 assert i.tobytes()==f.crop((x,0,x+50,60)).tobytes()
 t=p[0].get_pixmap(clip=fitz.Rect(50+x*5,p[0].rect.height-240,100+x*5,p[0].rect.height-180))
 assert t.width==50 and t.height==60
 assert t.pixel(20,30)==i.getpixel((20,30))`,out);
  save('shared-exports',captured);
}));

test('PDF-K-139/206 nested instance and transparent, rotated page tiles',()=>setup(async ctx=>{
  const {id}=await ctx.open(nested);
  const {snapshot,items}=await ctx.query(id,'objects',{page:1});
  const {occurrenceId,resourceId:resource}=items[0].item;
  const meta=await extract(ctx,{id,snapshot,resource,occurrenceId,imageMode:'placement',dpi:144},'form.png');
  assert.deepEqual([meta.width,meta.height],[120,80]);
  assert.equal(meta.clipCount,2);
  const blank=async(background,name)=>extract(ctx,{id,snapshot,imageMode:'page',page:1,rect:[92,20,112,32],dpi:144,background},name);
  const a=await blank('transparent','alpha.png'),b=await blank('white','white.png');
  assert.deepEqual([a.width,a.height],[40,24]);
  assert.notEqual(a.sha256,b.sha256);
  python(`from PIL import Image
import sys
from pathlib import Path
d=Path(sys.argv[1])
assert Image.open(d/'alpha.png').convert('RGBA').getchannel('A').getextrema()==(0,0)
assert Image.open(d/'white.png').convert('RGBA').getcolors()==[(960,(255,255,255,255))]`,out);
  const view=await ctx.open(rotated);
  const q=await ctx.query(view.id,'overview');
  const page=(page,options={},filename)=>extract(ctx,{id:view.id,snapshot:q.snapshot,page,imageMode:'page',dpi:72,...options},filename);
  await assert.rejects(page(4),/页面/);
  await assert.rejects(page(2,{rect:[0,0,100000,5]}),/范围/);
  await assert.rejects(page(1,{dpi:2400}),/预算/);
  const dims=JSON.parse(python(`import sys,pymupdf as fitz,json,math
print(json.dumps([[math.ceil(p.rect.width),math.ceil(p.rect.height)] for p in fitz.open(sys.argv[1])]))`,view.path));
  for(const [index,dim] of dims.entries()) {
    const result=await page(index+1,{},'rotated-'+(index+1)+'.png');
    assert.deepEqual([result.width,result.height],dim);
  }
  save('page-exports',captured);
}));

test('PDF-K-138 retain shared, unknown and indirect references until explicit cleanup',async()=>{
  const {createPdf2DocumentSession:open}=await engine('editing/pdfDocumentSession');
  const {applyPdfDocumentAstMutation:apply}=await engine('document/pdfDocumentAst');
  const {inspectPdfResourceCleanup:plan,createPdfResourceCleanupCopy:clean}=await engine('editing/pdfResourceCleanup');
  const source=sample(shared),ast=parse(source);
  const pagesRef=ast.model.catalog.entries.Pages,pages=ast.model.resolve(pagesRef);
  const privateRef={kind:'ref',objectNumber:ast.model.trailer.entries.Size,generationNumber:0};
  const extra=apply(ast,{objects:[{ref:ast.model.trailer.entries.Root,value:{kind:'dict',entries:{
    ...ast.model.catalog.entries,VendorPrivate:privateRef}}},
    {ref:pagesRef,value:{kind:'dict',entries:{...pages.entries,Resources:privateRef}}},
    {ref:privateRef,value:pages.entries.Resources}]});
  const cases=[];
  for(const [label,bytes] of [['ordinary',source],['unknown-owner',compile(extra,{mode:'full'})]]) {
    const doc=open(shared,bytes);
    const objects=(a=doc.ast())=>read(a,{scope:'objects',page:1,lastPage:2}).items.filter(i=>i.type==='image');
    const inspect=()=>plan(doc.ast());
    for (const [page,count] of [[1,2],[1,1],[2,0]]) {
      const {item}=objects().find(i=>i.page===page);
      doc.apply({operation:'deleteImage',pageNumber:page,imageName:item.name,target:item.editTarget});
      assert.equal(objects().length,count);
      const info=inspect();
      cases.push({label,page,count,info});
      assert.equal(info.removals.length,Number(count===0&&label==='ordinary'));
      doc.undo();
      assert.equal(objects().length,count+1);
      assert.equal(inspect().removals.length,0);
      doc.redo();
      assert.deepEqual(inspect(),info);
      if(count===1)assert.equal(objects()[0].page,2);
    }
    const changed=doc.serialize();
    doc.close();
    const deleted=join(out,label+'-deleted.pdf');
    writeFileSync(deleted,changed);
    const reopened=parse(readFileSync(deleted));
    assert.equal(objects(reopened).length,0);
    assert.equal(reopened.model.objectReferences.unresolved.length,0);
    const {removals,skipped}=plan(reopened);
    if (label==='unknown-owner') {
      assert.equal(skipped,1);
      assert.equal(removals.length,0);
      assert.throws(()=>clean(reopened),/没有可清理/);
      const resources=reopened.model.resolve(reopened.model.catalog.entries.VendorPrivate);
      const ref=reopened.model.resolve(resources.entries.XObject).entries.Shared;
      assert.equal(sha(reopened.model.resolve(ref).data),sha(ast.model.objects.get('7 0').value.data));
      continue;
    }
    assert.deepEqual(removals.map(i=>i.name),['Shared']);
    assert.deepEqual(removals[0].pages,[1,2]);
    const copy=clean(reopened);
    const cleaned=join(out,'cleaned.pdf');
    writeFileSync(cleaned,Buffer.from(copy.base64,'base64'));
    const verified=parse(readFileSync(cleaned));
    assert.equal(verified.model.objectReferences.unresolved.length,0);
    assert.equal(plan(verified).removals.length,0);
    assert.equal(objects(verified).length,0);
    assert.deepEqual(readFileSync(deleted),changed);
    python(`import sys,pymupdf as pdf,pikepdf
a,b=map(pdf.open,sys.argv[1:])
assert len(a)==len(b)==2
assert all(x.get_pixmap().samples==y.get_pixmap().samples for x,y in zip(a,b))
with pikepdf.open(sys.argv[2]) as c:
 assert not any(isinstance(o,pikepdf.Stream) and o.get('/Subtype')=='/Image' for o in c.objects)
assert not b.is_repaired`,deleted,cleaned);
  }
  assert.deepEqual(sample(shared),source);
  save('delete',cases);
});

test('PDF-K-134/196 shared source pixels removed only with all affected instances selected',()=>setup(async ctx=>{
  const {id,path}=await ctx.open(shared);
  const add=async(pageNumber,x)=>ctx.send('document.pdfEdit',{id,revision:(await ctx.send('document.status',{id})).revision,
    edit:{operation:'addRedactAnnotation',pageNumber,x,y:180,width:50,height:60,text:'remove left half'}});
  const preview=async(view,markIds)=>(await ctx.send('document.preview',{id,view,markIds})).content;
  const marks=async()=>(await preview('text-redaction-options')).marks.map(i=>i.id);
  await add(1,50);
  await assert.rejects(preview('content-redacted-copy',await marks()),/shared/);
  await add(1,250);
  await assert.rejects(preview('content-redacted-copy',await marks()),/shared/);
  await add(2,50);
  const ids=await marks();
  assert.equal(ids.length,3);
  const plan=await preview('redaction-plan',ids);
  assert.equal(plan.images,1);
  assert.equal(plan.base64,undefined);
  const {base64,...report}=await preview('content-redacted-copy',ids);
  assert.equal(report.marks,3);
  assert.deepEqual(report.coverage,plan.coverage);
  const file=join(out,'erased-shared.pdf');
  writeFileSync(file,Buffer.from(base64,'base64'));
  assert.deepEqual(readFileSync(path),sample(shared));
  const reopened=parse(readFileSync(file));
  assert.equal(reopened.model.xref.revisions.length,1);
  assert.equal(reopened.model.objectReferences.unresolved.length,0);
  assert.equal(read(reopened,{scope:'objects',page:1,lastPage:2}).items.filter(i=>i.type==='image').length,3);
  const evidence=JSON.parse(python(`import sys,json,pikepdf,pymupdf as pdf,hashlib
with pikepdf.open(sys.argv[1]) as a,pikepdf.open(sys.argv[2]) as b:
 src=a.get_object(7,0)
 images=[x for x in b.objects if isinstance(x,pikepdf.Stream) and x.get('/Subtype')=='/Image']
 assert len(images)==1
 orig=src.read_bytes()
 raw=images[0].read_bytes()
 assert len(raw)==len(orig)==18000
 assert src.read_raw_bytes() not in open(sys.argv[2],'rb').read()
 for j in range(60):
  start=j*300
  assert raw[start:start+150]==bytes(150)
  assert raw[start+150:start+300]==orig[start+150:start+300]
 assert orig!=raw
 assert not b.check_pdf_syntax()
 out=dict(old=hashlib.sha256(orig).hexdigest(),erased=hashlib.sha256(raw).hexdigest(),reused=3,removed=3000,retained=3000)
a,b=map(pdf.open,sys.argv[1:])
for page,x in [(0,50),(0,250),(1,50)]:
 y=b[page].rect.height-240
 clip=pdf.Rect(x+51,y+1,x+99,y+59)
 assert a[page].get_pixmap(clip=clip).samples==b[page].get_pixmap(clip=clip).samples
 assert b[page].get_pixmap(clip=pdf.Rect(x+1,y+1,x+49,y+59)).samples==bytes(48*58*3)
print(json.dumps(out))`,path,file));
  save('erased',{report,evidence});
}));

test('PDF-K-206 page export cancels atomically, retains alpha, rejects empty resources and names collisions',()=>setup(async ctx=>{
  const {id,path}=await ctx.open(nested);
  const request={id,workspace:ctx.workspace,view:'scan-export',mode:'page',pageNumbers:[2,1],dpi:144,turn:90,
    crop:[0,0,0,0],template:'same',color:'gray',background:'transparent'};
  const generate=async(options,signal)=>(await ctx.runtime.dispatch('document.preview',{...request,...options},signal)).content;
  await assert.rejects(generate({color:'unknown'}),/色彩/);
  await assert.rejects(generate({pageNumbers:[1,3]}),/valid pages/);
  await assert.rejects(generate({crop:[500,0,0,0]}),/裁剪/);
  const cancelled=new AbortController();
  cancelled.abort();
  await assert.rejects(generate({},cancelled.signal),/abort|取消/iu);
  const chosen=await generate({});
  assert.deepEqual(chosen.entries,['same.png','same-2.png']);
  const zip=join(out,'transparent-gray.zip');
  writeFileSync(zip,Buffer.from(chosen.base64,'base64'));
  for (let page=1;page<=2;page++) {
    const single=await generate({pageNumbers:[page],background:'white',color:'sRGB'});
    writeFileSync(join(out,page+'.png'),Buffer.from(single.base64,'base64'));
  }
  const evidence=JSON.parse(python(`import json,sys,zipfile,io,pymupdf
from PIL import Image
from pathlib import Path
file=Path(sys.argv[1])
proof=[]
with zipfile.ZipFile(file) as z,pymupdf.open(sys.argv[2]) as doc:
 assert z.namelist()==['same.png','same-2.png']
 for i,entry in enumerate(z.namelist()):
  png=Image.open(io.BytesIO(z.read(entry)))
  assert abs(png.info['dpi'][0]-144)<.02
  assert png.size==(doc[i].rect.height*2,doc[i].rect.width*2)
  im=png.convert('RGBA')
  assert im.getchannel('A').getextrema()==(0,255)
  assert im.getchannel(0).tobytes()==im.getchannel(1).tobytes()==im.getchannel(2).tobytes()
  rgb=Image.open(file.parent/(str(i+1)+'.png')).convert('RGBA')
  assert rgb.getchannel('A').getextrema()==(255,255)
  assert rgb.getchannel(0).tobytes()!=rgb.getchannel(2).tobytes()
  import PIL.ImageChops as ops
  bbox=ops.difference(rgb.convert('RGB'),Image.new('RGB',rgb.size,'white')).getbbox()
  assert bbox==im.getbbox()
  proof.append([entry,png.size,bbox,png.info['dpi']])
assert proof[0][2]!=proof[1][2]
print(json.dumps(proof))`,zip,path));
  const noImages=await ctx.open(rotated);
  await assert.rejects(ctx.send('document.preview',{id:noImages.id,mode:'original',view:'scan-export',pageNumbers:[1,2]}),/第 1 页/);
  assert.deepEqual(readFileSync(path),sample(nested));
  assert.deepEqual(readFileSync(noImages.path),sample(rotated));
  save('archive',{request:{...request,id:undefined,workspace:undefined},evidence,unchanged:true});
}));

test('PDF-K-018 attachment thumbnail from a specific AST snapshot, including unsaved and saved reads',()=>setup(async ctx=>{
  const folder='arlington-associated-file-presentation';
  const name=folder+'/pdf20-associated-file-presentation.pdf';
  mkdirSync(join(ctx.project,folder));
  const {id,path}=await ctx.open(name);
  const attachments=async target=>(await ctx.tool('document_read',{...target,pdf:{scope:'attachments'}})).content;
  const read=async(input)=>{
    let r=await ctx.send('tool.invoke',{name:'document_render',input});
    if(r.detailResource) r=JSON.parse(ctx.runtime.resources.bytes(r.detailResource));
    if(!r.ok) throw new Error(r.text);
    return ctx.runtime.resources.bytes(r.resources[0]);
  };
  const before=await attachments({id});
  const original=await attachments({path});
  const [a,b]=before.items;
  assert.equal(a.filename,'berth-a.csv');
  const resource=a.thumbnailResourceId;
  const thumb=(q,i=0)=>read({id,snapshot:q.snapshot,resource:q.items[i].thumbnailResourceId});
  const old=await thumb(before);
  assert.equal(old.readUInt32BE(16),40);
  assert.equal(old.readUInt32BE(20),24);
  assert.deepEqual(await thumb(before,1),old);
  assert.notEqual(resource,b.thumbnailResourceId);
  const version=(await ctx.send('document.status',{id})).revision;
  const view=revision=>ctx.send('document.resource',{id,resource,revision});
  assert.equal((await view(version)).base64,old.toString('base64'));
  const ink=python(`import io,base64
from PIL import Image
f=io.BytesIO()
Image.new('RGB',(18,12),(166,64,14)).save(f,format='PNG')
print(base64.b64encode(f.getvalue()).decode('ascii'))`);
  await ctx.tool('document_edit',{id,revision:version,edit:{operation:'setAttachmentThumbnail',attachmentId:a.id,dataBase64:ink}});
  const edited=await attachments({id});
  assert.equal(edited.items[0].thumbnailResourceId,resource);
  const changed=await thumb(edited);
  assert.equal(changed.readUInt32BE(16),18);
  assert.equal(changed.readUInt32BE(20),12);
  assert.notEqual(sha(changed),sha(old));
  assert.deepEqual(await thumb(edited,1),old);
  await assert.rejects(view(version),/版本/);
  await assert.rejects(thumb(before),/快照/);
  await assert.rejects(read({id,snapshot:original.snapshot,resource}),/快照/);
  assert.deepEqual(await read({path,snapshot:original.snapshot,resource}),old);
  assert.deepEqual(readFileSync(path),sample(name));
  for (const [direction,picture] of [['undo',old],['redo',changed]]) {
    await ctx.send('document.command',{id,direction});
    const q=await attachments({id});
    assert.deepEqual(await thumb(q),picture);
    await assert.rejects(thumb(edited),/快照/);
  }
  await ctx.send('document.save',{id});
  await ctx.send('document.discard',{id});
  const reopened=(await ctx.send('document.open',{path,editor:true})).id;
  const current=await attachments({id:reopened});
  assert.deepEqual(await read({id:reopened,snapshot:current.snapshot,resource}),changed);
  await assert.rejects(read({path,snapshot:original.snapshot,resource}),/快照/);
  writeFileSync(join(out,'attachment.pdf'),readFileSync(path));
  writeFileSync(join(out,'thumbnail.png'),changed);
  save('attachment',{source:sha(sample(name)),old:sha(old),after:sha(changed),resource,
    saved:sha(readFileSync(path)),siblingUnaffected:true});
}));

function layeredSource(first,{pdfDict,pdfRef,pdfName,applyPdfDocumentAstMutation,compilePdfDocumentAst}){
  const program=(data,entries={})=>({kind:'stream',dict:pdfDict(entries),data:Buffer.from(data,'latin1')});
  const pages=first.model.resolve(pdfRef(2)),p=first.model.resolve(pdfRef(3));
  const dict=pdfDict,name=pdfName,ref=pdfRef;
  const resources=ref(9);
  const form=(data,box=[0,0,100,60],entries={})=>program(data,{Type:name('XObject'),Subtype:name('Form'),BBox:box,Resources:resources,...entries});
  const data='q /GX gs 1 0 0 rg 50 70 100 60 re f Q\n/OC /Hidden BDC q 100 0 0 60 350 30 cm /HiddenInk Do Q EMC\n';
  const objects=[
    {ref:ref(1),value:dict({...first.model.catalog.entries,OCProperties:dict({OCGs:[ref(13)],D:dict({BaseState:name('ON'),OFF:[ref(13)],Order:[ref(13)]})})})},
    {ref:ref(2),value:dict({...pages.entries,Resources:resources})},
    {ref:ref(3),value:dict({...p.entries,Contents:[...p.entries.Contents,ref(14)],Annots:[ref(10)]})},
    {ref:resources,value:dict({...pages.entries.Resources.entries,
      XObject:dict({Shared:ref(7),HiddenInk:ref(7),BadgeInk:ref(7),MaskInk:ref(7)}),
      ExtGState:dict({GX:dict({Type:name('ExtGState'),SMask:dict({S:name('Luminosity'),G:ref(12)})})}),
      Properties:dict({Hidden:ref(13)})})},
    {ref:ref(10),value:dict({Type:name('Annot'),Subtype:name('Stamp'),Rect:[230,70,330,130],F:4,AP:dict({N:ref(11)})})},
    {ref:ref(11),value:form('q 100 0 0 60 0 0 cm /BadgeInk Do Q')},
    {ref:ref(12),value:form('q 100 0 0 60 50 70 cm /MaskInk Do Q',[50,70,150,130],{Group:dict({Type:name('Group'),S:name('Transparency'),CS:name('DeviceRGB'),I:true})})},
    {ref:ref(13),value:dict({Type:name('OCG'),Name:'Review image'})},
    {ref:ref(14),value:program(data)},
  ];
  return compilePdfDocumentAst(applyPdfDocumentAstMutation(first,{objects}));
}
test('PDF-K-N-008 deletion respects indirect aliases used by a hidden layer, an appearance and a soft mask',async()=>{
  const {createPdf2DocumentSession:open}=await engine('editing/pdfDocumentSession');
  const {inspectPdfResourceCleanup:plan,createPdfResourceCleanupCopy:clean}=await engine('editing/pdfResourceCleanup');
  const {raster}=await import('./support/raster.mjs');
  const bytes=layeredSource(parse(sample(shared)),{
    ...await engine('document/pdfDocumentAst'),...await installed('document/dist/pdf/syntax/pdfObjectValues.js'),
  });
  const doc=open('layers.pdf',bytes);
  const images=ast=>read(ast,{scope:'objects',page:1,lastPage:2}).items.filter(i=>i.type==='image').map(i=>i.item);
  const plans=[];
  writeFileSync(join(out,'layers.pdf'),bytes);
  for(const [pageNumber,left] of [[1,2],[1,1],[2,0]]){
    const before=doc.ast();
    const item=images(before).find(i=>i.name==='Shared' && i.pageNumber===pageNumber);
    const command={operation:'deleteImage',pageNumber,imageName:item.name,target:item.editTarget};
    doc.apply(command);
    const after=doc.ast();
    assert.equal(images(after).filter(i=>i.name==='Shared').length,left);
    assert.deepEqual(images(after).filter(i=>i.name!=='Shared').map(i=>i.name),['MaskInk','BadgeInk']);
    const info=plan(after);
    assert.deepEqual(info.removals.map(i=>i.name),left?[]:['Shared']);
    assert.equal(info.skipped,0);
    plans.push(info);
    doc.undo();
    assert.equal(doc.ast(),before);
    doc.redo();
    assert.equal(doc.ast(),after);
  }
  const deleted=doc.serialize();
  doc.close();
  const current=parse(deleted);
  const cleaned=Buffer.from(clean(current).base64,'base64'),copy=parse(cleaned);
  writeFileSync(join(out,'layers-deleted.pdf'),deleted);
  writeFileSync(join(out,'layers-clean.pdf'),cleaned);
  const uses=ast=>{
    const {model}=ast,root=model.getPageTree().pages[0].resources;
    return Object.entries(model.resolve(root.entries.XObject).entries).map(([key,ref])=>[key,sha(model.resolve(ref).data)]);
  };
  const digest=sha(current.model.resolve({kind:'ref',objectNumber:7,generationNumber:0}).data);
  const retained=['HiddenInk','BadgeInk','MaskInk'].map(name=>[name,digest]);
  assert.deepEqual(uses(current),[['Shared',digest],...retained]);
  assert.deepEqual(uses(copy),retained);
  assert.equal(copy.model.objectReferences.unresolved.length,0);
  assert.deepEqual(plan(copy).removals,[]);
  const pages=[];
  for(const page of [1,2]){
    const native=await raster('layers-deleted.pdf',current,page,2);
    const same=await raster('layers-clean.pdf',copy,page,2);
    assert.deepEqual(sha(same),sha(native));
    const independent=name=>execFileSync('pdftoppm',['-png','-r','144','-singlefile','-f',String(page),'-l',String(page),join(out,name)]);
    const ref=independent('layers-deleted.pdf');
    assert.equal(sha(independent('layers-clean.pdf')),sha(ref));
    pages.push({page,native:sha(native),independent:sha(ref)});
    if(page===1){
      writeFileSync(join(out,'layers-native.png'),native);
      writeFileSync(join(out,'layers-reference.png'),ref);
    }
  }
  save('layers',{source:sha(bytes),current:sha(deleted),copy:sha(cleaned),retained,pages,plans});
});

test('Large solid PNG planes fit the regular stream budget without redundant opaque masks',async()=>{
  const {createCanvas}=rasterCanvas;
  const {decodePdfImportedPng}=await engine('editing/pdfPngImport');
  const {pdfStreamOutputLimit}=await installed('document/dist/pdf/filters/pdfStreamLimits.js');
  const {inflateSync}=await import('node:zlib');
  const canvas=createCanvas(1600,1100),pen=canvas.getContext('2d');
  const plane=canvas.width*canvas.height;
  const decoded=bytes=>inflateSync(bytes,{maxOutputLength:pdfStreamOutputLimit(bytes.length).maximum});
  pen.fillStyle='white';
  pen.fillRect(0,0,canvas.width,canvas.height);
  const white=decodePdfImportedPng(canvas.toBuffer('image/png'));
  assert.equal(white.alpha,undefined);
  assert.deepEqual(decoded(white.samples),Buffer.alloc(plane*3,255));
  pen.clearRect(0,0,canvas.width,canvas.height);
  const clear=decodePdfImportedPng(canvas.toBuffer('image/png'));
  assert.deepEqual(decoded(clear.alpha),Buffer.alloc(plane));
  assert.deepEqual(decoded(clear.samples),Buffer.alloc(plane*3));
});
