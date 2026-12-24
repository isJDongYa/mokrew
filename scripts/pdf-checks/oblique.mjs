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
import { compile, engine, fixtures, out, parse, read, sample, save, sha, verifier } from './support/runtime.mjs';
import { test } from 'node:test';
import assert from 'node:assert/strict';
import { execFileSync } from 'node:child_process';
import { readFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
const {createPdf2DocumentSession:open,previewPdfDocumentAstCommand:stage}=await engine('editing/pdfDocumentSession');
const file='pdf-core-mokrew-k135-oblique-objects-20261214-25de.pdf';
const objects=a=>read(a,{scope:'objects',page:1,limit:100}).items;
const text=a=>read(a,{scope:'text',page:1}).items.map(i=>[i.text,i.x,i.y,i.width,i.height]);
const image=a=>objects(a).find(i=>i.type==='image').item;
const paths=a=>objects(a).filter(i=>i.type==='path');
const verify=(src,...args)=>JSON.parse(execFileSync(verifier,['-c',src,...args],{encoding:'utf8'}));
function commit(doc,change){
  const a=doc.ast();
  const predicted=stage(a,change);
  assert.equal(doc.ast(),a);
  doc.apply(change);
  const b=doc.ast();
  assert.notEqual(b,a);
  doc.undo();assert.equal(doc.ast(),a);
  doc.redo();assert.equal(doc.ast(),b);
  assert.deepEqual(objects(b).map(x=>x.rect),objects(predicted).map(x=>x.rect));
  return b;
}
test('PDF-K-135 preserve the opposite anchor of a mirrored/sheared image through twenty rotate-resize round trips',()=>{
  const report=[];
  for(const name of [file,'pdf-core-mokrew-k222-public-invoice-122543cc1bad.pdf']){
    const doc=open(name,sample(name)),original=image(doc.ast()),words=text(doc.ast());
    const initial=original.editablePlacement,first=original.transform;
    assert.equal(initial.flipX,true);
    if(name===file)assert.ok(initial.skewX>41&&initial.skewX<42);
    const anchor=([a,b,c,d,x,y])=>[x+a+c,y+b+d];
    // The public invoice wraps the image in [1 0 0 -1 0 841.9].
    // Placement edits are local. Hit results and the fixed anchor are on paper.
    const paperAnchor=anchor(first);
    const opposite=name===file?paperAnchor:[paperAnchor[0],841.9-paperAnchor[1]];
    const rounds=[];
    const n=name===file?20:2;
    for(let i=0;i<n*2;i++){
      const item=image(doc.ast()),p=item.editablePlacement;
      const factor=i%2?1/1.1:1.1,turn=i%2?-11:11;
      const w=p.width*factor,h=p.height*factor;
      const rotation=(p.rotation??0)+turn;
      const angle=rotation*Math.PI/180,second=angle-(p.skewX??0)*Math.PI/180;
      const x=opposite[0]-(-w*Math.cos(angle)-h*Math.sin(second)+w)/2;
      const y=opposite[1]-(-w*Math.sin(angle)+h*Math.cos(second)+h)/2;
      const next=commit(doc,{operation:'setImagePlacement',pageNumber:1,imageName:item.name,target:item.editTarget,
        x,y,width:w,height:h,rotation});
      const current=image(next),matrix=current.transform;
      assert.equal(current.editablePlacement.flipX,true);
      const error=Math.max(...anchor(matrix).map((v,i)=>Math.abs(v-paperAnchor[i])));
      assert.ok(error<.001,JSON.stringify({name,error,item:matrix,opposite}));
      assert.deepEqual(text(next),words);
      rounds.push({matrix,error});
    }
    const saved=join(out,name===file?'oblique.pdf':'invoice.pdf');
    writeFileSync(saved,compile(doc.ast()));doc.close();
    const after=image(parse(readFileSync(saved)));
    const drift=Math.max(...after.transform.map((v,i)=>Math.abs(v-first[i])));
    assert.ok(drift<.001,JSON.stringify({first,after:after.transform,drift}));
    const external=verify(`import sys,json,pikepdf
with pikepdf.open(sys.argv[1],attempt_recovery=False) as d:
 ops=pikepdf.parse_content_stream(d.pages[0])
 transforms=[list(map(float,ops[i-1].operands)) for i,o in enumerate(ops) if str(o.operator)=='Do' and str(ops[i-1].operator)=='cm']
 print(json.dumps(transforms))`,saved);
    const local=name===file?first:[414.96,0,0,-276.6,90,485.88];
    assert.ok(external.some(m=>m.every((v,j)=>Math.abs(v-local[j])<.001)));
    report.push({name,first,rounds,drift,external});save('rounds',report);
  }
});

test('PDF-K-136 change one control point and isolated paint, require exact clipping impact before commit',()=>{
  const input=sample(file),doc=open(file,input);
  const current=()=>paths(doc.ast());
  const change=(target,points,options={})=>({operation:'setVectorVertices',pageNumber:1,target,points,...options});
  const [curve,green,bar]=current();
  const edited=[30,80,80,188,140,30,200,100];
  commit(doc,change(curve.item.source,edited));
  assert.deepEqual(current()[0].item.points,[0,30,80,2,80,188,140,30,200,100]);
  assert.deepEqual(current().slice(1).map(c=>c.rect),[green.rect,bar.rect]);
  const paint={operation:'setVectorOutline',pageNumber:1,target:current()[0].item.source,strokeWidth:3,
    strokeColor:[1,0,.5],dash:[7,2],phase:1,fillColor:[1,.8,.5],fillRule:'evenodd'};
  assert.throws(()=>doc.apply({...paint,dash:[0,0]}),/虚线/);
  commit(doc,paint);
  const changed=current()[0].item;
  assert.deepEqual([changed.fill,changed.stroke.width,changed.stroke.dash,changed.stroke.phase],['evenodd',3,[7,2],1]);
  const clip=current()[1].clipEffects[0];
  assert.deepEqual(clip.affected,[current()[1].item.source.nodeId]);
  assert.deepEqual(clip.points,[300,80,110,80]);
  const pending=change(clip.source,[300,80,80,80]);
  const version=doc.ast();
  for(const wrong of [undefined,[],[bar.item.source.nodeId]]){
    assert.throws(()=>doc.apply({...pending,expectedAffected:wrong}),/剪裁影响/);
    assert.equal(doc.ast(),version);
  }
  assert.throws(()=>doc.apply({...pending,target:{...clip.source,startNodeId:'bad'},expectedAffected:clip.affected}),/起点/);
  commit(doc,{...pending,expectedAffected:clip.affected});
  assert.deepEqual(current()[1].rect,[300,80,380,160]);
  assert.deepEqual(current()[2].rect,bar.rect);
  const target=join(out,'paths.pdf');
  writeFileSync(target,compile(doc.ast()));doc.close();
  const after=parse(readFileSync(target));
  assert.deepEqual(text(after),text(parse(input)));
  const reopened=paths(after);
  assert.deepEqual(reopened[0].item.points,changed.points);
  assert.deepEqual(reopened[1].clipEffects[0].points,[300,80,80,80]);
  const oracle=verify(`import pikepdf,pymupdf,sys,json
with pikepdf.open(sys.argv[2],attempt_recovery=False) as d:
 ops=pikepdf.parse_content_stream(d.pages[0])
 curve,=[list(map(float,o.operands)) for o in ops if str(o.operator)=='c']
 assert curve==[80,188,140,30,200,100],curve
 assert 'B*' in [str(o.operator) for o in ops]
with pymupdf.open(sys.argv[1]) as a,pymupdf.open(sys.argv[2]) as b:
 im=lambda d:d[0].get_pixmap()
 p,q=im(a),im(b)
 assert p.pixel(405,360)==(0,255,0) and q.pixel(405,360)==(255,255,255)
 assert p.pixel(355,445)==q.pixel(355,445)==(0,0,255)
 assert p.samples[:540*3*230]==q.samples[:540*3*230]
 print(json.dumps(dict(curve=curve,clip=q.pixel(405,360),neighbor=q.pixel(355,445))))`,join(fixtures,file),target);
  save('path',{file,sha:sha(input),clip,changed,oracle,reopened});
});

test('PDF-K-129 same two-line text block moves, resizes, scales, rotates, reopens, changes and deletes',async()=>{
  const {createPdfPreviewDocumentSourceFromAst:project}=await engine('pdfEngine');
  const before=sample(file);
  let doc=open(file,before);
  const blocks=async()=> (await project(file,doc.ast(),{}).createPreviewSnapshot(String,{textHitGeometry:true,pageLimit:1})).pages[0].textBlocks;
  const item=async()=>(await blocks()).find(b=>b.text.startsWith('FIRST'));
  const content=()=>read(doc.ast(),{scope:'text',page:1,glyphDetails:true}).items;
  const words='FIRST ROW\nSECOND ROW';
  const original=text(doc.ast());
  const history=[];
  const inspect=async(label,expected=words)=>{
    const block=await item();
    assert.equal(block.text,expected);
    assert.ok(block.canEditText);
    const runs=content().slice(1);
    assert.deepEqual(runs.map(i=>i.text),expected.split('\n'));
    assert.ok(runs.every(r=>r.editTarget?.nodeId));
    assert.deepEqual(text(doc.ast()).slice(0,1),original);
    history.push({label,bounds:block.bounds,text:block.text,rotation:block.rotation,advances:runs.map(r=>r.width),members:block.members});
    return block;
  };
  commit(doc,{operation:'appendText',pageNumber:1,x:260,y:330,fontSize:12,text:words,boxWidth:142});
  let current=await inspect('add');
  for(const [label,options] of [['move',{dx:5,dy:8}],['frame',{width:151}],['scale',{width:166.1,scaleGlyphs:true}],['turn',{rotationDelta:17}]]) {
    commit(doc,{operation:'setTextBlockGeometry',pageNumber:1,target:current.target,...options});
    current=await inspect(label);
  }
  assert.deepEqual(history[2].advances,history[1].advances);
  assert.ok(Math.abs(history[3].advances[0]/history[2].advances[0]-1.1)<.00001);
  const reopen=label=>{
    const target=join(out,label+'.pdf');
    writeFileSync(target,compile(doc.ast()));
    doc.close();doc=open(file,readFileSync(target));
    return target;
  };
  const a=reopen('two-lines');
  current=await inspect('reopen');
  assert.ok(Math.abs(current.rotation-17)<.0001);
  const revised='FIRST ROW\nSECOND TWO';
  commit(doc,{operation:'setTextBlockGeometry',pageNumber:1,target:current.target,text:revised});
  const b=reopen('revised');
  await inspect('reopened-edit',revised);
  commit(doc,{operation:'batch',edits:content().slice(1).map(r=>({
    operation:'replaceText',pageNumber:1,target:r.editTarget,text:''}))});
  const c=reopen('deleted');
  assert.equal(await item(),undefined);
  assert.deepEqual(text(doc.ast()),original);
  doc.close();
  const result=verify(`import pymupdf,sys,json,pikepdf
out=[]
with pikepdf.open(sys.argv[1]) as source:neighbor=source.get_object((4,0)).read_bytes()
for file in sys.argv[1:]:
 with pikepdf.open(file,attempt_recovery=False) as d:
  assert not d.check_pdf_syntax()
  assert d.get_object((4,0)).read_bytes()==neighbor
 with pymupdf.open(file) as d:out.append(d[0].get_text().splitlines())
assert out[1]==['NEIGHBOR','FIRST ROW','SECOND ROW'],out
assert out[2]==['NEIGHBOR','FIRST ROW','SECOND TWO'],out
assert out[0]==out[3]==['NEIGHBOR']
print(json.dumps(out))`,join(fixtures,file),a,b,c);
  save('blocks',{file,history,result});
});

const formFile='pdf-84-shared-form-instance-resources.pdf';
const nativeForms=a=>objects(a).filter(v=>v.type==='form'&&!v.readOnly);
const intent=(members,opts)=>({operation:'transformPageObjects',pageNumber:1,members,...opts});
const member=row=>({type:row.type,target:row.item.editTarget??row.item.source});
const deviation=(a,b)=>Math.max(...a.map((v,i)=>Math.abs(v-b[i])));
const near=(a,b,tol=.001)=>assert.ok(deviation(a,b)<tol,JSON.stringify([a,b]));

test('PDF-K-135 change a repeated Form occurrence without mutating the shared Form or its sibling',()=>{
  const s=open(formFile,sample(formFile));
  const list=()=>nativeForms(s.ast());
  const initial=list();
  assert.equal(initial.length,2);
  const picked=()=>[member(list()[0])];
  const stale=picked();
  const all=[];
  const apply=matrix=>{
    commit(s,intent(picked(),{pageTransform:matrix}));
    const [one,two]=list();
    assert.equal(one.item.source.formObjectNumber,6);
    assert.equal(two.item.source.streamObjectNumber,4);
    assert.deepEqual(two.item.matrix,initial[1].item.matrix);
    assert.deepEqual(two.rect,initial[1].rect);
    const m=one.item.matrix;
    all.push(m);
    return m;
  };
  const fixed=[32,162];
  const a=Math.PI/8,c=Math.cos(a),t=Math.sin(a);
  const around=(a,b,c,d)=>[a,b,c,d,32-32*a-162*c,162-32*b-162*d];
  const mirror=around(-1,0,.25,1);
  const skew=apply(mirror);
  near(skew.slice(4),fixed);
  assert.throws(()=>s.apply(intent(stale,{pageTransform:mirror})),/版本/);
  for(let i=0;i<12;i++){
    const rotated=apply(around(c*1.05,t*1.05,-t*1.05,c*1.05));
    near(rotated.slice(4),fixed);
    near(apply(around(c/1.05,-t/1.05,t/1.05,c/1.05)),skew);
  }
  const target=join(out,'one-form.pdf');
  writeFileSync(target,compile(s.ast()));
  const forms=nativeForms(parse(readFileSync(target)));
  near(forms[0].item.matrix,skew);
  assert.deepEqual(forms[1].item.matrix,initial[1].item.matrix);
  const proof=verify(`import sys,pikepdf,json
with pikepdf.open(sys.argv[1]) as a,pikepdf.open(sys.argv[2],attempt_recovery=False) as d:
 assert not d.check_pdf_syntax()
 original=a.pages[0].obj.Contents
 streams=d.pages[0].obj.Contents
 assert streams[2].objgen==original[2].objgen and streams[0].objgen!=streams[2].objgen
 assert streams[2].read_bytes()==original[2].read_bytes()
 assert d.pages[0].Resources.XObject.Panel.read_bytes()==a.pages[0].Resources.XObject.Panel.read_bytes()
 ops=pikepdf.parse_content_stream(streams[0])
 m=[list(map(float,o.operands)) for o in ops if str(o.operator)=='cm']
 assert len(m)==1 and max(abs(v-e) for v,e in zip(m[0],[-1,0,0.25,1,32,162]))<1e-9,m
 print(json.dumps(dict(refs=[r.objgen for r in streams],cm=m)))`,join(fixtures,formFile),target);
  s.close();
  save('form-rounds',{formFile,all,proof});
});

test('PDF-K-135 transform and arrange a native text block, path and mirrored image in the same revision',async()=>{
  const s=open(file,sample(file)),initial=objects(s.ast());
  const shape=()=>objects(s.ast()).slice(0,2);
  const first=()=>read(s.ast(),{scope:'text',page:1}).items[0];
  const members=()=>[{type:'text',target:first().editTarget},...shape().map(member)];
  const {createPdfPreviewDocumentSourceFromAst:preview}=await engine('pdfEngine');
  const current=async(ast=s.ast())=>{
    const page=(await preview(file,ast,{}).createPreviewSnapshot(String,{textHitGeometry:true,pageLimit:1})).pages[0];
    return [page.textBlocks[0].bounds,...objects(ast).slice(0,2).map(i=>i.rect)];
  };
  const original=await current(),start=s.ast();
  const firstVersion=members();
  const mirror=[-1,0,0,1,500,0];
  for(const bad of [intent(members(),{pageTransform:[0,0,0,1,0,0]}),
    intent([...members(),members()[0]],{pageTransform:mirror}),
    intent(members().slice(0,2),{arrangement:'horizontal'}),
    intent([...members(),{type:'path',target:{...members()[2].target,nodeId:'gone'}}],{arrangement:'left'})]){
    assert.throws(()=>s.apply(bad));
    assert.equal(s.ast(),start);
  }
  const rounds=[];
  for(let i=1;i<=20;i++){
    commit(s,intent(members(),{pageTransform:mirror}));
    assert.deepEqual(objects(s.ast()).slice(2).map(o=>o.rect),initial.slice(2).map(o=>o.rect));
    if(i===1)assert.throws(()=>s.apply(intent(firstVersion,{pageTransform:mirror})),/版本/);
    const next=await current();
    if(i%2===0)next.forEach((box,k)=>near(box,original[k]));
    rounds.push(next);
  }
  commit(s,intent(members(),{arrangement:'left'}));
  for(const rect of await current())assert.ok(Math.abs(rect[0]-24)<.001);
  commit(s,intent(members(),{arrangement:'vertical'}));
  const arranged=await current(),[word,bitmap,curve]=arranged;
  assert.ok(Math.abs(word[1]-bitmap[3]-(bitmap[1]-curve[3]))<.001,JSON.stringify(arranged));
  const path=join(out,'mixed.pdf');
  writeFileSync(path,compile(s.ast()));s.close();
  const reopened=parse(readFileSync(path));
  const again=await current(reopened);
  again.forEach((box,i)=>near(box,arranged[i]));
  save('mixed-matrices',{file,original,rounds,arranged,again});
});

test('PDF-K-137 reject clip dependencies, transparency and marked content without mutating a group or history',()=>{
  const s=open(file,sample(file));
  for(let i=1;i<=2;i++)s.apply({operation:'addVectorShape',shape:'rectangle',pageNumber:1,x:220,y:30+48*i,width:10,height:10,fillColor:[0,0,1]});
  const last=()=>paths(s.ast()).at(-1).item.source;
  const before=s.ast();
  const order=target=>({operation:'orderVectorShape',pageNumber:1,order:'back',target});
  assert.throws(()=>s.apply(order(paths(s.ast())[1].item.source)),/剪裁/);
  assert.equal(s.ast(),before);
  s.apply({operation:'tagContent',pageNumber:1,role:'Artifact',target:last()});
  const marked=s.ast();
  assert.throws(()=>s.apply(order(last())),/标记内容/);
  assert.throws(()=>s.apply({operation:'groupVectorShapes',pageNumber:1,targets:paths(s.ast()).slice(-2).map(p=>p.item.source)}),/标记内容/);
  assert.equal(s.ast(),marked);
  s.undo();assert.equal(s.ast(),before);
  s.redo();assert.equal(s.ast(),marked);
  s.close();
  const bill='pdf-core-mokrew-k222-public-statement-b97f70065ea9.pdf';
  const other=open(bill,sample(bill));
  other.apply({operation:'addVectorShape',shape:'rectangle',pageNumber:1,x:80,y:150,width:10,height:10,fillColor:[0,0,1]});
  const a=other.ast();
  const src=paths(a).at(-1)?.item.source;
  assert.ok(src?.vectorLayer);
  assert.throws(()=>other.apply(order(src)),/透明度/);
  assert.equal(other.ast(),a);
  other.close();
  save('boundaries',{file,bill,rejected:['clip','Artifact','page-transparency-group']});
});
