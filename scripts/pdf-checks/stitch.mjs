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
import { compile, engine, out, parse, read, sample, save, sha, verifier } from './support/runtime.mjs';
import test from 'node:test';
import assert from 'node:assert/strict';
import { writeFileSync, readFileSync } from 'node:fs';
import { join } from 'node:path';
import { execFileSync } from 'node:child_process';

const {createPdf2DocumentSession:open,previewPdfDocumentAstCommand:stage}=await engine('editing/pdfDocumentSession');
const {extractPdfNamedDestinations:names}=await engine('document/pdfDestinationStructure');
const {extractPdfOutline:outline}=await engine('document/pdfOutlineStructure');
const sheets='pdf-47-viewport-physical-scale.pdf',book='pdf-09-page-organization.pdf';
const map='pdf-49-canal-map-background-and-image-watermark.pdf';
const links=ast=>read(ast,{scope:'annotations'}).items.map(i=>i.annotation).filter(a=>a.subtype==='Link');
const joinPages=(pageNumbers,direction='horizontal')=>({operation:'stitchPages',pageNumbers,direction});
function check(session,edit) {
  const before=session.ast(),expected=stage(before,edit);
  assert.equal(session.ast(),before);
  const result=session.apply(edit),next=session.ast();
  assert.deepEqual(next.pages.map(p=>p.pageRef),expected.pages.map(p=>p.pageRef));
  assert.notEqual(next,before);
  session.undo();assert.equal(session.ast(),before);
  session.redo();assert.equal(session.ast(),next);
  return result.pageRelations;
}
function persist(session,tag) {
  const file=join(out,tag+'.pdf');
  const bytes=compile(session.ast(),{mode:'full',preservePageTree:false});
  writeFileSync(file,bytes);
  session.close();
  const ast=parse(readFileSync(file));
  assert.deepEqual(ast.model.objectReferences.unresolved,[]);
  const proof=JSON.parse(execFileSync(verifier,['-c',`
import json,sys,pikepdf
with pikepdf.open(sys.argv[1],attempt_recovery=False) as d:
 assert not d.check_pdf_syntax()
 leaves=[o for o in d.objects if isinstance(o,pikepdf.Dictionary) and str(o.get('/Type'))=='/Page']
 assert sorted(p.objgen for p in leaves)==sorted(p.objgen for p in d.pages)
 print(json.dumps(dict(count=len(leaves),labels=[p.label for p in d.pages],links=[
  [i+1,list(a.Rect),[p.objgen for p in d.pages].index(a.Dest[0].objgen)+1,str(a.Dest[1])]
  for i,p in enumerate(d.pages) for a in p.get('/Annots',[]) if '/Dest' in a and isinstance(a.Dest,pikepdf.Array)])))
`,file],{encoding:'utf8'}));
  assert.equal(proof.count,ast.pages.length);
  save(tag,{file:tag+'.pdf',digest:sha(bytes),proof});
  return {ast,proof};
}
test('PDF-K-147 split rotated sheet across a live link, rejoin and remove fully hidden duplicate hits',()=>{
  const s=open(sheets,sample(sheets));
  for(const [y,height] of [[120,80],[20,20]])
    check(s,{operation:'addLinkAnnotation',pageNumber:2,x:110,y,width:30,height,target:{kind:'page',pageNumber:3}});
  const split=check(s,{operation:'batch',edits:[{operation:'duplicatePage',pageNumber:2,position:3,preserveSourceLabel:true},
    ...[2,3].map((pageNumber,i)=>({operation:'setPageGeometry',pageNumber,cropBox:[0,160*i,540,160*(i+1)]}))]});
  const parts=split.filter(v=>v.kind==='split');
  assert.deepEqual(parts.map(v=>v.visibleLinks.map(l=>[l.rect,l.clipped])),[
    [[[110,120,140,160],true],[[110,20,140,40],false]],[[[110,160,140,200],true]]]);
  const {ast}=persist(s,'split');
  assert.ok(links(ast).every(l=>l.destination.pageNumber===4));
  const re=open('split.pdf',readFileSync(join(out,'split.pdf')));
  const seams=check(re,joinPages([2,3])).filter(v=>v.kind==='stitch');
  assert.deepEqual(seams.map(v=>[v.from.page,v.to.page]),[[2,2],[3,2]]);
  const stitched=persist(re,'stitched');
  assert.deepEqual(stitched.proof.labels,['SHEET-7','SHEET-8','SHEET-9']);
  assert.deepEqual(stitched.ast.pages[1].mediaBox,[0,0,320,540]);
  const rects=[[120,400,160,430],[20,400,40,430],[160,400,200,430]];
  assert.deepEqual(stitched.proof.links,rects.map(r=>[2,r,3,'/Fit']));
  assert.deepEqual(links(stitched.ast).map(l=>l.rect),rects);
  save('relations',{parts,seams});
});
test('PDF-K-147 mixed units and rotation, named XYZ, outline and link point to one region',()=>{
  const s=open(sheets,sample(sheets));
  for(const edit of [
    {operation:'addLinkAnnotation',pageNumber:1,x:36,y:52,width:70,height:18,target:{kind:'page',pageNumber:3}},
    {operation:'addOutlineItem',title:'Billing',pageNumber:3,parentOutlineId:null},
    {operation:'addNamedDestination',name:'detail',pageNumber:3,fit:'XYZ',parameters:[45,510,1]},
    joinPages([2,3],'vertical')])check(s,edit);
  const {ast,proof}=persist(s,'vertical');
  assert.deepEqual(ast.pages[1].mediaBox,[0,0,800,1540]);
  assert.deepEqual(proof.links,[[1,[36,52,106,70],2,'/FitR']]);
  const dests=names(ast.model);
  assert.deepEqual(dests.map(d=>[d.name,d.pageNumber,d.parameters]),[['detail',2,[34,940,1]]]);
  assert.equal(outline(ast.model,dests).find(o=>o.title==='Billing').pageNumber,2);
  assert.deepEqual(links(ast)[0].destination.parameters,[0,0,800,1000]);
});
test('PDF-K-147 resource namespaces, keep physical page only and reject unresolved extraction',()=>{
  const m=open(map,sample(map));
  check(m,joinPages([2,1]));
  const {ast}=persist(m,'map');
  const lines=read(ast,{scope:'text',page:1}).items.map(i=>i.text);
  assert.match(lines.join(' '),/Rotated dock map.*Canal map/u);
  const s=open(sheets,sample(sheets));
  check(s,{operation:'keepPages',pageNumbers:[2]});
  const one=persist(s,'selected');
  assert.equal(one.proof.count,1);
  assert.deepEqual(read(one.ast,{scope:'text',page:1}).items.map(i=>i.text),['B. Source Rotate 90']);
  const b=open(book,sample(book)),before=b.ast();
  assert.throws(()=>b.apply({operation:'keepPages',pageNumbers:[2]}),/Calibration/);
  assert.equal(b.ast(),before);
  b.close();
});

test('PDF-U04-024 two columns align by row and keep the link from part two to the next sheet',()=>{
  const doc=open(book,sample(book));
  const edit={operation:'stitchPages',direction:'grid',pageNumbers:[1,2,3],columns:2};
  for(const columns of [0,-1,1.5,4,undefined]){
    const before=doc.ast();
    assert.throws(()=>doc.apply({...edit,columns}),/列数/);
    assert.equal(doc.ast(),before);
  }
  check(doc,edit);
  const {ast}=persist(doc,'two-columns');
  assert.equal(ast.pages.length,4);
  assert.deepEqual(ast.pages[0].mediaBox,[0,0,1152,1584]);
  const link=links(ast)[0];
  assert.equal(link.destination.pageNumber,2);
  assert.deepEqual(link.rect,[664,1356,778,1379]);
  const rows=read(ast,{scope:'text',page:1,order:'drawing'}).items;
  const first=rows.find(v=>v.text==='Foreword'),second=rows.find(v=>v.text==='Deck control'),third=rows.find(v=>v.text==='Divider');
  assert.ok(first.x<612 && first.y>792);
  assert.ok(second.x>=612 && second.y>792);
  assert.ok(third.x<612 && third.y<792);
});
