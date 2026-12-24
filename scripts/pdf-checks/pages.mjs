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
import { checkedEdit } from './support/history.mjs';
import test from 'node:test';
import assert from 'node:assert/strict';
import {writeFileSync,readFileSync} from 'node:fs';
import {join} from 'node:path';
import {execFileSync} from 'node:child_process';
import { compile, engine, out, parse, read, sample, save, setup, sha, verifier } from './support/runtime.mjs';

const {createPdf2DocumentSession:open}=await engine('editing/pdfDocumentSession');
const {extractPdfNamedDestinations:names}=await engine('document/pdfDestinationStructure');
const {extractPdfPageAnnotations:annotations}=await engine('document/pdfAnnotationStructure');
const {extractPdfOutline:outline}=await engine('document/pdfOutlineStructure');
const f13='pdf-13-actions-and-annotation-properties.pdf',f74='pdf-74-standard-annotation-appearance-atlas.pdf';
const f91='pdf-91-linked-contents-pages.pdf',f97='pdf-97-standard-drawing-usage-and-user-properties.pdf';
function saveAgain(doc,name) {
  const bytes=doc.serialize(),path=join(out,name+'.pdf');
  writeFileSync(path,bytes);
  const reopened=open(name+'.pdf',readFileSync(path)).ast();
  assert.equal(reopened.model.objectReferences.unresolved.length,0);
  assert.deepEqual(compile(reopened),Buffer.from(bytes));
  return {reopened,path,digest:sha(bytes)};
}
const snapshot=(ast,page)=>annotations(ast.model,names(ast.model)).get(page)??[];
function python(code,...files) {
  return JSON.parse(execFileSync(verifier,['-c','import pikepdf as p, pymupdf as m, json, sys\n'+code,...files],{encoding:'utf8'}));
}

test('PDF-K-142 duplicate ordinary annotations, replies and popup ownership without sharing changes',()=>{
  const records=[];
  for(const [file,source,amount] of [[f13,3,3],[f74,1,12]]) {
    const doc=open(file,sample(file));
    const previous=snapshot(doc.ast(),source);
    assert.equal(previous.length,amount);
    const copy=checkedEdit(doc,{operation:'duplicatePage',pageNumber:source,position:1});
    const items=snapshot(copy,1);
    assert.equal(items.length,amount);
    assert.ok(items.every(item=>!previous.some(before=>before.id===item.id)));
    const id=items[0].id;
    const modified=checkedEdit(doc,{operation:'updateAnnotationReviewMetadata',pageNumber:1,
      annotationId:id,subject:'Copied review only'});
    function verify(ast) {
      const clone=snapshot(ast,1),original=snapshot(ast,source+1);
      assert.equal(clone[0].subject,'Copied review only');
      assert.deepEqual(original.map(a=>[a.id,a.subject,a.rect]),previous.map(a=>[a.id,a.subject,a.rect]));
      assert.deepEqual(clone.map(a=>[a.subtype,a.rect]),previous.map(a=>[a.subtype,a.rect]));
      const {pageRef,dict}=ast.pages[0];
      for(const ref of ast.model.resolve(dict.entries.Annots))
        assert.deepEqual(ast.model.resolve(ref).entries.P,pageRef);
      if(file===f13) {
        const [head,popup,reply]=ast.model.resolve(dict.entries.Annots);
        assert.deepEqual(ast.model.resolve(head).entries.Popup,popup);
        assert.deepEqual(ast.model.resolve(popup).entries.Parent,head);
        assert.deepEqual(ast.model.resolve(reply).entries.IRT,head);
      } else assert.equal(clone.find(a=>a.subtype==='Link').destination.pageNumber,3);
    }
    verify(modified);
    const {reopened,path,digest}=saveAgain(doc,'duplicate-'+source);
    verify(reopened);
    const external=python(`with p.open(sys.argv[1],attempt_recovery=False) as pdf:
 a,b=pdf.pages[0],pdf.pages[${source}]
 assert len(a.Annots)==len(b.Annots)==${amount}
 assert all(i.P.objgen==a.obj.objgen for i in a.Annots)
 assert not ({i.objgen for i in a.Annots}&{i.objgen for i in b.Annots})
 assert str(a.Annots[0].Subj)=='Copied review only'
 assert str(b.Annots[0].get('/Subj'))!='Copied review only'
 if len(a.Annots)==3:
  h,u,r=a.Annots
  assert h.Popup.objgen==u.objgen and u.Parent.objgen==r.IRT.objgen==h.objgen
print(json.dumps([i for i in m.open(sys.argv[1])[0].get_links() if i['kind']==1],default=str))`,path);
    if(file===f74) assert.equal(external[0].page,2);
    records.push({file,source,amount,digest,external,cloned:items.map(item=>item.id)});
  }
  save('duplicates',records);
});

test('PDF-K-148 direct, indirect and named destinations retain identity across reorder and reject target deletion',()=>{
  const records=[];
  for(const [file,from,needed] of [[f13,3,['link','object']],[f91,4,['named','outline']],[f97,2,['named','link']]]) {
    const doc=open(file,sample(file)),original=doc.ast();
    const collect=(ast,n)=>{
      const m=ast.model,dests=names(m);
      const flatten=items=>items.flatMap(item=>[item,...flatten(item.items??[])]);
      const links=[...annotations(m,dests).values()].flat().filter(item=>item.subtype==='Link');
      return {
        page:ast.pages[n-1].pageRef,
        names:dests.filter(v=>v.pageNumber===n).map(v=>[v.name,v.fit,v.parameters]),
        links:links.filter(v=>v.destination?.pageNumber===n).map(v=>[v.id,v.destination.fit,v.destination.parameters]),
        outlines:flatten(outline(m,dests)).filter(v=>v.pageNumber===n).map(v=>[v.id,v.title]),
        remote:links.filter(v=>['URI','GoToR','GoToE'].includes(v.action?.type)).map(v=>[v.id,v.action]),
      };
    };
    const expected=collect(original,from);
    if(file===f13) {assert.equal(expected.links.length,2);assert.ok(expected.remote.length>=2);}
    if(file===f91) {assert.equal(expected.names[0][0],'Calibration target');assert.ok(expected.outlines.length>2);}
    if(file===f97) {assert.equal(expected.names[0][0],'InspectionSheet');assert.equal(expected.links.length,1);}
    const moved=checkedEdit(doc,{operation:'movePage',pageNumber:from,position:1});
    assert.deepEqual(collect(moved,1),expected);
    let references;
    assert.throws(()=>doc.apply({operation:'deletePage',pageNumber:1}),err=>{
      references=err.references;
      return err.code==='PDF_PAGE_REFERENCED' && needed.every(kind=>references.some(r=>r.kind===kind));
    });
    assert.equal(doc.ast(),moved);
    const {reopened,digest}=saveAgain(doc,'reorder-'+from);
    assert.deepEqual(collect(reopened,1),expected);
    records.push({file,from,digest,expected,references});
  }
  save('destinations',records);
});

const fOverlap='pdf-ui-overlap-routing-20261210.pdf';
const transform={operation:'transformPageContent',scale:.75,dx:20,dy:16};
const point=(x,n)=>x*.75+(n%2?16:20);
test('PDF-K-144 transform indirect local destinations, links, fields and appearance boxes independently of page boxes',()=>{
  const records=[];
  for(const [file,pageNumber] of [[f13,3],[f91,4],[f74,1],[fOverlap,1]]) {
    const doc=open(file,sample(file));
    const initial=doc.ast();
    const before=snapshot(initial,pageNumber);
    const box=(ast)=>ast.pages[pageNumber-1].cropBox;
    const prev=read(initial,{scope:'text',page:pageNumber}).items[0];
    const transformed=checkedEdit(doc,{...transform,pageNumber});
    const verify=ast=>{
      const curr=read(ast,{scope:'text',page:pageNumber}).items[0];
      assert.deepEqual([curr.text,curr.x,curr.y],[prev.text,point(prev.x,0),point(prev.y,1)]);
      assert.ok(Math.abs(curr.width-.75*prev.width)<.001);
      assert.deepEqual(box(ast),box(initial));
      const after=snapshot(ast,pageNumber);
      assert.equal(after.length,before.length);
      for(const [i,a] of after.entries()) {
        assert.deepEqual(a.rect,before[i].rect.map(point));
        for(const k of ['quadPoints','line','vertices']) if(Array.isArray(before[i][k]) && before[i][k].every(Number.isFinite))
          assert.deepEqual(a[k],before[i][k].map(point));
        assert.deepEqual(a.appearance,before[i].appearance);
      }
      if(file===f13) {
        const links=snapshot(ast,1).filter(a=>a.destination?.pageNumber===3);
        assert.deepEqual(links.map(a=>a.destination.parameters),[[31.25,32.5,260,391],[421]]);
        assert.deepEqual(snapshot(ast,1).find(a=>a.name==='remote'),snapshot(initial,1).find(a=>a.name==='remote'));
      }
      if(file===f91) assert.deepEqual(names(ast.model)[0].parameters,[421]);
    };
    verify(transformed);
    for(const params of [{scale:0},{scale:-1},{dx:Infinity},{dy:NaN}])
      assert.throws(()=>doc.apply({operation:'batch',edits:[{...transform,pageNumber},{...transform,pageNumber,...params}]}));
    assert.equal(doc.ast(),transformed);
    const {reopened,digest,path}=saveAgain(doc,'transform-'+file.slice(4,6));
    verify(reopened);
    const external=python(`with p.open(sys.argv[1],attempt_recovery=False) as pdf:
 page=pdf.pages[${pageNumber-1}]
 assert b'0.75 0 0 0.75 20 16 cm' in page.Contents[0].read_bytes()
 assert page.Contents[-1].read_bytes().strip()==b'Q'
 result=[list(map(float,a.Rect)) for a in page.obj.get('/Annots',[])]
print(json.dumps(result))`,path);
    assert.deepEqual(external,before.map(a=>a.rect.map(point)));
    records.push({file,pageNumber,digest,external});
  }
  save('transforms',records);
});
test('PDF-K-144 Agent changes the live AST on an offset page, crop hides and never erases content',()=>setup(async ctx=>{
  const {id,path}=await ctx.open(fOverlap);
  const apply=async edit=>ctx.tool('document_edit',{id,revision:(await ctx.send('document.status',{id})).revision,
    edit:{pageNumber:1,...edit}});
  const source=sample(fOverlap);
  const text=async id=>(await ctx.query(id,'text',{page:1})).items.find(r=>r.text==='Same place');
  await apply({operation:'setPageGeometry',mediaBox:[-60,-25,510,380]});
  await apply({operation:'setPageGeometry',cropBox:[-40,-10,500,340]});
  const first=await text(id);
  assert.deepEqual([first.x,first.y],[115,236]);
  await apply(transform);
  const after=await text(id);
  assert.deepEqual([after.x,after.y],[116.25,195.5]);
  assert.deepEqual(readFileSync(path),source);
  await ctx.send('document.command',{id,direction:'undo'});
  assert.equal((await text(id)).x,115);
  await ctx.send('document.command',{id,direction:'redo'});
  assert.equal((await text(id)).x,116.25);
  await apply({operation:'setPageGeometry',cropBox:[-40,-10,500,142]});
  await ctx.send('document.save',{id});
  await ctx.send('document.discard',{id});
  const hidden=readFileSync(path);
  const hiddenTree=parse(hidden);
  const boxes=snapshot(hiddenTree,1).map(v=>v.rect);
  assert.deepEqual(boxes,Array(3).fill([68,175.75,191.75,199.75]));
  const hiddenId=(await ctx.send('document.open',{path,editor:true})).id;
  await ctx.tool('document_edit',{id:hiddenId,revision:(await ctx.send('document.status',{id:hiddenId})).revision,
    edit:{operation:'setPageGeometry',pageNumber:1,cropBox:[-40,-10,500,340]}});
  assert.equal((await text(hiddenId)).x,116.25);
  await ctx.send('document.save',{id:hiddenId});
  await ctx.send('document.discard',{id:hiddenId});
  const restored=(await ctx.send('document.open',{path,editor:true})).id;
  assert.equal((await text(restored)).y,195.5);
  writeFileSync(join(out,'cropped.pdf'),hidden);
  writeFileSync(join(out,'revealed.pdf'),readFileSync(path));
  const result=python(`a=m.open(sys.argv[1]);b=m.open(sys.argv[2])
assert 'Same place' not in a[0].get_text() and 'Same place' in b[0].get_text()
with p.open(sys.argv[1],attempt_recovery=False) as x, p.open(sys.argv[2],attempt_recovery=False) as y:
 xpage=x.pages[0];ypage=y.pages[0]
 assert list(map(float,ypage.mediabox))==[-60,-25,510,380]
 assert list(map(float,ypage.cropbox))==[-40,-10,500,340]
 assert [s.read_bytes() for s in xpage.Contents]==[s.read_bytes() for s in ypage.Contents]
print(json.dumps([list(b[0].search_for('Same place')[0]),list(b[0].get_links()[0]['from'])]))`,join(out,'cropped.pdf'),path);
  assert.ok(result[0][0]>=result[1][0] && result[0][2]<=result[1][2]);
  save('offset',{source:sha(source),hidden:sha(hidden),restored:sha(readFileSync(path)),boxes,result});
}));
