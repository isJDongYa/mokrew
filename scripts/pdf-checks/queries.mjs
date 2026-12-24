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
import { engine, out, parse, read, sample, save, setup, sha, verifier } from './support/runtime.mjs';
import test from 'node:test';
import assert from 'node:assert/strict';
import { execFileSync } from 'node:child_process';
import { readFileSync } from 'node:fs';
import { join } from 'node:path';

const nested='pdf-core-mokrew-k132-nested-shared-20261214-4b9f.pdf';
const mixed='pdf-core-mokrew-k106-reading-order-20261214-1c86.pdf';
const sensitive='pdf-core-mokrew-k028-password-widgets-20261214-c82a.pdf';
const pages='pdf-91-linked-contents-pages.pdf';
const actions='pdf-13-actions-and-annotation-properties.pdf';
const ruled='pdf-71-native-free-path-source.pdf';
const headings='pdf-67-native-accessible-reading.pdf';
const fields='pdf-14-form-tree-and-validation.pdf';
const {createPdfPreviewDocumentSourceFromAst:viewer}=await engine('pdfEngine');

test('PDF-K-026 headings and evidence, conflicts and non-grid fragments do not become column data',()=>setup(async ctx=>{
  const {id}=await ctx.open(headings);
  const heading=(await ctx.query(id,'paragraphs',{page:1,regions:'all'})).items[0];
  assert.deepEqual([heading.role,heading.headingLevel,heading.text,heading.confidence,heading.region.reason],
    ['H1',1,'Harbor shipment','authored','structure']);
  const {nodeId}=heading.parts[0].selection;
  assert.equal((await ctx.query(id,'node',{nodeId})).node.nodeId,nodeId);
  const {id:conflict}=await ctx.open(mixed);
  const group=(await ctx.query(conflict,'paragraphs',{page:4})).items;
  assert.deepEqual(group.map(g=>g.text),['TOP','TWIN','BOTTOM','ORPHAN']);
  assert.ok(group.every(g=>g.confidence==='low' && g.assessment.reason==='conflicting-tags' && g.assessment.candidates.length));
  const tables=async opts=>ctx.query(conflict,'tables',{page:4,...opts});
  const guessed=await tables({limit:2});
  assert.deepEqual(guessed.items,[]);
  assert.deepEqual(guessed.fragments.map(f=>f.text),['TOP','TWIN']);
  assert.ok(guessed.moreFragments && guessed.fragments.every(f=>f.readOnly && !f.editTarget && f.reason==='no-reliable-grid'));
  const target=guessed.fragments[1];
  assert.deepEqual((await tables({rect:target.rect})).fragments,[target]);
  assert.deepEqual((await tables({nodeId:target.selection.nodeId})).fragments,[target]);
  assert.equal((await tables({tableColumn:3})).fragments,undefined);
  const {scope,...range}=guessed.fragmentQuery;
  assert.deepEqual((await ctx.query(conflict,scope,range)).items.map(g=>g.text),group.map(g=>g.text));
  save('uncertain',{headings,heading,mixed,guessed,candidates:group.map(g=>g.assessment)});
}));

test('PDF-K-027 nested calls, source boundaries, clipped path and current permissions',()=>setup(async ctx=>{
  const {id}=await ctx.open(nested);
  const objects=opts=>ctx.query(id,'objects',{page:1,editHints:true,...opts});
  const result=await objects();
  const forms=result.items.filter(r=>r.type==='form');
  const children=forms.filter(r=>r.item.source.formObjectNumber===10);
  const parents=forms.filter(r=>r.item.source.formObjectNumber===9);
  const images=result.items.filter(r=>r.type==='image'&&r.item.formPath);
  assert.deepEqual([parents.length,children.length,images.length],[2,2,2]);
  assert.notEqual(children[0].occurrenceId,children[1].occurrenceId);
  for(const [i,row] of children.entries()){
    const source=row.item.source;
    assert.equal(source.formPath.calls[0].nodeId,parents[i].item.source.nodeId);
    assert.deepEqual(images[i].item.formPath.calls.map(c=>c.nodeId),[parents[i].item.source.nodeId,source.nodeId]);
    assert.deepEqual(row.rect,images[i].rect);
    assert.equal(row.reason,'nested-form-content');
    assert.deepEqual(row.editing,{
      actions:[{edit:{operation:'transformFormInstance',documentId:id,revision:0,pageId:row.pageId,
        pageNumber:1,target:source},required:['pageTransform']}],
      constraints:{scope:'instance',occurrenceId:row.occurrenceId},
    });
    assert.deepEqual(images[i].editing.actions.map(a=>a.edit.operation),['replaceImageOccurrence']);
    assert.equal((await ctx.query(id,'node',{nodeId:source.nodeId})).node.operator,'Do');
  }
  const clipped=await objects({rect:[245.5,110,250,118]});
  assert.deepEqual(clipped.items.map(r=>r.occurrenceId),[parents[1].occurrenceId]);
  const source=await ctx.open(ruled);
  const paths=(await ctx.query(source.id,'objects',{page:1,editHints:true})).items;
  const cut=paths.find(r=>r.boundary==='clip-bounds');
  assert.deepEqual(cut.originalBounds,[20,30,210,135]);
  assert.deepEqual(cut.rect,[35,54,150,126]);
  assert.ok(!(await ctx.query(source.id,'objects',{page:1,rect:[160,65,167,72]})).items.some(r=>r.occurrenceId===cut.occurrenceId));
  assert.equal(cut.editing.constraints.moveDenied,'not-isolated-path');
  const snapshot=read(parse(sample(nested)),{scope:'objects',page:1,editHints:true},{readOnly:true});
  assert.ok(snapshot.items.every(r=>r.readOnly && r.reason==='read-only' && r.editing.actions.length===0));
  const edit={...children[0].editing.actions[0].edit,pageTransform:[1,0,0,1,3,-2]};
  const {revision}=await ctx.send('document.status',{id});
  const apply=edit=>ctx.send('document.pdfEdit',{id,revision,edit});
  const stale=structuredClone(edit);
  stale.target.formPath.calls[0].revision++;
  await assert.rejects(apply(stale),/调用路径|stale/);
  await apply(edit);
  const moved=(await objects()).items.filter(r=>r.type==='image' && r.item.formPath);
  // The inner box moves down two units. Its parent's lower edge clips the first unit.
  assert.deepEqual(images[0].rect,[25,104,85,144]);
  assert.equal(parents[0].rect[1],103);
  assert.deepEqual(moved.map(row=>row.rect),[[28,103,88,142],images[1].rect]);
  save('instances',{nested,ruled,images:images.map(i=>i.item.formPath),children,cut});
}));

test('PDF-K-028 values, widget appearance, outline, inert links and replies from one authorized snapshot',()=>setup(async ctx=>{
  const {id,path}=await ctx.open(actions);
  const status=await ctx.send('document.status',{id});
  const field=(await ctx.query(id,'fields')).items.find(f=>f.name==='Inspection');
  assert.deepEqual([field.value,field.defaultValue],['Verified','Pending']);
  const all=(await ctx.query(id,'annotations',{lastPage:3})).items.map(r=>r.annotation);
  const kinds=all.flatMap(a=>a.action?[a.action.type]:[]);
  for(const kind of ['Launch','SubmitForm','URI','JavaScript','GoTo','GoToR','GoToE'])assert.ok(kinds.includes(kind));
  assert.equal(all.find(a=>a.name==='local').destination.pageNumber,3);
  assert.equal(all.find(a=>a.name==='trace-a-reply').inReplyToRef,all.find(a=>a.name==='trace-a-001').ref);
  const [file]=(await ctx.query(id,'attachments')).items;
  assert.equal(file.filename,'annex.pdf');
  assert.equal(file.size,1717);
  assert.ok(!file.base64 && !file.bytes && !file.data);
  assert.deepEqual(await ctx.send('document.status',{id}),status);
  assert.equal(sha(readFileSync(path)),sha(sample(actions)));
  const nav=await ctx.open(pages);
  const [outline]=(await ctx.query(nav.id,'outline')).items;
  assert.equal(outline.title,'港口巡检');
  assert.deepEqual([outline.items[0].title,outline.items[0].pageNumber],['Gate checkpoint 01',2]);
  const normal=await ctx.open(fields);
  const [station]=(await ctx.query(normal.id,'fields')).items;
  assert.equal(station.widgets[0].appearance.normal[0].ref,'6:0');
  save('navigation',{actions,pages,fields,field,kinds,file,outline,station});
}));

test('PDF-K-028 password summary omits inherited, rich and widget values. Search and default appearance cannot reveal them',()=>setup(async ctx=>{
  const {id,path}=await ctx.open(sensitive);
  const initial=await ctx.send('document.status',{id});
  const report={};
  for(const scope of ['overview','text','text-sources','paragraphs','tables','search','fields','annotations','objects']) {
    const q=await ctx.query(id,scope,scope==='search'?{query:'PRIVATE'}:scope==='fields'?{editHints:true}:{});
    assert.doesNotMatch(JSON.stringify(q),/PRIVATE_/);
    report[scope]=q.items?.length;
    if(scope==='search')assert.deepEqual(q.items,[]);
    if(scope==='text')assert.deepEqual(q.items.map(i=>i.text),['verified']);
    if(scope==='fields'){
      const [parent,child,other]=q.items;
      assert.ok(parent.masked && child.masked && child.widgets[0].masked);
      assert.equal(child.parentRef,parent.ref);
      assert.equal(child.editing.reason,'sensitive-field');
      assert.deepEqual(child.editing.actions,[]);
      assert.deepEqual([other.value,other.defaultValue],['verified','pending']);
    }
  }
  assert.deepEqual(await ctx.send('document.status',{id}),initial);
  assert.equal(sha(readFileSync(path)),sha(sample(sensitive)));
  const ast=parse(sample(sensitive));
  const preview=await viewer(sensitive,ast).createPreviewSnapshot((_,id)=>id);
  assert.deepEqual(preview.pages[0].textItems.map(r=>r.text),['*'.repeat(15),'verified']);
  const stale=join(out,'stale-appearance.pdf');
  execFileSync(verifier,['-c',`import pikepdf as p,sys
with p.open(sys.argv[1]) as pdf:
 widget=pdf.pages[0].Annots[0]
 stream=pdf.make_stream(b'BT /Helv 10 Tf 2 6 Td (PRIVATE_AP) Tj ET')
 stream.update(p.Dictionary(Type=p.Name.XObject,Subtype=p.Name.Form,BBox=p.Array([0,0,110,24]),Resources=pdf.Root.AcroForm.DR))
 widget.AP=p.Dictionary(N=stream)
 pdf.save(sys.argv[2])`,path,stale]);
  const authored=parse(readFileSync(stale));
  for(const scope of ['text','annotations','paragraphs','tables','objects','fields'])
    assert.doesNotMatch(JSON.stringify(read(authored,{scope})),/PRIVATE_/);
  save('protected-summary',{sensitive,report,source:sha(sample(sensitive)),stale:sha(readFileSync(stale))});
}));
