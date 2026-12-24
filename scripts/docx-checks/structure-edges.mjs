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
import { documentCheck, installed } from '../document-check.mjs';
import assert from 'node:assert/strict';
import { readFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { test } from 'node:test';
import {unzipSync,zipSync,strFromU8,strToU8} from 'fflate';
import {createHash} from 'node:crypto';

const checkFiles = documentCheck('docx', 'structure-edges');
const { createDocxDocumentSession: open } = await installed('growth.document.docx/dist/engine/docxRuntime/session.js');
const { readDocxAgentView } = await installed('growth.document.docx/dist/engine/docxRuntime/ast/agentView.js');

const input = checkFiles.fixtures;
const output = checkFiles.output;
function artifact(name, value) {

  writeFileSync(join(output, name), name.endsWith('.json') ? JSON.stringify(value, null, 2) : value);
}
function* elements(node, name) {
  if (node.name?.localName === name) yield node;
  for (const child of node.children ?? []) yield* elements(child, name);
}
function* paragraphs(blocks) {
  for (const block of blocks) {
    if (block.type === 'paragraph') yield block;
    for (const row of block.rows ?? []) for (const cell of row.cells) yield* paragraphs(cell.blocks);
  }
}
const query = (session, selector, key) => readDocxAgentView(session.ast(), selector, key).word;
const text = (session, id) => query(session, {scope:'paragraph', id}).text;

const fixture = name => readFileSync(join(input,name));
const load = name => open(name,fixture(name));
const getParagraphs = s => Array.from(paragraphs(s.ast().word.blocks));
const short = 'docx-04-multilingual-formatting.docx';
const grid = 'docx-43-east-canal-shift-register.docx';
function roundTrip(s,name,inspect) {
  const after=s.ast();
  inspect(s);
  assert.equal(s.undo(),true);
  assert.notStrictEqual(s.ast(),after);
  assert.equal(s.redo(),true);
  assert.strictEqual(s.ast(),after);
  inspect(s);
  const bytes=s.save();
  assert.equal(s.state().dirty,false);
  s.close();
  artifact(name,bytes);
  const cold=open(name,bytes);
  try { inspect(cold) } finally { cold.close() }
  return bytes;
}
const { patchWordProjection } = await installed('growth.document.docx/dist/ui/word/word-paragraph-update.js');
const hash=obj=>createHash('sha256').update(JSON.stringify(obj)).digest('hex');
const sections='docx-11-section-caret.docx';
const reservoir='docx-20-reservoir-table-register.docx';
const edit=(p,startOffset,endOffset,text)=>({kind:'word.editTextSelection',paragraphId:p.id,startOffset,endOffset,text});
const picture=(p,offset)=>({kind:'word.insertImage',paragraphId:p.id,offset,fileName:'test-route.png',mimeType:'image/png',
  width:32,height:18,base64:fixture('docx-72-berth-route.png').toString('base64')});
const nextId='word:para:71310009';
const split=(p,i)=>({kind:'word.splitAtSelection',paragraphId:p.id,startOffset:i,endOffset:i,newParagraphId:nextId});
const joinParagraphs=p=>({kind:'word.joinParagraphs',paragraphId:p.id,nextParagraphId:nextId});
const blocks=s=>s.ast().word.blocks;
const native=(s,kind)=>Array.from(elements(s.ast().mainPart.tree,kind));
const tableOf=s=>blocks(s).find(b=>b.rows);
function checkpoint(s,command) {
  const before=s.ast();
  const receipt=s.apply(command);
  assert.equal(receipt.changed,true);
  const after=s.ast();
  assert.equal(s.undo(),true);
  assert.strictEqual(s.ast(),before);
  assert.equal(s.redo(),true);
  assert.strictEqual(s.ast(),after);
  return receipt;
}
function denied(s,command,reason) {
  const before=s.ast(), state=s.state();
  assert.throws(()=>s.apply(command),reason);
  assert.strictEqual(s.ast(),before);
  assert.deepEqual(s.state(),state);
}

test('DOCX-K-042/248 paragraph-only transport equals a full AST projection for body and table edits',()=>{
  const stats=[];
  for(const [name,cell] of [[grid,true],['docx-32-river-gate-asset-register.docx',false],[short,false]]) {
    const s=load(name), p=cell?tableOf(s).rows[1].cells[0].blocks[0]:blocks(s).find(b=>b.type==='paragraph'&&b.text.length>5&&b.outlineLevel===undefined);
    const before=s.preview(), digest=hash(before), old=s.ast();
    const command=edit(p,2,2,'汉A'), change={...s.apply(command,{wordParagraphUpdate:true}),documentId:'document'};
    assert.ok(change.paragraphUpdate);
    const apply=(next=change,version=0,id=p.id)=>patchWordProjection(before,'document',version,1,id,next);
    const projected=apply();
    assert.ok(projected);
    assert.equal(hash(projected),hash(s.preview()));
    assert.equal(hash(before),digest);
    assert.strictEqual(old.word.sections,s.ast().word.sections);
    assert.strictEqual(projected.word.sections,before.word.sections);
    assert.strictEqual(projected.word.styles,before.word.styles);
    assert.strictEqual(projected.word.blocks.at(-1),before.word.blocks.at(-1));
    assert.equal(apply({...change,documentId:'foreign'}),undefined);
    assert.equal(apply(change,1),undefined);
    assert.equal(apply(change,0,'unknown'),undefined);
    assert.equal(apply({...change,paragraphUpdate:{...change.paragraphUpdate,path:[0,'__proto__',0]}}),undefined);
    const bytes=Buffer.byteLength(JSON.stringify(change.paragraphUpdate)),full=Buffer.byteLength(JSON.stringify(before));
    assert.ok(bytes*100<full);
    stats.push({name,cell,bytes,full,path:change.paragraphUpdate.path});
    const structure=s.apply({kind:'word.insertParagraph',text:'整稿刷新'},{wordParagraphUpdate:true});
    assert.equal(structure.paragraphUpdate,undefined);
    s.undo();
    roundTrip(s,'incremental-'+name,doc=>assert.equal(text(doc,p.id),p.text.slice(0,2)+'汉A'+p.text.slice(2)));
  }
  artifact('projection-parity.json',stats);
});

test('DOCX-K-079/131 both ends of each section retain geometry, header targets and anchored pictures',()=>{
  const summary=[];
  function properties(s){
    return s.ast().word.sections.map(sec=>({page:sec.pageLayout,
      targets:[...sec.headers,...sec.footers].map(st=>[st.partPath,st.type,st.inherited])}));
  }
  for(const index of [0,4,5,8])for(const edge of ['first','middle','last']){
    const s=load(sections);
    if(index===4) s.apply(picture(blocks(s)[index],4));
    const p=blocks(s)[index],offset=edge==='first'?0:edge==='last'?p.text.length:Math.floor(p.text.length/2);
    const initial=properties(s), ids=()=>native(s,'docPr').map(node=>node.attributes.find(a=>a.name.localName==='id')?.value);
    const anchors=ids(), runs=p.runs.map(run=>run.image?.drawingId).filter(Boolean);
    if(index===4)assert.equal(runs.length,1);
    const interval=doc=>doc.ast().word.sections.map(sec=>[sec.startBlockIndex,sec.endBlockIndex]);
    const old=interval(s), boundary=old[0][1]+Number(index<old[0][1]);
    checkpoint(s,split(p,offset));
    assert.deepEqual(interval(s),[[0,boundary],[boundary,old[1][1]+1]]);
    assert.equal(text(s,p.id),p.text.slice(0,offset));
    assert.equal(text(s,nextId),p.text.slice(offset));
    assert.deepEqual(properties(s),initial);
    assert.deepEqual(ids(),anchors);
    checkpoint(s,joinParagraphs(p));
    const check=doc=>{
      const restored=blocks(doc)[index];
      assert.equal(restored.text,p.text);
      assert.equal(restored.styleId,p.styleId);
      assert.deepEqual(restored.paragraphFormat,p.paragraphFormat);
      assert.deepEqual(restored.runs.map(run=>run.image?.drawingId).filter(Boolean),runs);
      assert.deepEqual(interval(doc),old);
      assert.deepEqual(properties(doc),initial);
      assert.equal(native(doc,'sectPr').length,2);
    };
    roundTrip(s,'k131-'+index+'-'+edge+'.docx',check);
    summary.push({index,edge,offset,old,boundary,anchors});
  }
  artifact('sections.json',summary);
});

test('DOCX-K-100 paragraph, line and page breaks have distinct native forms',()=>{
  const cases=[
    [short,'heading',s=>getParagraphs(s).find(p=>p.outlineLevel===0)],
    [short,'list',s=>getParagraphs(s).find(p=>p.numberingId)],
    [reservoir,'empty-cell',s=>getParagraphs(s).find(p=>!p.text)],
    [sections,'last',s=>blocks(s).at(-1)],
  ];
  for(const [name,kind,select] of cases){
    const s=load(name),p=select(s),i=kind==='list'?2:p.text.length, n=native(s,'p').length, b=native(s,'br').length;
    checkpoint(s,split(p,i));
    assert.equal(native(s,'p').length,n+1);
    assert.equal(native(s,'br').length,b);
    checkpoint(s,joinParagraphs(p));
    assert.equal(text(s,p.id),p.text);
    checkpoint(s,edit(p,i,i,'\n'));
    assert.equal(native(s,'p').length,n);
    assert.equal(native(s,'br').length,b+1);
    const updated=getParagraphs(s).find(b=>b.id===p.id);
    assert.ok(updated.runs.some(run=>run.break?.kind==='line'));
    checkpoint(s,edit(p,i,i+1,''));
    roundTrip(s,'k100-'+kind+'.docx',doc=>{
      assert.equal(native(doc,'p').length,n);
      assert.equal(native(doc,'br').length,b);
      const restored=select(doc);
      assert.equal(restored.text,p.text);
      assert.equal(restored.numberingId,p.numberingId);
      assert.equal(restored.styleId,p.styleId);
    });
  }
  const s=load(short), p=getParagraphs(s)[7], b=native(s,'br').length;
  for(const offset of [1,2]) checkpoint(s,{kind:'word.insertHardBreak',paragraphId:p.id,offset,breakType:'page'});
  const breaks=doc=>getParagraphs(doc)[7].runs.filter(run=>run.break?.kind==='page');
  assert.equal(breaks(s).length,2);
  assert.equal(native(s,'br').length,b+2);
  for(const ordinal of [1,0])checkpoint(s,{kind:'word.deleteHardBreak',paragraphId:p.id,breakType:'page',ordinal});
  roundTrip(s,'k100-page-breaks.docx',doc=>{
    assert.equal(breaks(doc).length,0);
    assert.equal(text(doc,p.id),p.text);
    assert.equal(native(doc,'br').length,b);
  });
});

test('DOCX-K-101 cross-table deletion requires the entire exact intervening table',()=>{
  const s=load(grid), [,a,t,b]=blocks(s);
  const command=ids=>({kind:'document.batch',commands:[edit(a,4,a.text.length,''),edit(b,0,3,''),
    {...joinParagraphs(a),nextParagraphId:b.id,deleteTableIds:ids}]});
  for(const ids of [[],undefined,['wrong'],[t.id,t.id]])denied(s,command(ids),/table|adjacent|editable/u);
  const before=s.ast(),receipt=checkpoint(s,command([t.id]));
  assert.ok(receipt.changedNodeIds.includes(t.meta.nodeId));
  assert.ok(s.undo());
  assert.strictEqual(s.ast(),before);
  assert.ok(s.redo());
  roundTrip(s,'k101-deleted.docx',doc=>{
    assert.equal(text(doc,a.id),a.text.slice(0,4)+b.text.slice(3));
    assert.equal(native(doc,'tbl').length,0);
    assert.equal(native(doc,'sectPr').length,1);
  });
  const unsafe=load(grid);
  unsafe.apply(picture(tableOf(unsafe).rows[1].cells[0].blocks[0],1));
  denied(unsafe,command([t.id]),/protected|changed/u);
  unsafe.close();
});

function checkGrid(s,t) {
  assert.ok(t.rows.length && t.columnWidths.length);
  const previous=new Map(),seen=new Set();
  for(let column=1;column<=t.columnWidths.length;column++){
    const view=query(s,{scope:'table',id:t.id,column,limit:100});
    assert.equal(view.gridIssues,undefined);
    assert.equal(view.items.length,t.rows.length);
    for(const [i,row] of t.rows.entries()){
      const physical=row.cells.filter(c=>column>c.gridColumnIndex && column<=c.gridColumnIndex+(c.colSpan??1));
      const observed=view.items[i].cells;
      assert.ok(physical.length<=1);
      assert.deepEqual(observed.map(c=>c.id),physical.map(c=>c.id));
      const [cell]=physical;
      if(!cell){
        assert.ok(column<=(row.gridBefore??0)||column>t.columnWidths.length-(row.gridAfter??0));
        previous.delete(column);
        continue;
      }
      assert.equal(observed[0].column,cell.gridColumnIndex+1);
      if(cell.verticalMerge!=='continue') previous.set(column,cell.id);
      assert.equal(observed[0].masterCellId,previous.get(column));
      seen.add(cell.id);
    }
  }
  assert.equal(seen.size,t.rows.reduce((sum,r)=>sum+r.cells.length,0));
}
test('DOCX-K-143 every logical coordinate, omitted cells, nested table and orphan continuations',()=>{
  const original=load(reservoir), checked=[];
  function visit(items) {
    for(const t of items.filter(b=>b.rows)) {
      checkGrid(original,t);
      checked.push(t.id);
      for(const row of t.rows)for(const cell of row.cells)visit(cell.blocks);
    }
  }
  visit(blocks(original));
  assert.equal(checked.length,3);
  original.close();
  const source=unzipSync(fixture(grid));
  const key='word/document.xml';
  source[key]=strToU8(strFromU8(source[key]).replace('</w:tcPr>','<w:vMerge/></w:tcPr>'));
  const damaged=open('orphan.docx',zipSync(source)),t=tableOf(damaged);
  const report=query(damaged,{scope:'table',id:t.id,column:1});
  assert.deepEqual(report.gridIssues,[{tableId:t.id,cellId:t.rows[0].cells[0].id,row:1,column:1,reason:'orphan-continuation'}]);
  denied(damaged,{kind:'word.deleteTableRow',tableId:t.id,rowId:t.rows[0].id},{code:'docx-invalid-table-grid'});
  checkpoint(damaged,edit(blocks(damaged)[0],0,0,'无关段落'));
  roundTrip(damaged,'k143-unchanged-merge.docx',d=>{
    assert.equal(query(d,{scope:'table',id:tableOf(d).id}).gridIssues[0].reason,'orphan-continuation');
  });
  artifact('grid-integrity.json',{checked,issues:report.gridIssues});
});
function rectangle(t) {
  const cells=t.rows.slice(1,3).flatMap(r=>r.cells.slice(0,2)),cellIds=cells.map(c=>c.id);
  return {kind:'word.mergeTableCells',tableId:t.id,startCellId:cellIds[0],endCellId:cellIds.at(-1),cellIds};
}
test('DOCX-K-147 atomic insert and delete before, inside and after a merge',()=>{
  for(const axis of ['row','column'])for(const zone of ['before','inside','after']){
    const s=load(grid),merge=rectangle(tableOf(s));
    checkpoint(s,merge);
    const t=tableOf(s),tableId=t.id;
    const words=table=>table.rows.flatMap(r=>r.cells.flatMap(c=>Array.from(paragraphs(c.blocks),p=>p.text))).filter(Boolean);
    const original=words(t), old=t.rows.map(r=>r.cells.map(c=>c.id));
    const at=zone==='before'?1:zone==='inside'?2:3;
    const index=at-1;
    const insert=axis==='row'
      ? {kind:'word.insertTableRow',tableId,referenceRowId:t.rows[index].id,position:'after'}
      : {kind:'word.insertTableColumn',tableId,referenceCellId:t.rows[0].cells[index-1]?.id??t.rows[0].cells[0].id,gridOffset:index?1:0};
    checkpoint(s,insert);
    const expanded=tableOf(s);
    checkGrid(s,expanded);
    assert.equal(expanded.rows.length,t.rows.length+Number(axis==='row'));
    assert.equal(expanded.columnWidths.length,t.columnWidths.length+Number(axis==='column'));
    assert.deepEqual(words(expanded),original);
    assert.equal(expanded.rows[1+(axis==='row'&&zone==='before'?1:0)].cells.find(c=>c.id===merge.startCellId).colSpan,
      axis==='column'&&zone==='inside'?3:2);
    const remove=axis==='row'
      ? {kind:'word.deleteTableRow',tableId,rowId:expanded.rows[at].id}
      : {kind:'word.deleteTableColumn',tableId,cellId:expanded.rows[0].cells[index].id};
    checkpoint(s,remove);
    roundTrip(s,'k147-'+axis+'-'+zone+'.docx',doc=>{
      const restored=tableOf(doc);
      checkGrid(doc,restored);
      assert.deepEqual(words(restored),original);
      assert.deepEqual(restored.rows.map(r=>r.cells.map(c=>c.id)),old);
    });
  }
});
test('DOCX-K-148 merge and split keep all four rich cell contents and reject a missing corner',()=>{
  const s=load(grid),t=tableOf(s),merge=rectangle(t);
  const ps=t.rows.slice(1,3).flatMap(r=>r.cells.slice(0,2)).map(c=>c.blocks[0]);
  for(const [index,format] of [{bold:true},{italic:true}].entries()){
    const p=ps[index];
    s.apply({kind:'word.setRunFormat',paragraphId:p.id,startOffset:0,endOffset:1,format});
  }
  s.apply(picture(ps[2],1));
  const validate=doc=>{
    const current=tableOf(doc);
    checkGrid(doc,current);
    const values=Array.from(paragraphs([current])).filter(p=>ps.some(item=>item.id===p.id));
    assert.deepEqual(values.map(p=>p.text),ps.map(p=>p.text));
    assert.equal(values[0].runs[0].bold,true);
    assert.equal(values[1].runs[0].italic,true);
    assert.equal(values[2].runs.filter(r=>r.image).length,1);
    assert.equal(native(doc,'drawing').length,1);
  };
  denied(s,{...merge,cellIds:merge.cellIds.slice(0,3)},{code:'docx-nonrectangular-selection'});
  checkpoint(s,merge);
  validate(s);
  const rows=query(s,{scope:'table',id:t.id,column:2}).items;
  assert.equal(rows[1].cells[0].rowSpan,2);
  assert.equal(rows[2].cells[0].masterCellId,merge.startCellId);
  checkpoint(s,{kind:'word.splitTableCell',tableId:t.id,cellId:merge.startCellId});
  roundTrip(s,'k148-picture.docx',doc=>{
    validate(doc);
    assert.ok(tableOf(doc).rows.every(r=>r.cells.length===3));
  });
});

test('DOCX-K-100/248 typing on both sides of a page break retains its native run',()=>{
  const name='docx-08-long-document-breaks.docx',s=load(name);
  const id='word:para:E0000043', source=blocks(s).find(p=>p.id===id);
  const marker=doc=>native(doc,'p')[67].children.find(run=>run.children?.some(t=>t.name?.localName==='br'));
  const original=marker(s);
  assert.ok(original && Object.isFrozen(original));
  let expected=source.text;
  for(let i=0;i<100;i++){
    const index=i%2 ? expected.indexOf('\n')+2 : 1;
    const c=i%2?'A':'汉';
    s.apply({...edit(source,index,index,c),expectedLength:expected.length});
    expected=expected.slice(0,index)+c+expected.slice(index);
    assert.equal(text(s,id),expected);
    assert.strictEqual(marker(s),original);
  }
  checkpoint(s,edit(source,expected.indexOf('\n'),expected.indexOf('\n'),'边界'));
  expected=expected.replace('\n','边界\n');
  roundTrip(s,'k248-retain-break.docx',doc=>{
    assert.equal(text(doc,id),expected);
    assert.equal(hash(marker(doc)),hash(original));
  });
});

const drawing = s=>query(s,{scope:'drawings',id:'1'}).item;
const modifyPicture = change=>({kind:'word.setImageProperties',drawingId:'1',...change});
test('DOCX-K-158 from floating to inline and back after an insertion restores authored positioning and wrapping',async()=>{
  const name='docx-24-gantry-clearance-anchors.docx',s=load(name);
  const initial=drawing(s),sourceValidation=await s.validateSchema();
  assert.deepEqual(sourceValidation.issues.map(x=>[x.part,x.xpath]),[['word/settings.xml','/w:settings/w:zoom']]);
  const paragraph=doc=>blocks(doc).find(p=>p.id===initial.paragraphId);
  const p=paragraph(s);
  const images=doc=>paragraph(doc).runs.filter(r=>r.image?.drawingId==='1');
  const original=unzipSync(fixture(name));
  checkpoint(s,modifyPicture({placement:'inline'}));
  assert.equal(drawing(s).placement,'inline');
  assert.equal(drawing(s).anchor,undefined);
  const inlineBytes=s.saveAs('k158-inline.docx');
  const inline=unzipSync(inlineBytes);
  assert.ok(!strFromU8(inline['word/document.xml']).includes('formerAnchor'));
  const check=open(name,inlineBytes);
  assert.equal(drawing(check).placement,'inline');
  check.close();
  checkpoint(s,{...edit(p,0,0,'新前缀'),beforeInlinePictureId:'1',expectedLength:p.text.length});
  assert.equal(paragraph(s).runs[1].image.drawingId,'1');
  checkpoint(s,modifyPicture({width:201}));
  checkpoint(s,modifyPicture({placement:'floating'}));
  assert.deepEqual(drawing(s).anchor,initial.anchor);
  assert.deepEqual(await s.validateSchema(),sourceValidation);
  artifact('k158-source-schema.json',sourceValidation);
  roundTrip(s,'k158-conversion.docx',doc=>{
    assert.equal(images(doc).length,1);
    assert.equal(paragraph(doc).text,'新前缀'+p.text);
    assert.deepEqual(drawing(doc),{...initial,width:201,startOffset:initial.startOffset+3,endOffset:initial.endOffset+3});
    const out=unzipSync(doc.saveAs('inspect.docx'));
    for(const path of ['word/_rels/document.xml.rels',initial.resourceId])assert.deepEqual(out[path],original[path]);
  });
});

test('DOCX-K-158 dormant wrapping belongs to the live picture, separate from its file projection',()=>{
  const name='docx-24-gantry-clearance-anchors.docx',s=load(name);
  const outline=drawing(s).anchor.polygon;
  assert.ok(outline.points.length>3);
  const pictures=word=>[
    ...word.blocks.filter(b=>b.type==='image' && b.drawingId==='1'),
    ...Array.from(paragraphs(word.blocks)).flatMap(p=>p.runs.map(r=>r.image).filter(i=>i?.drawingId==='1')),
  ];
  const check=(doc,available)=>{
    const content=pictures(doc.ast().word);
    assert.equal(content.length,2);
    for(const image of content) assert.ok(!Object.hasOwn(image,'savedWrapOutline'));
    const controls=pictures(doc.preview().word);
    assert.equal(controls.length,2);
    for(const image of controls) assert.ok(!Object.hasOwn(image,'savedWrapOutline'));
    assert.deepEqual(doc.preview().wordEditHints,available ? {restorableBodyOutlines:['1']} : undefined);
  };
  for(const change of [{placement:'inline'},{wrap:'square'},{wrap:'top-bottom'}]){
    checkpoint(s,modifyPicture(change));
    check(s,true);
    const file=s.saveAs('k158-dormant.docx');
    const cold=open(name,file);
    assert.deepEqual(pictures(cold.ast().word),pictures(s.ast().word));
    assert.deepEqual(drawing(cold),drawing(s));
    const word=doc=>JSON.parse(JSON.stringify(doc.preview().word,(k,v)=>k==='sourceSpan'?undefined:v));
    assert.deepEqual(word(cold),word(s));
    check(cold,false);
    check(s,true);
    cold.close();
    checkpoint(s,modifyPicture(change.placement ? {placement:'floating'} : {wrap:'tight'}));
    assert.deepEqual(drawing(s).anchor.polygon,outline);
    check(s,false);
  }
  s.close();
});

const register='docx-40-field-register.docx';
test('DOCX-K-177 nested instruction results do not displace either visible field boundary',()=>{
  const input=unzipSync(fixture(register)),key='word/document.xml';
  const src=strFromU8(input[key]);
  const custom=src.replace('PressureStage','PressureStage   \\Unknown');
  assert.notEqual(custom,src);
  input[key]=strToU8(custom);
  const s=open(register,zipSync(input)),id='word:para:E000002B';
  const field=doc=>query(doc,{scope:'fields',id:'word:field:36'});
  const p=()=>blocks(s).find(p=>p.id===id);
  const desc=doc=>['instrText','fldChar','fldSimple'].map(type=>hash(native(doc,type)));
  const before=desc(s);
  const original=field(s);
  assert.deepEqual(original.items,['word:field:35']);
  assert.match(original.field.code,/Unknown/u);
  assert.equal(original.field.result,'Pending');
  const at=(pos,value)=>({...edit(p(),pos,pos,value),expectedLength:p().text.length});
  checkpoint(s,at(p().text.length,'尾'));
  checkpoint(s,at('Conditional: '.length,'首'));
  denied(s,at(p().text.indexOf('Pending')+1,'坏'),/beside the object/u);
  denied(s,{...at(0,'过期'),expectedLength:0},/paper positions/u);
  roundTrip(s,'k177-field-boundaries.docx',doc=>{
    assert.equal(text(doc,id),'Conditional: 首Pending尾');
    assert.deepEqual(desc(doc),before);
    assert.deepEqual(field(doc).syntax,original.syntax);
    assert.equal(field(doc).field.code,original.field.code);
  });
  input[key]=strToU8(custom.replace(/(Conditional:[\s\S]*?)<w:fldChar w:fldCharType="end"\/>/u,'$1'));
  assert.notEqual(strFromU8(input[key]),custom);
  const broken=open(register,zipSync(input));
  assert.match(text(broken,'word:para:E0000038'),/^Handover note/u);
  broken.close();
});

test('DOCX-K-178 queries and field layout probes never publish changes and locked fields survive explicit refresh',()=>{
  const s=load(register), original=s.ast(),state=s.state();
  const command={kind:'word.refreshFields',now:'2026-12-02T08:14:16Z',
    pagination:{count:3,paragraphs:Object.fromEntries(blocks(s).filter(b=>b.id).map(b=>[b.id,
      {label:b.text?.startsWith('Reserve record ')?'7':'8',section:2,sectionPages:2}]))}};
  const results=w=>w.fields.map(f=>[f.id,f.instruction,f.result,!!f.locked]);
  const baseline=results(original.word);
  let trial;
  for(let i=0;i<3;i++){
    const projected=s.previewWordFieldLayout(command,()=> '');
    const after=results(projected.word);
    assert.notDeepEqual(after,baseline);
    if(trial) assert.deepEqual(trial,after);
    trial=after;
    assert.deepEqual(after.filter(r=>r[3]),baseline.filter(r=>r[3]));
    assert.ok(baseline.some(r=>r[3]));
    assert.equal(query(s,{scope:'fields'}).total,original.word.fields.length);
    assert.deepEqual(results(s.preview().word),baseline);
    assert.strictEqual(s.ast(),original);
    assert.deepEqual(s.state(),state);
  }
  checkpoint(s,command);
  roundTrip(s,'k178-refresh.docx',doc=>assert.deepEqual(results(doc.ast().word),trial));
  artifact('field-trials.json',{baseline,trial});
});

test('DOCX-K-157 asymmetric crop, rotation and width are applied once across successive saves',()=>{
  const name='docx-23-valve-marker-pictures.docx',s=load(name),initial=drawing(s);
  const crop={left:10,top:20,right:30,bottom:5},width=219;
  for (const change of [{crop},{rotation:90},{width}]) checkpoint(s,modifyPicture(change));
  const inspect=doc=>assert.deepEqual(drawing(doc),{...initial,crop,width,rotation:90});
  const first=roundTrip(s,'k157-once.docx',inspect);
  const cold=open(name,first);
  const p=blocks(cold).find(p=>p.text && p.id!==initial.paragraphId);
  checkpoint(cold,edit(p,1,1,'a'));
  const second=roundTrip(cold,'k157-twice.docx',inspect);
  for(const file of [first,second]){
    const parts=unzipSync(file);
    const frame=strFromU8(parts['word/document.xml']).match(/<wp:inline[\s\S]*?<\/wp:inline>/u)[0];
    assert.equal(frame.match(/<a:srcRect /gu).length,1);
    const value=(tag,attr)=>Number(frame.match(new RegExp('<'+tag+' [^>]*?'+attr+'="(\\d+)"','u'))?.[1]);
    for(const [key,v] of Object.entries(crop))assert.equal(value('a:srcRect',key[0]),v*1000);
    assert.equal(value('a:xfrm','rot'),90*60000);
    for(const tag of ['wp:extent','a:ext'])assert.equal(value(tag,'cx'),width*12700);
    assert.deepEqual(parts[initial.resourceId],unzipSync(fixture(name))[initial.resourceId]);
  }
});
