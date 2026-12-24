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
import { channel } from 'node:diagnostics_channel';

const checkFiles = documentCheck('docx', 'boundaries');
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
}
const engine=channel('mokrew.docx.engine');
function trace(operation) {
  const entries=[];
  const record=event=>entries.push(event);
  engine.subscribe(record);
  try { operation(); return entries } finally { engine.unsubscribe(record) }
}
const change={kind:'word.insertParagraph',text:'内存稿_独立内容'};

test('DOCX-K-048 a discarded and an accepted plan allocate one image, row or comment apiece',()=>{
  const records=[];
  for(const kind of ['image','row','comment']) {
    const s=load(grid), before=s.ast(), p=getParagraphs(s)[0], table=before.word.blocks.find(b=>b.rows);
    const command={
      image:{kind:'word.insertImage',paragraphId:p.id,offset:1,fileName:'a48.png',mimeType:'image/png',
        width:30,height:14,base64:fixture('docx-72-berth-route.png').toString('base64')},
      row:{kind:'word.insertTableRow',tableId:table.id,referenceRowId:table.rows[0].id,position:'after'},
      comment:{kind:'word.addComment',startParagraphId:p.id,endParagraphId:p.id,startOffset:0,endOffset:3,
        author:'A48',date:'2026-12-13T01:00:00Z',text:'待复核'},
    }[kind];
    const count=ast=>Array.from(elements(ast.mainPart.tree,{image:'docPr',row:'tr',comment:'commentReference'}[kind])).length;
    const initial=count(before);
    let predicted;
    const allocation=events=>events.filter(e=>e.stage==='object-allocated').map(e=>e.detail);
    const trial=trace(()=>{
      const plan=s.plan(command);
      predicted=plan.ast().mainPart.tree;
      plan.discard();
      assert.equal(s.state().revision,0);
      assert.strictEqual(s.ast(),before);
    });
    const commit=trace(()=>{
      const plan=s.plan(command), staged=plan.ast();
      assert.deepEqual(staged.mainPart.tree,predicted);
      const receipt=plan.confirm();
      assert.strictEqual(plan.confirm(),receipt);
      assert.strictEqual(s.ast(),staged);
      assert.equal(count(before),initial);
    });
    assert.deepEqual(allocation(trial),[kind]);
    assert.deepEqual(allocation(commit),[kind]);
    assert.equal(commit.filter(e=>e.stage==='publish').length,1);
    roundTrip(s,'k048-'+kind+'.docx',doc=>assert.equal(count(doc.ast()),initial+1));
    records.push({kind,discarded:allocation(trial),confirmed:allocation(commit)});
  }
  artifact('allocations.json',records);
});

test('DOCX-K-055 duplicate imports share media, relationships and unmodified style definitions',()=>{
  const name='docx-23-valve-marker-pictures.docx', donor=fixture(name), source=open(name,donor), s=load(short);
  s.apply(change);
  const before=s.ast(), command={kind:'word.insertDocumentContent',base64:donor.toString('base64')};
  const inventory=doc=>{
    const ast=doc.ast(), rels=ast.xmlParts.find(part=>part.path.endsWith('/document.xml.rels'));
    return {styles:ast.word.styles.map(st=>st.id).sort(),resources:[...ast.resourcePaths].sort(),
      relations:Array.from(elements(rels.tree,'Relationship'),r=>r.attributes.map(a=>a.value).sort().join('|')).sort()};
  };
  const paragraphsBefore=getParagraphs(s).length;
  const original=inventory(s);
  const insert=()=>trace(()=>assert.equal(s.apply(command).changed,true)).map(e=>e.stage);
  const first=insert(), expected=inventory(s), firstLength=getParagraphs(s).length;
  assert.equal(first.filter(e=>e==='external-source-start').length,1);
  assert.ok(firstLength>paragraphsBefore);
  for(const key of Object.keys(original)) assert.ok(expected[key].length>original[key].length,key);
  const second=insert();
  assert.ok(!second.includes('external-source-start'));
  assert.ok(!first.concat(second).some(x=>['parse-input','compile-parts','encode-xml','compile-archive'].includes(x)));
  assert.deepEqual(donor,fixture(name));
  assert.deepEqual(source.save(),donor);
  assert.equal(before.word.blocks.filter(p=>p.text===change.text).length,1);
  const check=doc=>{
    const ps=getParagraphs(doc);
    assert.equal(ps.filter(p=>p.text===change.text).length,1);
    assert.equal(new Set(ps.map(p=>p.id)).size,ps.length);
    assert.equal(ps.length,2*firstLength-paragraphsBefore);
    assert.deepEqual(inventory(doc),expected);
    const ids=Array.from(elements(doc.ast().mainPart.tree,'docPr'),e=>e.attributes.find(a=>a.name.localName==='id').value);
    assert.ok(ids.length>=2);
    assert.equal(new Set(ids).size,ids.length);
  };
  roundTrip(s,'k055-double-import.docx',check);
  source.close();
  artifact('donor.json',{first,second,original,expected});
});

test('DOCX-K-065 malformed Strict attributes keep their original value and node path across an unrelated edit',async()=>{
  const s=load('docx-95-strict-invalid-lexicals.docx'), part=s.ast().mainPart.path;
  const find=doc=>doc.inspectSourceAttributes({part,query:'601% @w:val'}).rows[0];
  const original=find(s), validation=await s.validateSchema(undefined,part);
  const issue=validation.issues.find(item=>item.part===part&&item.detail.includes('601%'));
  assert.ok(issue);
  assert.equal(original.authoredName,'w:val');
  assert.match(original.elementPath,/w:p\[2\].*w:rPr.*w:w/u);
  const target=getParagraphs(s)[0];
  s.apply({kind:'word.editTextSelection',paragraphId:target.id,startOffset:1,endOffset:1,text:'K65'});
  const probes=[];
  roundTrip(s,'k065-strict-preserved.docx',doc=>{
    assert.equal(text(doc,target.id),target.text.slice(0,1)+'K65'+target.text.slice(1));
    const observed=find(doc);
    assert.ok(observed);
    for(const key of ['preview','attribute','authoredName','element','elementPath']) assert.equal(observed[key],original[key]);
    if (doc.state().dirty) assert.equal(observed.origin,'ast');
    else assert.equal(observed.quote,original.quote);
    probes.push(observed);
  });
  artifact('invalid-value.json',{issue,original,probes});
});

test('DOCX-K-066/067/263 reject corrupt packages, bounded input and cancelled opens without publishing a draft',()=>{
  const events=[];
  function reject(name,options,code) {
    const bytes=fixture(name);
    const calls=trace(()=>assert.throws(()=>open(name,bytes,options),error=>{
      assert.equal(error.category??error.code,code);
      if(name.startsWith('docx-103-')){
        assert.equal(error.code,'ooxml-zip-central-directory');
        assert.equal(error.offset,bytes.length);
      }
      return true;
    }));
    assert.ok(!calls.some(e=>e.stage==='publish'));
    const good=load(short);
    assert.equal(good.apply(change).changed,true);
    assert.ok(getParagraphs(good).some(p=>p.text===change.text));
    good.close();
    events.push({name,limit:options.archiveLimits,code,stages:calls.map(e=>e.stage)});
  }
  for(const name of ['docx-103-truncated-package-directory.docx','docx-41-invalid-document-crc.docx'])
    reject(name,{},'docx-invalid-archive');
  for(const key of ['maxEntries','maxCompressedBytes','maxPartUncompressedBytes','maxTotalUncompressedBytes','maxCompressionRatio'])
    reject(short,{archiveLimits:{[key]:1}},'docx-resource-limit');
  for(const stage of ['preflight','read-xml']) {
    const controller=new AbortController(), cancel=()=>controller.abort(Object.assign(new Error('cancelled'),{code:'interrupted'}));
    const watch=e=>{if (e.stage===stage) cancel()};
    if(stage==='preflight')cancel();
    engine.subscribe(watch);
    try { reject(short,{signal:controller.signal},'interrupted') } finally { engine.unsubscribe(watch) }
    if(stage==='read-xml')assert.equal(events.at(-1).stages.filter(item=>item==='read-xml').length,1);
  }
  const bytes=fixture(short), pinned=open(short,bytes);
  bytes.fill(0);
  assert.deepEqual(pinned.save(),fixture(short));
  pinned.close();
  const s=load('docx-48-damaged-import.docx');
  const part='word/import/a48-damaged-receipt.xml', original=s.readPart(part);
  s.apply(change);
  roundTrip(s,'k067-recovered-copy.docx',doc=>{
    const chunk=doc.ast().word.blocks.find(b=>b.type==='alt-chunk');
    assert.equal(chunk.recovery.state,'source-retained');
    assert.equal(chunk.materializable,false);
    assert.deepEqual(doc.readPart(part),original);
    assert.ok(getParagraphs(doc).some(p=>p.text===change.text));
  });
  artifact('open-failures.json',events);
});
