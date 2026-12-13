import assert from 'node:assert/strict';
import { channel } from 'node:diagnostics_channel';
import { mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { join, resolve } from 'node:path';
import { test } from 'node:test';
import { performance } from 'node:perf_hooks';
import { unzipSync, zipSync } from 'fflate';
import { createHash } from 'node:crypto';
import { compileDocxArchive } from '../dist/tree/node_modules/@mokrew/growth.document.docx/dist/engine/docxRuntime/compiler/package.js';
import { parseDocxDocumentAst } from '../dist/tree/node_modules/@mokrew/growth.document.docx/dist/engine/docxRuntime/parser/document.js';
import { createDocxDraftSession, createDocxDocumentSession as open } from '../dist/tree/node_modules/@mokrew/growth.document.docx/dist/engine/docxRuntime/session.js';
import { readDocxAgentOverview, readDocxAgentView } from '../dist/tree/node_modules/@mokrew/growth.document.docx/dist/engine/docxRuntime/ast/agentView.js';
import { createBlankDocxAst } from '../dist/tree/node_modules/@mokrew/growth.document.docx/dist/blank.js';
import { docxReadScopes, wordReadSelectorSchema } from '../dist/tree/node_modules/@mokrew/contracts/dist/docx-read.js';
import { mapWordPoint } from '../dist/tree/node_modules/@mokrew/growth.document.docx/dist/engine/docxRuntime/ast/textPositions.js';
import { rememberDocxLayout } from '../dist/tree/node_modules/@mokrew/growth.document.docx/dist/engine/docxRuntime/ast/layout.js';
import { wordPageAt } from '../dist/tree/node_modules/@mokrew/document/dist/docx/pagination.js';

const input = join(resolve(process.argv[2] ?? process.env.MOKREW_TEST1_DIR ?? '../../test_echo_code/test1'), '__echoink_document_fixtures__', 'docx');
const output = process.argv[3] && resolve(process.argv[3]);
const long = 'docx-08-long-document-breaks.docx';
const strict = 'docx-37-canal-service-notice-strict.docx';
const paragraphId = 'word:para:E0000003';
const sample = (name = long) => open(name, readFileSync(join(input, name)));
const paragraph = s => s.ast().word.blocks.find(p => p.id === paragraphId);
const insert = (text = '甲', offset = 6) => ({ kind: 'word.editTextSelection', paragraphId, startOffset: offset, endOffset: offset, text });
const batch = (...commands) => ({ kind: 'document.batch', commands });
const events = channel('mokrew.docx.engine');
function capture(fn) {
  const calls = [];
  const onEvent = event => calls.push(event.stage);
  events.subscribe(onEvent);
  try { fn() } finally { events.unsubscribe(onEvent) }
  return calls;
}
function artifact(name, bytes) {
  if (!output) return;
  mkdirSync(output, { recursive: true });
  writeFileSync(join(output, name), bytes);
}
function noArchive(calls) {
  assert.deepEqual(calls.filter(stage => ['compile-parts', 'compile-archive', 'parse-input', 'encode-xml','read-xml'].includes(stage)), []);
}

test('DOCX-K-004/035/040/232/233/239/241 saved state, branches and out-of-order acknowledgements on 04', () => {
  const name = 'docx-04-multilingual-formatting.docx';
  const original = readFileSync(join(input,name));
  const results = [];
  const checksum = bytes => createHash('sha256').update(bytes).digest('hex');
  const partDiff = (before, after) => {
    const left = unzipSync(before), right = unzipSync(after);
    return [...new Set([...Object.keys(left),...Object.keys(right)])]
      .filter(path => !left[path] || !right[path] || checksum(left[path]) !== checksum(right[path]));
  };
  const s = sample(name);
  const check = (label,session,version,prefix,dirty) => {
    const state = session.state();
    const text = paragraph(session).text;
    assert.equal(state.revision,version);
    assert.ok(text.startsWith(prefix+'普通文字 Normal'));
    assert.equal(state.dirty,dirty);
    results.push({label,id:state.id,version,stateId:state.stateId,cursor:state.cursor,dirty,textHash:checksum(text)});
  };
  const initial = s.ast();
  assert.deepEqual(s.serialize(),original);
  s.apply(insert('甲',0));
  const one = s.save();
  assert.deepEqual(partDiff(original,one),[initial.mainPart.path]);
  check('saved',s,1,'甲',false);
  assert.ok(s.undo());
  assert.deepEqual(s.serialize(),original);
  check('undo',s,2,'',true);
  assert.ok(s.redo());
  check('redo',s,3,'甲',false);
  assert.throws(()=>s.apply(insert('乙',0),{expectedRevision:1}),/revision conflict/);
  assert.ok(s.undo());
  s.apply(insert('乙',0));
  assert.equal(s.redo(),false);
  check('branch',s,5,'乙',true);
  const two = s.serialize();
  s.apply(insert('丙',1));
  s.acceptSaved(two);
  check('late',s,6,'乙丙',true);
  const three = s.serialize();
  s.acceptSaved(three);
  s.acceptSaved(two);
  check('out-of-order',s,6,'乙丙',false);
  const reopened = open(name,three);
  check('reopened',reopened,0,'乙丙',false);
  reopened.apply(insert('丁',2));
  assert.ok(reopened.undo() && reopened.redo());
  const fourth = reopened.save();
  const final = open(name,fourth);
  check('reopened-twice',final,0,'乙丙丁',false);
  assert.deepEqual(partDiff(original,fourth),[initial.mainPart.path]);
  const runs = paragraph(final).runs.map(({text,...format}) => format);
  assert.deepEqual(runs,initial.word.blocks.find(b=>b.id===paragraphId).runs.map(({text,...format}) => format));
  assert.deepEqual(final.ast().container.relationshipSets, initial.container.relationshipSets);
  final.apply(insert('戊',3));
  check('third-edit',final,1,'乙丙丁戊',true);
  artifact('04-revision-branches.json',JSON.stringify({results,hashes:[original,one,two,three,fourth].map(checksum)},null,2));
  artifact('04-revision-branches.docx',fourth);
});

test('DOCX-K-235 missing image relationship and bookmark endpoints are rejected before archive publication', () => {
  const s = sample(strict);
  const p = s.ast().word.blocks.find(b => b.type === 'paragraph' && b.text);
  const image = readFileSync(join(input, 'docx-72-berth-route.png'));
  s.apply({kind:'word.insertBookmark', name:'Guarded',startParagraphId:p.id,endParagraphId:p.id,startOffset:1,endOffset:2});
  s.apply({kind:'word.insertImage',paragraphId:p.id,offset:0,width:32,height:32,fileName:'guard.png',mimeType:'image/png',base64:image.toString('base64')});
  const snapshot = s.ast(), state = s.state();
  const saved = s.serialize();
  const entries = new Map(Object.entries(unzipSync(saved)));
  const breakPart = (tag, value, failure) => {
    let hits = 0;
    const xmlParts = snapshot.xmlParts.map(part => {
      const tree = structuredClone(part.tree);
      let changed = false;
      const visit = node => {
        if (!node.children) return;
        node.children = node.children.filter(child => {
          if (child.name?.localName !== tag || (value && !child.attributes.some(a=>a.value.endsWith(value)))) return true;
          ++hits;
          changed = true;
          return false;
        });
        node.children.forEach(visit);
      };
      visit(tree);
      return changed ? {...part,tree,modified:true} : part;
    });
    assert.ok(hits > 0);
    assert.throws(() => compileDocxArchive({...snapshot,xmlParts},entries),failure);
    assert.strictEqual(s.ast(),snapshot);
    assert.deepEqual(s.state(),state);
  };
  breakPart('Relationship','guard.png',/missing-relationship.*brief\.xml.*blip/u);
  breakPart('bookmarkEnd',null,/unpaired-bookmark.*brief\.xml.*bookmarkStart/u);
  assert.deepEqual(s.serialize(),saved);
  assert.ok(s.undo() && s.redo());
  assert.deepEqual(open(strict,s.save()).preview().word,s.preview().word);
});

test('DOCX-K-016/020/031/250 bounded defaults, stable pages, query cancellation and indexed reads', () => {
  const s = sample();
  const read = (selector, signal) => readDocxAgentView(s.ast(),selector,s.state().id+'/'+s.state().revision,signal).word;
  const initial = readDocxAgentOverview(s.ast(),s.state().id+'/0').word;
  assert.equal(initial.truncated,true);
  assert.equal(initial.blocks.length,24);
  assert.equal(initial.blockCount,s.ast().word.blocks.length);
  const next = read({scope:'body',cursor:initial.continuation.body});
  assert.equal(next.items[0].id,s.ast().word.blocks[24].id);
  const first = read({scope:'body',limit:2});
  let page=first;
  const whole=[];
  for (;;) {
    whole.push(...page.items);
    if (!page.nextCursor) break;
    page=read({scope:'body',cursor:page.nextCursor,limit:2});
  }
  assert.deepEqual(whole.map(item=>item.id),s.ast().word.blocks.map(item=>item.id));
  assert.throws(()=>read({scope:'body',cursor:first.nextCursor.replace(/^2/,'3')}),/续读/);
  assert.throws(()=>read({scope:'body',cursor:first.nextCursor,storyId:'word:story:body'}),/续读/);
  const id = paragraphId;
  const calls = capture(()=>{
    for (let n=0;n<100;++n) assert.equal(read({scope:'paragraph',id}).text,paragraph(s).text);
  });
  assert.equal(calls.filter(stage=>stage==='index-nodes').length,1);
  assert.equal(calls.filter(stage=>stage==='query-hit').length,99);
  noArchive(calls);
  const abort = new AbortController();
  const stop=({stage})=>{if(stage==='read-query') abort.abort()};
  events.subscribe(stop);
  try {assert.throws(()=>read({scope:'search',query:'交接'},abort.signal),{name:'AbortError'})}
  finally {events.unsubscribe(stop)}
  s.apply({kind:'word.insertParagraph',afterParagraphId:whole[0].id,text:'重排'});
  assert.throws(()=>read({scope:'body',cursor:first.nextCursor}),/续读/);
  assert.equal(read({scope:'body',limit:2}).items[1].preview,'重排');
  assert.equal(read({scope:'paragraph',id}).text,paragraph(s).text);
  assert.ok(s.undo());
  assert.throws(()=>read({scope:'body',cursor:first.nextCursor}),/续读/);
  const table=sample('docx-22-relay-cabinet-stories.docx');
  const grid=table.ast().word.blocks.find(b=>b.type==='table');
  const cell=grid.rows[0].cells[0];
  const query=()=>readDocxAgentView(table.ast(),{scope:'cell',id:cell.id}).word;
  const cellCalls=capture(()=>{
    for(let n=0;n<100;++n) assert.deepEqual(query().items.map(b=>b.id),cell.blocks.map(b=>b.id));
  });
  assert.equal(cellCalls.filter(stage=>stage==='query-hit').length,99);
  const text='范围👨‍👩‍👧‍👦e\u0301和😀';
  const pid=cell.blocks[0].id;
  table.apply({kind:'word.setParagraph',paragraphId:pid,runs:[{text}]});
  assert.equal(query().items[0].preview,text);
  const chunks=[];
  for(let offset=0;offset<text.length;) {
    const result=readDocxAgentView(table.ast(),{scope:'paragraph',id:pid,offset,limit:1}).word;
    chunks.push(result.text);
    assert.ok(result.endOffset>offset);
    offset=result.endOffset;
  }
  assert.deepEqual(chunks,['范','围','👨‍👩‍👧‍👦','e\u0301','和','😀']);
  assert.throws(()=>readDocxAgentView(table.ast(),{scope:'paragraph',id:pid,offset:4}),/字符中间/);
  const report={paragraphQueries:100,cellQueries:100,paragraphCacheHits:99,cellCacheHits:99,
    cellsResponseBytes:Buffer.byteLength(JSON.stringify(query())),paragraphResponseBytes:Buffer.byteLength(JSON.stringify(read({scope:'paragraph',id}))),
    blocksCompared:whole.length,defaultResponseBytes:Buffer.byteLength(JSON.stringify(initial)),chunks};
  artifact('indexed-reads.json',JSON.stringify(report,null,2));
});

test('DOCX core A01 A03 A04 A05 A10 A12 C35 C39 C40 T239 — state identity and delayed save acknowledgements', () => {
  const a = sample(), b = sample();
  const s0 = a.state(), original = a.ast();
  assert.notEqual(s0.id, b.state().id);
  assert.equal(s0.sourceHash, b.state().sourceHash);
  assert.ok(Object.isFrozen(original.container) && Object.isFrozen(paragraph(a).runs[0]));
  assert.throws(() => { paragraph(a).runs[0].text = 'mutated' }, TypeError);
  assert.throws(() => a.apply(insert(), { sessionId: b.state().id }), /session mismatch/);
  const request = { requestId: 'one', sessionId: s0.id, expectedRevision: 0 };
  const receipt = a.apply(insert(), request);
  assert.strictEqual(a.apply(insert(), request), receipt);
  assert.throws(() => a.apply(insert('乙'), request), /request ID conflict/);
  assert.throws(() => a.apply(insert('乙'), { expectedRevision: 0 }), /revision conflict/);
  assert.equal(a.state().revision, 1);
  const one = a.serialize();
  a.apply(insert('乙'));
  a.acceptSaved(one);
  assert.equal(a.state().dirty, true);
  assert.ok(a.undo());
  assert.equal(a.state().dirty, false);
  assert.equal(a.state().revision, 3);
  assert.ok(a.undo());
  assert.strictEqual(a.ast(), original);
  assert.deepEqual(a.serialize(), readFileSync(join(input, long)));
  a.apply(insert('丙'));
  assert.equal(a.state().cursor, 1);
  assert.notEqual(a.state().stateId, receipt.stateId);
  assert.equal(a.state().dirty, true);
  assert.equal(a.redo(), false);
  const older = a.serialize();
  a.apply(insert('丁'));
  const newer = a.serialize();
  a.acceptSaved(newer);
  a.acceptSaved(older);
  assert.equal(a.state().dirty, false);
  assert.throws(() => b.acceptSaved(newer), /Unknown/);
  assert.equal(b.state().revision, 0);
  a.close(); b.close();
  for (const read of [a.state, a.ast, a.undo, a.redo, a.serialize]) assert.throws(read, /closed/);
  const blank = capture(() => assert.equal(createBlankDocxAst().word.blocks[0].text, ''));
  noArchive(blank);
});

test('DOCX core C37 C38 C44 D53 D57 V257 — no partial publication, even on cancellation inside a batch', () => {
  const s = sample(), root = s.ast(), initial = s.state();
  const stop = new AbortController();
  const cancel = ({stage}) => { if (stage === 'project-paragraph') stop.abort() };
  const calls = capture(() => {
    assert.throws(() => s.apply(batch(insert(), insert('坏', 999999))), error => error.commandIndex === 1);
    events.subscribe(cancel);
    try {
      assert.throws(() => s.apply(batch(insert(), insert('乙')), { signal: stop.signal }), { name: 'AbortError' });
    } finally { events.unsubscribe(cancel) }
    assert.strictEqual(s.ast(), root);
    assert.deepEqual(s.state(), initial);
  });
  assert.ok(!calls.includes('publish'));
  noArchive(calls);
  const derived = s.applyDerived(insert());
  derived.rollback();
  assert.equal(s.state().cursor, 0);
  assert.equal(s.state().dirty, false);
  assert.strictEqual(s.ast(), root);
  const stale = s.applyDerived(insert());
  s.apply(insert('丙'));
  assert.throws(stale.rollback, /stale/);
  assert.equal(paragraph(s).text.slice(6, 8), '丙甲');
});

test('DOCX core A02 C37 D49 D54 T232 T234 T241 U245 V265 — isolate the touched paragraph, undo, redo and cold reopen', () => {
  const s = sample(), root = s.ast();
  const probe = '交接核对😀';
  const path = root.mainPart.path;
  const before = s.inspectSourceAttributes({ part: path });
  const calls = capture(() => {
    const change = s.apply(batch(insert(probe), { kind: 'word.setRunFormat', paragraphId, startOffset: 6,
      endOffset: 6 + probe.length, format: { italic: true } }));
    assert.deepEqual(change.changedParts, [path]);
    assert.deepEqual(change.changedNodeIds, ['docx:' + paragraphId]);
    assert.equal(s.state().cursor, 1);
    const ast = s.ast();
    assert.equal(root.word.blocks.filter((b, i) => ast.word.blocks[i] !== b).length, 1);
    const selected = readDocxAgentView(ast, { scope: 'paragraph', id: paragraphId, offset: 6, limit: probe.length }).word;
    assert.equal(selected.text, probe);
    assert.ok(selected.runs.every(run => run.italic));
    assert.equal(selected.offsetUnit, 'utf-16');
    const current = s.inspectSourceAttributes({ part: path });
    assert.ok(current.rows.length && current.rows.every(row => row.origin === 'ast'));
    assert.throws(() => s.inspectSourceAttributes({ part: path, version: before.version, valuePosition: 0 }), /已更改/);
    assert.ok(s.undo());
    assert.strictEqual(s.ast(), root);
    assert.ok(s.redo());
    assert.strictEqual(s.ast(), ast);
  });
  noArchive(calls);
  assert.equal(calls.filter(name => name === 'publish').length, 3);
  assert.ok(!calls.includes('project-document'));
  let reused = 0;
  const reuse = ({ stage, detail }) => { if (stage === 'reuse-parts') reused = detail };
  events.subscribe(reuse);
  let saved;
  try { saved = s.save() } finally { events.unsubscribe(reuse) }
  const original = unzipSync(readFileSync(join(input, long))), result = unzipSync(saved);
  assert.deepEqual(Object.keys(original).filter(key => !Buffer.from(original[key]).equals(result[key])), [path]);
  assert.equal(reused, Object.keys(original).length-1);
  const reopened = open(long, saved);
  assert.deepEqual(reopened.preview().word, s.preview().word);
  reopened.apply(insert('二次写入'));
  const again = reopened.save();
  assert.equal(paragraph(open(long, again)).text.slice(6, 10), '二次写入');
  artifact('docx-08-core-roundtrip.docx', again);
});

test('DOCX core B28 D52 M156 — resources read directly from the exact unsaved Strict snapshot', () => {
  const s = sample(strict);
  const p = s.ast().word.blocks.find(b => b.type === 'paragraph' && b.text);
  const bytes = readFileSync(join(input, 'docx-72-berth-route.png'));
  const change = s.apply({ kind: 'word.insertImage', paragraphId: p.id, offset: 0, width: 45, height: 45,
    fileName: 'probe.png', mimeType: 'image/png', base64: bytes.toString('base64') });
  const path = s.ast().resourcePaths.find(key => key.endsWith('/probe.png'));
  assert.ok(path && change.changedParts.includes(path));
  const calls = capture(() => {
    const list = readDocxAgentView(s.ast(), {scope:'resources'}).word;
    assert.ok(list.items.some(item => item.path === path));
    const resource = s.readPreviewResource(path);
    assert.deepEqual(resource.bytes, bytes);
    resource.bytes.fill(0);
    assert.deepEqual(s.readPreviewResource(path).bytes, bytes);
    assert.throws(() => s.readPreviewResource(s.ast().mainPart.path));
    s.undo();
    assert.throws(() => s.readPreviewResource(path));
    s.redo();
    assert.deepEqual(s.readPreviewResource(path).bytes, bytes);
  });
  noArchive(calls);
  const saved = s.save();
  assert.deepEqual(open(strict, saved).readPreviewResource(path).bytes, bytes);
  artifact('docx-37-core-resource.docx', saved);
  const other = s.ast().word.blocks.find(b=>b.type==='paragraph' && b.id!==p.id && b.text);
  const original = s.ast();
  const first = 'https://example.org/a', last = 'https://example.org/b';
  const relationships = ast=>ast.container.relationshipSets.find(r=>r.sourcePart==='brief.xml');
  const checks = ast=>{
    const set = relationships(ast);
    assert.equal(set.relationshipPart,'_rels/brief.xml.rels');
    assert.ok(set.relationships.some(r=>r.resolvedTarget===path && r.type.endsWith('/image')));
    assert.ok(set.relationships.some(r=>r.target===last && r.targetMode==='External'));
    assert.ok(!set.relationships.some(r=>r.target===first));
    assert.equal(ast.source.parts.find(part=>part.path===path).contentType,'image/png');
    assert.equal(ast.word.blocks.find(b=>b.id===other.id).runs[0].href,last);
  };
  noArchive(capture(()=>{
    s.apply({kind:'word.setParagraph',paragraphId:other.id,runs:[{text:'手册',href:first}]});
    s.apply({kind:'word.setHyperlinkTarget',paragraphId:other.id,offset:0,expectedHref:first,href:last});
    checks(s.ast());
    assert.ok(s.undo()); assert.ok(s.undo()); assert.strictEqual(s.ast(),original);
    assert.ok(s.redo()); assert.ok(s.redo()); checks(s.ast());
  }));
  const linked=s.save(), after = open(strict,linked);
  checks(after.ast()); assert.deepEqual(after.readPreviewResource(path).bytes,bytes);
  artifact('docx-37-core-relationships.docx',linked);
});

test('DOCX core F80 K132 O180 — PAGEREF tracks the bookmark offset inside the second physical fragment', () => {
  const s = sample(), p = paragraph(s);
  const marker = '同一测点交接后逐项核对，保留原稿中的样式。'.repeat(140) + '核准';
  s.apply({...insert(marker), endOffset:p.text.length});
  assert.equal(paragraph(s).text.slice(2946), '核准');
  s.apply({ kind:'word.insertBookmark', name:'ExamplePageTwo', startParagraphId:p.id, endParagraphId:p.id, startOffset:2946, endOffset:2948 });
  s.apply({ kind:'word.insertField', paragraphId:s.ast().word.blocks[0].id, offset:1,
    representation:'simple', instruction:'PAGEREF ExamplePageTwo', result:'?' });
  const field = session => session.ast().word.fields.find(x => x.instruction.includes('ExamplePageTwo'));
  const loc = n => ({ physical:n, label:n===1 ? 'i' : 'ii', section:1, sectionPages:2 });
  const pagination = { count:2, paragraphs:{[p.id]:loc(1)}, fragments:{[p.id]:[
    {start:0,end:2490,...loc(1)}, {start:2490,end:paragraph(s).text.length,...loc(2)},
  ]} };
  assert.equal(wordPageAt(pagination,p.id,2490,'backward').label, 'i');
  assert.equal(wordPageAt(pagination,p.id,2490).label, 'ii');
  const command = { kind:'word.refreshFields', fieldIds:[field(s).id], pagination };
  const original = s.ast();
  const calls = capture(() => s.previewWordFieldLayout(command));
  noArchive(calls);
  assert.strictEqual(s.ast(), original);
  s.apply(command);
  assert.equal(field(s).result, 'ii');
  s.undo(); assert.strictEqual(s.ast(), original);
  s.redo(); assert.equal(field(s).result, 'ii');
  const saved = s.save();
  assert.equal(field(open(long, saved)).result, 'ii');
  artifact('docx-08-core-pageref.docx', saved);
  const again = open(long,saved);
  const trim = {...insert(''),endOffset:2946,expectedLength:paragraph(again).text.length};
  again.apply(trim);
  const mark = current => current.ast().word.bookmarks.find(b=>b.name==='ExamplePageTwo');
  assert.equal(mark(again).startOffset,6);
  assert.equal(mark(again).endOffset,8);
  const first = {...loc(1),sectionPages:1};
  const pageOne = {count:1,paragraphs:{[p.id]:first},fragments:{[p.id]:[{start:0,end:8,...first}]}};
  again.apply({...command,fieldIds:[field(again).id],pagination:pageOne});
  assert.equal(field(again).result,'i');
  assert.ok(again.undo()); assert.equal(field(again).result,'ii');
  assert.ok(again.undo()); assert.equal(mark(again).startOffset,2946);
  assert.ok(again.redo()); assert.ok(again.redo());
  const back = again.save(), reopened = open(long,back);
  assert.equal(mark(reopened).startOffset,6);
  assert.equal(field(reopened).result,'i');
  assert.equal(paragraph(reopened).text.slice(6),'核准');
  artifact('docx-08-core-pageref-back.docx',back);
});

test('DOCX core A11 B23 B29 C36 F75 F76 F77 — pinned ranges and text positions survive an atomic split', () => {
  const s = sample(), original = s.ast();
  const summary = current => readDocxAgentView(current, { scope:'digest' }).word;
  const prior = summary(original);
  assert.deepEqual(prior, summary(sample().ast()));
  s.apply({ kind:'word.setRunFormat', paragraphId, startOffset:6, endOffset:7, format:{ italic:true } });
  assert.equal(summary(s.ast()).text, prior.text);
  assert.notEqual(summary(s.ast()).formatting, prior.formatting);
  s.undo();
  const search = readDocxAgentView(original, { scope:'search', query:'接班后先核对' }).word;
  const hit = search.items.find(row => row.paragraphId === paragraphId);
  assert.ok(hit);
  const change = { kind:'word.editTextSelection', paragraphId, startOffset:hit.startOffset, endOffset:hit.endOffset,
    text:'接班复核', target:hit.target, expectedText:hit.text };
  assert.throws(() => s.apply({ ...change, target:{...hit.target,cellId:'stale'} }), /target changed/);
  assert.throws(() => s.apply({ ...change, expectedText:'sensitive' }), /selection text changed/);
  assert.strictEqual(s.ast(), original);
  s.apply(change);
  assert.throws(() => s.apply(change), /selection text changed/);
  s.undo();
  for (const cluster of ['e\u0301', '👩🏽', '👩‍👩‍👧‍👧', '😀']) {
    s.apply(insert(cluster));
    const pinned = s.state();
    for (let i=1; i<cluster.length; ++i) assert.throws(() => s.apply(insert('x',6+i)), /grapheme|UTF-16/);
    assert.deepEqual(s.state(), pinned);
    s.apply({ ...insert(''), endOffset:6+cluster.length });
    assert.equal(paragraph(s).text, paragraph(sample()).text);
    s.undo(); s.undo();
  }
  assert.throws(() => s.apply(insert('\uD800')), /UTF-16/);
  const nextParagraphId = 'word:para:050000CC';
  const commands = [insert('甲'),insert('乙',7),{kind:'word.splitAtSelection',paragraphId,startOffset:8,endOffset:8,newParagraphId:nextParagraphId}];
  const point = { paragraphId, offset:6 };
  const together = s.apply(batch(...commands));
  const expected = { paragraphId:nextParagraphId, offset:0 };
  assert.deepEqual(mapWordPoint(point,together.positionChanges), expected);
  assert.deepEqual(mapWordPoint({...point,affinity:'backward'},together.positionChanges), {...point,affinity:'backward'});
  assert.ok(s.undo());
  assert.strictEqual(s.ast(),original);
  assert.deepEqual(commands.reduce((p,c)=>mapWordPoint(p,s.apply(c).positionChanges),point),expected);
  const join = s.apply({kind:'word.joinParagraphs',paragraphId,nextParagraphId});
  assert.deepEqual(mapWordPoint(expected, join.positionChanges), {paragraphId,offset:8});
  const key = 'snapshot:1';
  const request = {scope:'page',page:2};
  const layout = { pages:[{label:'i',spans:[{paragraphId,start:0,end:6}]},{label:'ii',spans:[{paragraphId,start:6}]}],
    selection:{start:{paragraphId,offset:5},end:{paragraphId,offset:8},backward:true},environment:'test',serial:2 };
  rememberDocxLayout(s.ast(), key, layout);
  const read = selector => readDocxAgentView(s.ast(), selector,key).word;
  const second = read(request);
  assert.equal(second.label,'ii');
  assert.equal(second.items[0].text,paragraph(s).text.slice(6));
  const selected = read({scope:'selection'});
  assert.ok(selected.backward);
  assert.equal(selected.items.map(row=>row.text).join(''),paragraph(s).text.slice(5,8));
  assert.throws(() => readDocxAgentView(s.ast(),request,'snapshot:2'), /布局/);
  s.apply(insert('丙'));
  assert.throws(() => read(request), /布局/);
});

test('DOCX core U244 U245 U255 — repeated edits do not reparse or compile between keystrokes', () => {
  const s = sample(), records = [], versions = [];
  const calls = capture(() => {
    for (let i = 0; i < 100; ++i) {
      const t = performance.now();
      s.apply(insert('中', 6 + i));
      records.push(performance.now() - t);
      versions.push(s.ast());
    }
  });
  noArchive(calls);
  assert.equal(calls.filter(stage => stage === 'project-paragraph').length, records.length);
  assert.ok(!calls.includes('project-document'));
  // The oracle runs outside the edit span. Rebuild every intermediate state
  // from native nodes, without semantic caches or the incremental editor.
  const entries = new Map(Object.entries(unzipSync(readFileSync(join(input,long)))));
  for (const [i,ast] of versions.entries()) {
    const reference = parseDocxDocumentAst(entries,long,ast.xmlParts);
    assert.deepEqual(ast.word, reference.word, 'incremental word tree at edit ' + i);
    assert.deepEqual(ast.container.relationshipSets, reference.container.relationshipSets);
  }
  const samples = [...records];
  records.sort((a,b) => a-b);
  const stats = { document:long, blocks:s.ast().word.blocks.length, count:records.length, unit:'ms', samples, referenceChecks:versions.length,
    p50:records[49], p95:records[94], maximum:records.at(-1), stages:Object.fromEntries([...new Set(calls)].map(stage => [stage,calls.filter(x=>x===stage).length])) };
  console.log({...stats,samples:undefined});
  artifact('local-edit.json', JSON.stringify(stats, null, 2));
  for (let i=0; i<100; ++i) assert.ok(s.undo());
  assert.equal(s.state().dirty, false);
  for (let i=0; i<100; ++i) assert.ok(s.redo());
  assert.equal(paragraph(s).text.slice(6,106), '中'.repeat(100));
  assert.deepEqual(open(long, s.save()).preview().word, s.preview().word);
});

test('DOCX-K-018 the service and AST enforce the same selector kinds',()=>{
  const s = sample('docx-22-relay-cabinet-stories.docx'), ast=s.ast(), key='sample22';
  const {blocks,sections}=ast.word, p=blocks.find(v=>v.type==='paragraph' && v.text.length>2);
  const table=blocks.find(v=>v.type==='table'), cell=table.rows[0].cells[0];
  const ids={section:sections[0].id,paragraph:p.id,table:table.id,cell:cell.id};
  const read=request=>readDocxAgentView(ast,request,key).word;
  const selection={start:{paragraphId:p.id,offset:0},end:{paragraphId:p.id,offset:2}};
  rememberDocxLayout(ast,key,{serial:1,environment:'contract',pages:[{label:'1',spans:[{paragraphId:p.id,start:0}]}],selection});
  const results={};
  assert.equal(new Set(docxReadScopes).size,26);
  assert.deepEqual(wordReadSelectorSchema.properties.scope.enum,docxReadScopes);
  noArchive(capture(()=>{
    for(const scope of docxReadScopes){
      const req={scope,...(ids[scope]?{id:ids[scope]}:scope==='search'?{query:p.text.slice(0,2)}:{})};
      const result=read(req);
      assert.equal(result.scope,scope);
      for(const [field,value] of [['offset',-1],['limit','1'],['limit',0],['notAllowed',0],['reviewMode',['markup']]]) {
        assert.throws(()=>read({...req,[field]:value}),new RegExp(field));
      }
      if(ids[scope]) assert.throws(()=>read({scope}),/id/);
      results[scope]={items:result.items?.length,invalid:5+Number(!!ids[scope])};
    }
    for(const query of [null,44,'','   ','字'.repeat(513)]) assert.throws(()=>read({scope:'search',query}),/query/);
    for(const column of [0,-1,'1',table.columnWidths.length+1]) assert.throws(()=>read({scope:'table',id:ids.table,column}),/column/);
    for(const [scope,field,value] of [['body','column',1],['outline','id','x'],['selection','page',1],['page','page',0],
      ['package','storyId','*'],['body','query','x'],['paragraph','limit',8001],['table','limit',101],['body','cursor',42]]) {
      assert.throws(()=>read({scope,...(ids[scope]?{id:ids[scope]}:{}),[field]:value}),new RegExp(field));
    }
    assert.throws(()=>read({scope:'not-an-option'}),/scope/);
    assert.equal(read({scope:'selection'}).items[0].text,p.text.slice(0,2));
    assert.equal(read({scope:'page'}).items[0].text,p.text);
    assert.strictEqual(s.ast(),ast);
  }));
  artifact('selector-cases.json',JSON.stringify(results,null,2));
});

test('DOCX-K-023/036/077/106 write a search hit spanning three runs and reject stale or overlapping ranges',()=>{
  const s=sample();
  const part=[{text:'核',bold:true},{text:'验',italic:true},{text:'表',underline:true}];
  s.apply({kind:'word.setParagraph',paragraphId,runs:[...part,{text:'与'},...part]});
  const original=s.ast(), search=(session,query)=>readDocxAgentView(session.ast(),{scope:'search',query}).word.items.filter(x=>x.paragraphId===paragraphId);
  const hits=search(s,'核验表');
  assert.equal(hits.length,2);assert.ok(hits.every(hit=>hit.replacementCandidate));
  const replace=(ranges,replacement)=>({kind:'word.replaceFoundRanges',ranges,replacement});
  const change=replace([hits[1]],'核算记录');
  assert.throws(()=>s.apply(replace([hits[0],hits[0]],'X')),/overlapping/);
  assert.throws(()=>s.apply(replace([{...hits[0],target:{cellId:'wrong'}}],'Y')),/target changed/);
  assert.strictEqual(s.ast(),original);
  const calls=capture(()=>{
    const receipt=s.apply(change);
    assert.deepEqual(mapWordPoint({paragraphId,offset:7},receipt.positionChanges),{paragraphId,offset:8});
    assert.equal(paragraph(s).text,'核验表与核算记录');
    assert.equal(search(s,'核验表').length,1);
    assert.equal(search(s,'核算记录')[0].startOffset,4);
    assert.throws(()=>s.apply(change),/selection text changed|stale/);
    assert.ok(s.undo()); assert.strictEqual(s.ast(),original);
    assert.ok(s.redo());
    assert.deepEqual(paragraph(s).runs.slice(0,3),paragraph({ast:()=>original}).runs.slice(0,3));
  });
  noArchive(calls);
  const saved=s.save(),again=open(long,saved);
  assert.deepEqual(search(again,'核验表'),search(s,'核验表'));
  assert.deepEqual(search(again,'核算记录'),search(s,'核算记录'));
  artifact('docx-08-core-replace-ranges.docx',saved);
});

test('DOCX-K-005/038/050 frozen snapshots and consecutive edits of a linked run and comment without output',()=>{
  const name='docx-22-relay-cabinet-stories.docx', s=sample(name);
  const before=s.ast(), t=before.word.blocks.find(b=>b.type==='table');
  const p=t.rows[0].cells[0].blocks.find(b=>b.type==='paragraph');
  const pin=[p,t.rows[0],before.container.relationshipSets], baseline=JSON.stringify(pin);
  const set=runs=>({kind:'word.setParagraph',paragraphId:p.id,runs});
  const start={startParagraphId:p.id,endParagraphId:p.id,startOffset:0,endOffset:2};
  const timestamp='2026-12-12T02:31:00Z';
  const commands=[set([{text:'核查'}]),set([{text:'核查单'}]),set([{text:'核查单'},{text:'参考',href:'https://example.org/report'}]),
    {kind:'word.addComment',...start,author:'Tester',date:timestamp,text:'复核'}];
  const calls=capture(()=>{
    assert.throws(()=>{pin[0].text='泄漏'},TypeError);
    assert.throws(()=>pin[1].cells.pop(),TypeError);
    assert.throws(()=>pin[2][0].relationships.pop(),TypeError);
    for (const op of commands) assert.ok(s.apply(op).changed);
    const added=s.ast().word.comments.find(c=>c.text==='复核');
    assert.ok(added);
    assert.ok(s.apply({kind:'word.updateComment',commentId:added.id,author:'Tester',text:'已复核'}).changed);
    for(let i=0;i<5;i++)assert.ok(s.undo());
    assert.strictEqual(s.ast(),before);
    for(let i=0;i<5;i++)assert.ok(s.redo());
    assert.equal(JSON.stringify(pin),baseline);
  });
  noArchive(calls);
  const saved=s.save(),reopened=open(name,saved);
  const read=current=>readDocxAgentView(current.ast(),{scope:'paragraph',id:p.id}).word;
  assert.equal(read(reopened).runs.at(-1).href,'https://example.org/report');
  assert.deepEqual(read(reopened),read(s));
  assert.ok(reopened.ast().word.comments.some(c=>c.text==='已复核'));
  artifact('docx-22-core-link-comment.docx',saved);
});


test('DOCX-K-229 logical headings, two levels of header cells and footnotes follow authored order on both 29 variants',()=>{
  const orders=[];
  for(const [name,ids] of [['docx-29-gate-signal-handoff-accessible-order.docx',['7','18','41']],
    ['docx-29-independent-id-order-variant.docx',['41','7','18']]]){
    const s=sample(name), ast=s.ast(), items=[];
    let cursor;
    const stages=capture(()=>{
      do{
        const page=readDocxAgentView(ast,{scope:'readingOrder',cursor,limit:17},s.state().id).word;
        items.push(...page.items);
        assert.ok(page.items.length>0 && page.items.length<=17);
        cursor=page.nextCursor;
      }while(cursor);
    });
    noArchive(stages);
    const role=kind=>items.filter(item=>item.role===kind);
    assert.deepEqual(role('heading').map(h=>[h.level,h.text]),[[1,'1. Verification sequence'],[1,'2. Final handoff']]);
    assert.equal(role('table').length,1);
    assert.equal(role('table')[0].caption,'Signal verification register');
    assert.equal(role('columnheader').length,5);
    const table=ast.word.blocks.find(b=>b.type==='table');
    const cell=role('cell').find(c=>c.row===3 && c.column===2);
    assert.deepEqual(cell.headerIds,[table.rows[0].cells[1].id,table.rows[1].cells[1].id]);
    const references=role('noteref');
    assert.deepEqual(references.map(n=>n.noteId),ids);
    for(const [i,reference] of references.entries()){
      const notes=role('paragraph').filter(p=>p.storyId===reference.story);
      assert.equal(notes.length,i===0?2:1);
      assert.ok(notes.every(p=>p.backlink.paragraphId===reference.paragraphId));
      assert.strictEqual(items[items.indexOf(reference)+1],notes[0]);
    }
    orders.push(items.map(i=>[i.role,i.text,i.column,i.row,i.level]));
    assert.equal(s.state().revision,0);
    s.close();
    artifact(name+'.order.json',JSON.stringify(items,null,2));
  }
  assert.deepEqual(orders[0],orders[1]);
});

test('DOCX-K-001/011/030 live package metadata and structure follow the uncompiled AST after a local edit',()=>{
  const s=sample(),id=s.ast().mainPart.path;
  const read=scope=>readDocxAgentView(s.ast(),scope,s.state().id+':'+s.state().revision).word;
  const digest=()=>read({scope:'digest'}), part=()=>read({scope:'package',id}).part;
  const original=digest(),before=s.ast(),source=part();
  assert.equal(source.modified,false);assert.equal(source.origin,'source');
  noArchive(capture(()=>{
    s.apply(insert('流'));
    const now=digest();
    assert.notEqual(now.text,original.text);
    assert.equal(now.relationships,original.relationships);
    assert.equal(now.structure,original.structure);
    assert.equal(part().modified,true);assert.equal(part().origin,'ast');
    assert.equal(source.modified,false);
    const value=read({scope:'paragraph',id:paragraphId});
    assert.equal(value.text,s.preview().word.blocks.find(b=>b.id===paragraphId).text);
    assert.ok(value.text.includes('流'));
    const nativeText=node=>node.kind==='text'?node.value:(node.children??[]).map(nativeText).join('');
    assert.ok(nativeText(s.ast().mainPart.tree).includes(value.text));
    assert.ok(!nativeText(before.mainPart.tree).includes('流接班'));
    s.apply({kind:'word.insertParagraph',text:'结构变更'});
    assert.notEqual(digest().structure,now.structure);
    s.undo();assert.deepEqual(digest(),now);
    s.undo();assert.deepEqual(digest(),original);
  }));
});

test('DOCX-K-035/038/039/044 private plans discard resources, reject stale versions and confirm exactly once',()=>{
  const s=sample(), before=s.ast(), source=s.state();
  const image=readFileSync(join(input,'docx-72-berth-route.png'));
  const add={kind:'word.insertImage',paragraphId,offset:1,fileName:'k038.png',
    mimeType:'image/png',base64:image.toString('base64'),width:15,height:20};
  const unchanged=()=>{
    assert.strictEqual(s.ast(),before);
    assert.deepEqual(s.state(),source);
    assert.ok(!s.ast().resourcePaths.some(path=>path.endsWith('/k038.png')));
  };
  const rejected=capture(()=>{
    const plan=s.plan(add,{sessionId:source.id,expectedRevision:0});
    const path=plan.ast().resourcePaths.find(p=>p.endsWith('/k038.png'));
    assert.ok(path);
    assert.ok(plan.changedParts.includes(path));
    assert.throws(()=>s.readPreviewResource(path));
    plan.discard();
    assert.throws(()=>plan.confirm(),{code:'docx-preview-closed'});
    assert.throws(()=>plan.ast(),{code:'docx-preview-closed'});
    unchanged();
    assert.throws(()=>s.apply(batch(add,{kind:'word.deleteTableRow',tableId:'absent',rowIndex:0})),error=>error.commandIndex===1);
    unchanged();
    const controller=new AbortController();
    const stop=({stage})=>{if(stage==='command-changed')controller.abort()};
    events.subscribe(stop);
    try { assert.throws(()=>s.apply(add,{signal:controller.signal}),{name:'AbortError'}) }
    finally {events.unsubscribe(stop)}
    unchanged();
  });
  assert.equal(rejected.filter(stage=>stage==='publish').length,0);
  noArchive(rejected);
  const stale=s.plan(batch(insert('甲'),insert('乙',7)));
  assert.equal(paragraph({ast:stale.ast}).text,paragraph(s).text.slice(0,6)+'甲乙'+paragraph(s).text.slice(6));
  s.apply(insert('另'));
  assert.ok(s.undo());
  assert.strictEqual(s.ast(),before);
  assert.throws(()=>stale.confirm(),{code:'docx-revision-conflict',expectedRevision:0,revision:2});
  const noop=s.apply(insert(''));
  assert.equal(noop.changed,false);
  assert.equal(s.state().canRedo,true);
  const command=batch(insert('甲'),insert('乙',7));
  const context={expectedRevision:2,requestId:'private-plan'};
  const approved=capture(()=>{
    const plan=s.plan(command,context);
    const predicted=plan.ast();
    command.commands[1].text='改动原始请求';
    const receipt=plan.confirm();
    assert.strictEqual(s.ast(),predicted);
    assert.deepEqual(receipt.changedParts,plan.changedParts);
    assert.deepEqual(receipt.positionChanges,plan.positionChanges);
    assert.strictEqual(plan.confirm(),receipt);
    assert.strictEqual(s.apply(batch(insert('甲'),insert('乙',7)),context),receipt);
    assert.equal(s.state().revision,3);
    assert.equal(s.state().cursor,1);
    assert.equal(s.state().canRedo,false);
  });
  noArchive(approved);
  assert.equal(approved.filter(stage=>stage==='publish').length,1);
  assert.equal(approved.filter(stage=>stage==='command-start').length,2);
  assert.ok(s.undo());assert.strictEqual(s.ast(),before);
  assert.ok(s.redo());
  const bytes=s.save(),fresh=open(long,bytes);
  assert.deepEqual(fresh.preview().word,s.preview().word);
  artifact('docx-08-core-plan.docx',bytes);
  const trial=fresh.plan(insert());
  fresh.close();
  assert.throws(()=>trial.confirm(),{code:'docx-closed'});
});

test('DOCX-K-027/053 review projections on 05 remain independent and one explicit accept publishes once',()=>{
  const name='docx-05-tracked-changes-comments.docx', s=sample(name);
  const root=s.ast(), initial=s.state();
  const search=(mode,query)=>readDocxAgentView(s.reviewAst(mode),{scope:'search',query,reviewMode:mode},initial.id).word.items;
  const stages=capture(()=>{
    for(let n=0;n<4;n++){
      assert.equal(search('original','报告已记录 未复核').length,1);
      assert.equal(search('original','复核通过').length,0);
      assert.equal(search('final','报告已记录 复核通过').length,1);
      assert.equal(search('final','未复核').length,0);
      assert.equal(search('markup','未复核复核通过').length,1);
    }
  });
  noArchive(stages);
  assert.equal(stages.filter(n=>n==='publish').length,0);
  assert.equal(stages.filter(n=>n==='project-document').length,2);
  assert.strictEqual(s.ast(),root);
  assert.deepEqual(s.state(),initial);
  const accepted=capture(()=>s.apply({kind:'word.resolveRevision',revisionId:'11',resolution:'accept'}));
  noArchive(accepted);
  assert.equal(accepted.filter(n=>n==='publish').length,1);
  assert.deepEqual(s.ast().word.revisions.map(r=>r.id),['10']);
  s.undo();assert.strictEqual(s.ast(),root);s.redo();
  const output=s.save();
  assert.deepEqual(open(name,output).ast().word.revisions.map(r=>r.id),['10']);
  artifact('docx-05-core-review.docx',output);
});

test('DOCX-K-028/052/156 two references share the original 23 image until one is independently replaced',()=>{
  const name='docx-23-valve-marker-pictures.docx', s=sample(name);
  const resource=(session,drawingId)=>session.ast().word.blocks.flatMap(b=>b.runs??[]).find(r=>r.image?.drawingId===drawingId).image.resourceId;
  const before=resource(s,'1'),previous=s.readPreviewResource(before).bytes;
  const fresh=readFileSync(join(input,'docx-72-berth-route.png'));
  assert.equal(resource(s,'2'),before);
  const stages=capture(()=>{
    s.apply({kind:'word.replaceImage',drawingId:'1',fileName:'fresh.png',mimeType:'image/png',base64:fresh.toString('base64')});
    const current=resource(s,'1');
    assert.notEqual(current,before);
    const drawing=readDocxAgentView(s.ast(),{scope:'drawings',id:'1'}).word.item;
    assert.equal(drawing.resourceId,current);
    assert.deepEqual(s.readPreviewResource(drawing.resourceId).bytes,fresh);
    assert.deepEqual(s.readPreviewResource(resource(s,'2')).bytes,previous);
    for(const path of ['../'+current,'word/media/../document.xml','word/document.xml','[Content_Types].xml','__proto__'])
      assert.throws(()=>s.readPreviewResource(path));
    s.undo();
    assert.deepEqual(s.readPreviewResource(resource(s,'1')).bytes,previous);
    assert.throws(()=>s.readPreviewResource(current));
    s.redo();assert.deepEqual(s.readPreviewResource(current).bytes,fresh);
  });
  noArchive(stages);
  const data=s.save(),again=open(name,data);
  assert.deepEqual(again.readPreviewResource(resource(again,'1')).bytes,fresh);
  assert.deepEqual(again.readPreviewResource(resource(again,'2')).bytes,previous);
  artifact('docx-23-core-image.docx',data);
});

test('DOCX-K-045/048 ID allocation is stable across abandoned previews, unrelated sessions and cold replay',()=>{
  const name='docx-04-multilingual-formatting.docx', a=sample(name), b=sample(name);
  const image=readFileSync(join(input,'docx-72-berth-route.png'));
  const text={kind:'word.insertParagraph',text:'同名段落'};
  const add={kind:'word.addComment',startParagraphId:paragraphId,endParagraphId:paragraphId,startOffset:0,endOffset:2,
    author:'Core',date:'2026-12-13T01:03:22Z',text:'请核对'};
  const picture={kind:'word.insertImage',paragraphId:'word:para:E0000004',offset:1,
    fileName:'heading.png',mimeType:'image/png',base64:image.toString('base64'),width:32,height:32};
  const ops=[text,text,picture,add];
  const original=a.ast();
  const preview=a.plan(batch(...ops));
  const proposed=preview.ast();
  preview.discard();
  assert.strictEqual(a.ast(),original);
  const check=()=>{const other=sample();other.apply(text);other.close()};
  check();a.apply(batch(...ops));
  assert.deepEqual(a.ast().word,proposed.word);
  const records=JSON.parse(JSON.stringify(ops));
  for (const op of records){check();b.apply(op)}
  const paragraphs=a.ast().word.blocks.filter(item=>item.text===text.text);
  assert.equal(new Set(paragraphs.map(p=>p.id)).size,2);
  assert.deepEqual(b.ast().word,a.ast().word);
  assert.deepEqual(b.ast().container.relationshipSets,a.ast().container.relationshipSets);
  const saved=a.save(), second=b.save();
  assert.deepEqual(unzipSync(saved),unzipSync(second));
  const reopened=open(name,saved);
  assert.deepEqual(reopened.preview().word,a.preview().word);
  assert.deepEqual(reopened.ast().container.relationshipSets,a.ast().container.relationshipSets);
  const broken=sample(name);
  const baseline=broken.ast();
  assert.throws(()=>broken.apply(batch(text,text,{...picture,base64:''},add)),error=>error.commandIndex===2);
  assert.strictEqual(broken.ast(),baseline);
  artifact('docx-04-core-mixed-replay.docx',saved);
});

test('DOCX-K-021/075/098/099 UTF-16 slices and formatting on both edges of the 16 hyperlink',()=>{
  const name='docx-16-character-formatting.docx', id='word:para:E0000004';
  const get=current=>current.ast().word.blocks.find(b=>b.id===id);
  const perChar=paragraph=>paragraph.runs.flatMap(({text,...style})=>Array.from(text,c=>({c,...style})));
  for(const [from,to] of [[12,12],[14,14],[19,19],[9,15]]){
    const s=sample(name), original=s.ast(), before=get(s), prior=perChar(before);
    const read=offset=>readDocxAgentView(s.ast(),{scope:'paragraph',id,offset,limit:1}).word;
    const chars=Array.from({length:before.text.length},(_,i)=>read(i));
    assert.equal(chars.map(c=>c.text).join(''),before.text);
    assert.ok(chars.every((r,i)=>r.startOffset===i && r.endOffset===i+1 && r.length===chars.length));
    for(const i of [11,12,13,18,19,20]){
      assert.equal(chars[i].runs[0].href,prior[i].href);
      assert.equal(!!chars[i].runs[0].bold,!!prior[i].bold);
      assert.equal(chars[i].runs[0].color,prior[i].color);
    }
    const op=(start,end,value)=>({kind:'word.editTextSelection',paragraphId:id,startOffset:start,endOffset:end,
      text:value,expectedLength:get(s).text.length,expectedText:get(s).text.slice(start,end)});
    noArchive(capture(()=>{
      s.apply(op(from,to,'甲'));
      s.apply(op(from+1,from+1,'乙'));
    }));
    const after=perChar(get(s));
    assert.deepEqual(after.slice(0,from),prior.slice(0,from));
    assert.deepEqual(after.slice(from+2),prior.slice(to));
    assert.equal(after[from].c,'甲');assert.equal(after[from+1].c,'乙');
    assert.equal(after[from].href,from===14?'#CalibrationProcedure':undefined);
    assert.equal(after[from+1].href,after[from].href);
    assert.equal(!!after[from].bold,from===9||from===12);
    assert.equal(!!after[from].italic,from===14||from===19);
    assert.ok(get(s).text.startsWith('START  '));
    assert.ok(get(s).text.endsWith('omega  END'));
    assert.ok(s.ast().word.bookmarks.some(b=>b.name==='GaugeToken'&&b.endOffset>b.startOffset));
    s.undo();s.undo();assert.strictEqual(s.ast(),original);
    s.redo();s.redo();
    const saved=s.save(),reopened=open(name,saved);
    assert.deepEqual(perChar(get(reopened)),after);
    assert.deepEqual(reopened.ast().word.bookmarks,s.ast().word.bookmarks);
    artifact('docx-16-core-boundary-'+from+'.docx',saved);
  }
  const pic=sample('docx-23-valve-marker-pictures.docx');
  const paragraphId='word:para:E0000003';
  const slice=(offset,limit)=>readDocxAgentView(pic.ast(),{scope:'paragraph',id:paragraphId,offset,limit}).word;
  const at='Check the reference '.length;
  assert.equal(slice(0,at).objects,undefined);
  const image=slice(at,1).objects;
  assert.equal(image.length,1);
  assert.equal(image[0].offset,at);
  assert.equal(image[0].drawingId,'1');
  assert.equal(image[0].resourceId,'word/media/image1.png');
});

test('DOCX-K-063/234 a one-character native edit preserves both opaque siblings, attributes and property extensions',()=>{
  const name='docx-16-character-formatting.docx', path='word/document.xml';
  const parts=unzipSync(readFileSync(join(input,name)));
  const source=Buffer.from(parts[path]).toString().replace('<w:document ','<w:document xmlns:probe="urn:mokrew:docx:probe" ');
  const text=source.indexOf('START  alpha'), from=source.lastIndexOf('<w:r>',text), to=source.indexOf('</w:r>',text)+6;
  assert.ok(from>0 && text>from && to>text);
  const extended=source.slice(from,to).replace('<w:r>','<w:r probe:state="seen">')
    .replace('</w:rPr>','<probe:property probe:key="k"/></w:rPr>');
  parts[path]=Buffer.from(source.slice(0,from)+'<probe:left/>'+extended+'<probe:right/>'+source.slice(to));
  const original=Buffer.from(zipSync(parts)),s=open(name,original),before=s.ast();
  const block=before.word.blocks[4];
  const packageView=current=>readDocxAgentView(current.ast(),{scope:'package',id:path,limit:100}).word;
  const opaque=current=>packageView(current).items.filter(i=>i.namespace==='urn:mokrew:docx:probe').map(i=>[i.path,i.name]);
  const expected=opaque(s);
  assert.deepEqual(expected.map(r=>r[1]),['probe:left','probe:property','probe:right']);
  noArchive(capture(()=>{
    const change=s.apply({kind:'word.editTextSelection',paragraphId:block.id,startOffset:8,endOffset:9,text:'核',
      expectedText:'l',expectedLength:block.text.length});
    assert.deepEqual(change.changedParts,[path]);
    assert.equal(packageView(s).part.origin,'ast');
    assert.deepEqual(opaque(s),expected);
    assert.equal(s.ast().word.blocks[4].text,block.text.replace('alpha','a核pha'));
  }));
  s.undo();assert.deepEqual(s.serialize(),original);
  s.redo();
  const bytes=s.save(), native=unzipSync(bytes), reopened=open(name,bytes);
  assert.deepEqual(Object.keys(native).sort(),Object.keys(parts).sort());
  for(const part of Object.keys(native))if(part!==path)assert.ok(Buffer.from(native[part]).equals(parts[part]),part);
  const xml=Buffer.from(native[path]).toString();
  assert.equal((xml.match(/probe:state="seen"/gu)??[]).length,1);
  assert.equal((xml.match(/probe:key="k"/gu)??[]).length,1);
  assert.match(xml,/<probe:left\s*\/><w:r probe:state="seen"><w:rPr>.*?<probe:property probe:key="k"\s*\/><\/w:rPr><w:t>START  a核pha<\/w:t><\/w:r><probe:right\s*\/>/u);
  assert.deepEqual(opaque(reopened),expected);
  assert.equal(packageView(reopened).part.origin,'source');
  artifact('docx-16-core-extensions.docx',bytes);
});

test('DOCX-K-010 empty 86, native blank and a DOTX draft can all be edited before the first write',()=>{
  const template=readFileSync(join(input,'docx-41-identity.dotx'));
  const reference=sample('docx-86-empty-paper.docx');
  const blank=createDocxDraftSession(),fromTemplate=createDocxDraftSession('Local.docx',template);
  const first=s=>s.ast().word.blocks.find(b=>b.type==='paragraph');
  assert.equal(first(reference).text,first(blank).text);
  assert.equal(blank.state().sourceHash,undefined);
  assert.equal(fromTemplate.state().dirty,true);
  assert.equal(fromTemplate.ast().container.identity,'document');
  assert.equal(open('Original.dotx',template).ast().container.identity,'template');
  assert.throws(()=>createDocxDraftSession('Draft.docx',readFileSync(join(input,'docx-41-identity.dotm'))),/macro-free/);
  for(const [label,s] of [['86',reference],['blank',blank],['41',fromTemplate]]){
    const prior=s.ast(), target=first(s),message='先输入再保存';
    const read=()=>readDocxAgentView(s.ast(),{scope:'paragraph',id:target.id}).word.text;
    noArchive(capture(()=>{
      assert.equal(read(),target.text);
      s.apply({kind:'word.editTextSelection',paragraphId:target.id,startOffset:0,endOffset:0,text:message});
      assert.equal(read(),message+target.text);
      const typed=s.ast();
      s.apply({kind:'word.insertTable',afterParagraphId:target.id,rows:2,columns:2});
      assert.equal(s.ast().word.blocks.filter(b=>b.type==='table').length,prior.word.blocks.filter(b=>b.type==='table').length+1);
      assert.ok(s.undo());assert.strictEqual(s.ast(),typed);
      assert.ok(s.undo());assert.strictEqual(s.ast(),prior);
      assert.equal(s.state().dirty,label!=='86');
      s.redo();s.redo();
    }));
    const output=s.save(),again=open('Saved.docx',output);
    assert.equal(again.ast().container.identity,'document');
    assert.equal(first(again).text,message+target.text);
    assert.equal(s.state().dirty,false);
    assert.deepEqual(again.ast().container.relationshipSets,s.ast().container.relationshipSets);
    artifact('docx-'+label+'-draft.docx',output);
  }
  assert.deepEqual(template,readFileSync(join(input,'docx-41-identity.dotx')));
});

test('DOCX-K-003/074 node, resource and cursor references cannot be reused across 23 copies or reopen',()=>{
  const name='docx-23-valve-marker-pictures.docx';
  const first=sample(name),second=sample(name);
  assert.notEqual(first.state().id,second.state().id);
  assert.equal(first.state().sourceHash,second.state().sourceHash);
  const paragraph=first.ast().word.blocks.find(b=>b.type==='paragraph' && b.text);
  const query={scope:'paragraph',id:paragraph.id};
  const {nodeRef,text}=first.read(query).word;
  const resources=first.read({scope:'resources'}).word.items;
  const image=resources.find(x=>x.path==='word/media/image1.png')??resources[0];
  const body=first.read({scope:'body',limit:1}).word;
  assert.match(nodeRef,/^[0-9a-f]{64}$/u);
  assert.match(image.nodeRef,/^[0-9a-f]{64}$/u);
  assert.ok(body.nextCursor);
  const asset=first.readPreviewResource(image.path,image.nodeRef);
  assert.ok(asset.bytes.length);
  assert.equal(first.read({...query,nodeRef}).word.text,text);
  assert.equal(first.read({scope:'resources',id:image.id,nodeRef:image.nodeRef}).word.item.path,image.path);
  const insert={kind:'word.editTextSelection',paragraphId:paragraph.id,startOffset:0,endOffset:0,text:'同',nodeRef};
  const deny=s=>{
    const base=s.state(), original=s.ast();
    for(const action of [
      ()=>s.read({...query,nodeRef}),()=>s.read({scope:'resources',id:image.id,nodeRef:image.nodeRef}),
      ()=>s.readPreviewResource(image.path,image.nodeRef),()=>s.apply(insert),()=>s.plan(insert),
      ()=>s.apply({kind:'document.batch',commands:[{kind:'word.insertParagraph',text:'不可提交'},insert]})
    ])assert.throws(action,{code:'docx-reference-mismatch'});
    assert.throws(()=>s.read({scope:'body',cursor:body.nextCursor}),/续读/);
    assert.deepEqual(s.state(),base);
    assert.strictEqual(s.ast(),original);
  };
  deny(second);
  assert.throws(()=>first.read({...query,nodeRef,reviewMode:'original'}),{code:'docx-reference-mismatch'});
  assert.throws(()=>first.readPreviewResource(image.path,nodeRef),{code:'docx-reference-mismatch'});
  first.apply(insert);
  assert.equal(first.read(query).word.text,'同'+text);
  first.undo();deny(first);
  first.close();
  assert.throws(()=>first.read(query),{code:'docx-closed'});
  const again=sample(name);
  deny(again);
  assert.equal(again.read(query).word.text,text);
  again.close();second.close();
});

test('DOCX-K-156/249 replacing pictures bounds retained media while preserving shared references and save identity',async()=>{
  const {crc32}=await import('node:zlib');
  const name='docx-23-valve-marker-pictures.docx', source=readFileSync(join(input,name));
  const original=readFileSync(join(input,'docx-72-berth-route.png'));
  const picture=i=>{
    // A valid PNG tEXt chunk keeps the sample on disk untouched.
    const chunk=Buffer.concat([Buffer.from('tEXtNote\0'),Buffer.alloc(320*1024,65+i)]);
    const word=n=>{const v=Buffer.alloc(4);v.writeUInt32BE(n);return v};
    return Buffer.concat([original.subarray(0,-12),word(chunk.length-4),chunk,word(crc32(chunk)),original.subarray(-12)]);
  };
  const images=Array.from({length:6},(_,i)=>picture(i));
  const payload=images[0].length;
  const report=[];
  const current=(s,id='1')=>s.ast().word.blocks.flatMap(b=>b.runs??[]).find(r=>r.image?.drawingId===id).image.resourceId;
  const data=(s,id)=>s.readPreviewResource(current(s,id)).bytes;
  const op=i=>({kind:'word.replaceImage',drawingId:'1',fileName:'probe-'+i+'.png',
    mimeType:'image/png',base64:images[i].toString('base64')});
  assert.throws(()=>open(name,source,{maxUndoResourceBytes:-1}),/maxUndoResourceBytes/u);
  for(let iteration=0;iteration<3;iteration++){
    const s=open(name,source,{maxUndoResourceBytes:payload*2,maxUndoEntries:3});
    const pinned=data(s,'2'),measurements=[];
    let last, saved;
    for(let i=0;i<images.length;i++){
      const events=capture(()=>s.apply(op(i)));
      noArchive(events);
      if(last)assert.throws(()=>s.readPreviewResource(last));
      last=current(s);
      assert.deepEqual(data(s),images[i]);
      assert.deepEqual(data(s,'2'),pinned);
      const usage=s.historyUsage();
      assert.ok(usage.retainedBytes<=payload*2);
      assert.ok(usage.undo<=3);
      assert.equal(usage.retainedBytes,payload*Math.min(2,i));
      assert.equal(s.state().revision,i+1);
      if(i===4)saved=s.save();
      measurements.push(usage);
    }
    assert.equal(s.state().dirty,true);
    assert.equal(s.historyUsage().undo,2);
    assert.equal(s.undo(),true);assert.deepEqual(data(s),images[4]);
    assert.equal(s.state().dirty,false);assert.deepEqual(s.serialize(),saved);
    assert.equal(s.undo(),true);assert.deepEqual(data(s),images[3]);
    assert.equal(s.undo(),false);
    assert.equal(s.redo(),true);assert.deepEqual(data(s),images[4]);
    assert.equal(s.redo(),true);assert.deepEqual(data(s),images[5]);
    const output=s.save(), again=open(name,output);
    assert.deepEqual(data(again),images[5]);assert.deepEqual(data(again,'2'),pinned);
    const media=Object.keys(unzipSync(output)).filter(path=>/probe-\d\.png$/u.test(path));
    assert.deepEqual(media,[current(again)]);
    again.close();s.close();
    assert.equal(s.historyUsage().retainedBytes,0);
    assert.equal(s.historyUsage().undo,0);
    report.push({iteration,measurements,afterClose:s.historyUsage()});
  }
  const zero=open(name,source,{maxUndoEntries:0});
  zero.apply(op(0));assert.equal(zero.undo(),false);
  assert.deepEqual(data(zero),images[0]);zero.close();
  artifact('media-retention.json',JSON.stringify(report,null,2));
});
