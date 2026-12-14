import {test} from 'node:test';
import assert from 'node:assert/strict';
import {createHash} from 'node:crypto';
import {execFileSync} from 'node:child_process';
import {join,resolve} from 'node:path';
import {pathToFileURL} from 'node:url';
import {mkdirSync,readFileSync,writeFileSync} from 'node:fs';

const fixtures=resolve(process.argv[2]);
const output=resolve(process.argv[3]);
mkdirSync(output,{recursive:true});
const modules=resolve(process.env.MOKREW_DOCUMENT_TREE??'dist/tree','node_modules/@mokrew/growth.document.pdf/dist/engine/pdfRuntime');
const load=path=>import(pathToFileURL(join(modules,path+'.js')));
const {parsePdfDocumentAst:parse,compilePdfDocumentAst:compile}=await load('document/pdfDocumentAst');
const {createPdf2DocumentSession:open,previewPdfDocumentAstCommand:stage}=await load('editing/pdfDocumentSession');
const {readPdfAgentAst:read}=await load('document/pdfAgentAst');
const {createPdfPreviewDocumentSourceFromAst:render}=await load('pdfEngine');
const {invertPdfMatrix:invert}=await load('geometry/pdfGeometry');
const {pdfPageUserSpaceTransform:transform,pdfPageViewportSize:size}=await load('geometry/pdfPageGeometry');
const sample='pdf-50-canal-native-links-bookmarks-and-text.pdf';
const get=name=>readFileSync(join(fixtures,name));
const sha=bytes=>createHash('sha256').update(bytes).digest('hex');
const write=(name,value)=>writeFileSync(join(output,name),value);
const report=(name,data)=>write(name+'.json',JSON.stringify(data,null,2));
const session=(name=sample)=>open(name,get(name));
const query=(ast,scope,options={})=>read(ast,{scope,...options});

const {evictPdfContentCache:clear}=await load('document/pdfDocumentContentAst');
const fixture='pdf-88-tagged-and-inferred-word-conversion.pdf';
const paragraphs=(a,options={})=>query(a,'paragraphs',options).items;
const byNode=(a,nodeId)=>paragraphs(a,{nodeId});
test('PDF-K-026/101/102/103/104/109/110 tagged and untagged physical lines, reverse lookup and single-character write',()=>{
  const s=session(fixture),a=s.ast();
  const first=paragraphs(a),second=paragraphs(a,{page:2});
  assert.deepEqual(first.map(p=>p.text),['Harbor operations','Gate 2 stays closed until the second watch arrives.',
    'Departure','Proceed at slack tide.','Maritime clearance granted.']);
  assert.deepEqual(first.filter(p=>p.headingLevel).map(p=>p.headingLevel),[1,2]);
  assert.deepEqual(second.map(p=>p.text),['The untagged second page has two physical lines in one paragraph.',
    'This line starts a new paragraph.']);
  assert.equal(first[1].confidence,'authored');
  assert.equal(second[0].confidence,'inferred');
  for (const p of [first[1],second[0]]) {
    assert.equal(p.parts.length,2);
    const offset=p.parts[0].text.length;
    assert.deepEqual(p.boundaries,[{offset,kind:'wrap',length:1,source:'inferred'}]);
    for(const part of p.parts) {
      assert.equal(p.text.slice(part.groupStart,part.groupEnd),part.text);
      assert.equal(query(a,'node',{nodeId:part.selection.nodeId}).node.operands[0],part.text);
      assert.deepEqual(byNode(a,part.selection.nodeId),[p]);
    }
  }
  for(const term of ['the second','has two']) assert.equal(query(a,'search',{query:term}).items.length,1);
  const target=first[1].parts[0].editTarget;
  const changed='Gate 3 stays closed until the';
  s.apply({operation:'replaceText',pageNumber:1,target,text:changed});
  const b=s.ast();
  const edited=byNode(b,target.nodeId);
  assert.equal(edited[0].text,changed+' second watch arrives.');
  assert.equal(query(b,'search',{query:'Gate 2'}).items.length,0);
  const facts=(ast,options)=>paragraphs(ast,options).map(p=>[p.text,p.parts.map(part=>[part.text,part.bounds])]);
  assert.deepEqual(facts(a,{page:2}),facts(b,{page:2}));
  assert.deepEqual(facts(a,{}).slice(2),facts(b,{}).slice(2));
  assert.deepEqual(first[1].parts[1].bounds,edited[0].parts[1].bounds);
  clear(b.model);
  assert.deepEqual(byNode(b,target.nodeId),edited);
  s.undo();
  clear(a.model);
  assert.deepEqual(paragraphs(s.ast()),first);
  s.redo();
  const bytes=compile(s.ast());
  const expected=facts(s.ast(),{lastPage:2});
  s.close();
  write('revised.pdf',bytes);
  assert.deepEqual(facts(parse(bytes),{lastPage:2}),expected);
  const external=execFileSync(process.env.MOKREW_PDF_VERIFY_PYTHON??'python3',['-c',String.raw`import pymupdf,sys,hashlib,json
old,new=[pymupdf.open(p) for p in sys.argv[1:]]
def h(page):return hashlib.sha256(page.get_pixmap().samples).hexdigest()
assert h(old[1])==h(new[1])
assert new[0].search_for('Gate 3') and not new[0].search_for('Gate 2')
for term in ['Harbor operations','second watch arrives.','Departure','Proceed at slack tide.']:
 assert old[0].search_for(term)==new[0].search_for(term)
print(json.dumps([h(old[1]),h(new[1])]))`,join(fixtures,fixture),join(output,'revised.pdf')],{encoding:'utf8'});
  report('paragraphs',{fixture,before:first[1],inferred:second[0],after:edited[0],output:sha(bytes),page2:JSON.parse(external)});
});

test('PDF-K-101/102/103/104/110 fragmented words, lists and disjoint price rows remain distinguishable when pages move',()=>{
  const name='pdf-core-mokrew-k102-fragments-20261214-a62c.pdf';
  const s=session(name),a=s.ast();
  const groups=paragraphs(a,{lastPage:4});
  assert.deepEqual(groups.map(p=>p.text),Array(4).fill('CANAL 42'));
  assert.deepEqual(groups.map(p=>p.parts.length),[1,8,3,2]);
  for (const group of groups) {
    assert.equal(group.boundaries.length,0);
    for (const part of group.parts) {
      assert.deepEqual(byNode(a,part.selection.nodeId),[group]);
      assert.equal(group.text.slice(part.groupStart,part.groupEnd),part.text);
    }
  }
  const id=groups[1].parts[2].selection.nodeId;
  s.apply({operation:'movePage',pageNumber:2,position:1});
  const b=s.ast();
  assert.equal(byNode(b,id)[0].page,1);
  assert.equal(byNode(b,id)[0].pageId,groups[1].pageId);
  clear(b.model);
  assert.equal(byNode(b,id)[0].page,1);
  s.undo();
  assert.equal(byNode(s.ast(),id)[0].page,2);
  s.redo();
  const saved=compile(s.ast());
  s.close();
  assert.deepEqual(paragraphs(parse(saved),{lastPage:4}).map(p=>p.parts.length),[8,1,3,2]);
  write('reordered.pdf',saved);
  const lists=paragraphs(parse(get('pdf-67-native-accessible-reading.pdf')));
  assert.deepEqual(lists.filter(i=>i.listItem).map(i=>i.text),['1.','Inspect arrival manifest','2.','Weigh verified cargo']);
  const table=paragraphs(parse(get('pdf-84-tagged-and-ruled-table-conversion.pdf')));
  assert.deepEqual(table.filter(i=>i.confidence==='low').map(i=>i.text),
    ['Vessel','Depth','Tide','Skua','5.25','High','Tern','-3','Low']);
  report('reverse',{name,fixture:sha(get(name)),pages:groups.map(p=>[p.page,p.parts.length]),saved:sha(saved)});
});

test('PDF-K-001/002 derivation policy changes paragraphs but never the physical text, source, history or dirty state',async()=>{
  const s=session(fixture);
  const observe=async()=>{
    const a=s.ast(),name='layout.pdf';
    const before=compile(a);
    const state=()=>[s.history.length,s.cursor,s.cleanCursor,s.cursor!==s.cleanCursor,a.revision];
    const initial=state();
    const old=query(a,'text',{lastPage:2});
    const ids=old.items.flatMap(i=>i.astSelection?[i.astSelection.nodeId]:i.nativeSources.map(v=>v.selection.nodeId));
    const nodes=ids.map(nodeId=>query(a,'node',{nodeId}));
    const replacement=old.items.find(i=>i.actualText);
    assert.equal(replacement.editTarget,undefined);
    const originalId=replacement.nativeSources[0].selection.nodeId;
    assert.equal(byNode(a,originalId)[0].text,'Maritime clearance granted.');
    assert.equal(query(a,'node',{nodeId:originalId}).node.operands[0],'all clear token');
    const view=render(name,a);
    const screen=await view.createPreviewSnapshot((_,id)=>id,{pageLimit:2});
    const lines=paragraphs(a,{lastPage:2,grouping:'lines'});
    assert.equal(lines.length,9);
    assert.equal(lines[1].text,'Gate 2 stays closed until the');
    assert.equal(lines[2].text,'second watch arrives.');
    assert.throws(()=>query(a,'paragraphs',{grouping:'rewrite'}),/分析方式/u);
    view.clearResources();
    clear(a.model);
    const flow=paragraphs(a,{lastPage:2,grouping:'flow'});
    assert.equal(flow.length,7);
    const physical=items=>items.flatMap(g=>g.parts.map(p=>[p.selection,p.origin,p.bounds,p.text]));
    assert.deepEqual(physical(flow),physical(lines));
    assert.deepEqual(query(a,'text',{lastPage:2}),old);
    assert.deepEqual(ids.map(nodeId=>query(a,'node',{nodeId})),nodes);
    assert.deepEqual(state(),initial);
    assert.equal(s.ast(),a);
    assert.deepEqual(compile(a),before);
    assert.deepEqual((await render(name,a).createPreviewSnapshot((_,id)=>id,{pageLimit:2})).pages,screen.pages);
    return {initial,lines:lines.length,flow:flow.length,hash:sha(before)};
  };
  const clean=await observe();
  const run=query(s.ast(),'text').items[3];
  s.apply({operation:'replaceText',pageNumber:1,target:run.editTarget,text:'Outbound'});
  const dirty=await observe();
  assert.equal(clean.initial[3],false);
  assert.equal(dirty.initial[3],true);
  assert.notEqual(clean.hash,dirty.hash);
  assert.equal(sha(get(fixture)),clean.hash);
  report('derived',{fixture,clean,dirty});
});

test('PDF-K-030 distinguish incomplete, no-match, deadline, byte and mid-query cancellation without changing the tree',()=>{
  const filename='pdf-core-mokrew-k212-1000-pages-20261214-d4be.pdf';
  const bytes=get(filename);
  const ast=parse(bytes);
  const all=query(ast,'overview');
  const merged=[];
  const sizes=[];
  do {
    const reply=query(ast,'overview',{offset:merged.length,maxBytes:2048});
    sizes.push(Buffer.byteLength(JSON.stringify(reply)));
    assert.ok(sizes.at(-1)<=2048);
    assert.equal(reply.returned.offset,merged.length);
    assert.ok(reply.pages.length);
    merged.push(...reply.pages);
    if(reply.complete) break;
    assert.equal(reply.nextOffset,merged.length);
    assert.equal(reply.reason,'byte-limit');
  } while(merged.length<all.pages.length);
  assert.deepEqual(merged,all.pages);
  assert.equal(merged.length,1000);
  const search={scope:'search',query:'not-present-73'};
  assert.throws(()=>read(ast,{...search,timeoutMs:1}),{code:'PDF_QUERY_TIMEOUT'});
  assert.throws(()=>query(ast,'text',{maxBytes:1024}),{code:'PDF_QUERY_BYTES'});
  for(const extra of [{maxBytes:800},{limit:101},{timeoutMs:0},{timeoutMs:120001},
    {scope:'object',objectNumber:1,path:Array(17).fill('Root')}]) assert.throws(()=>read(ast,{...search,...extra}),RangeError);
  const ctrl=new AbortController();
  let count=0;
  const signal={throwIfAborted(){
    if(++count===9) ctrl.abort();
    ctrl.signal.throwIfAborted();
  }};
  assert.throws(()=>read(ast,search,{signal}),{name:'AbortError'});
  const empty=read(ast,{...search,page:1,lastPage:20});
  assert.equal(empty.complete,true);
  assert.deepEqual(empty.items,[]);
  assert.equal(empty.visited.length,20);
  assert.deepEqual(compile(ast),bytes);
  report('query-budget',{filename,sha:sha(bytes),total:merged.length,sizes,interrupted:count,retry:empty.visited});
});

test('PDF-K-103/107/108 repeated margins, signature and numeric columns, note links and page-local edits',()=>{
  const name='pdf-core-mokrew-k108-flow-20261214-6c4f.pdf';
  const s=session(name),a=s.ast();
  const all={lastPage:3,regions:'all'};
  const body={...all,regions:'body'};
  const original=paragraphs(a,all);
  const main=paragraphs(a,body);
  assert.deepEqual(original.map(p=>p.text),paragraphs(a,{lastPage:3}).map(p=>p.text));
  assert.equal(original.filter(p=>p.region.kind==='header').length,3);
  assert.equal(original.filter(p=>p.region.kind==='page-number').length,3);
  assert.equal(main.length,14);
  assert.deepEqual(main.slice(0,6).map(p=>p.text),['WATCH REPORT','Arrival time','Signature','4.95','17','The vessel needs a trans-']);
  assert.equal(main[0].region.kind,'body');
  assert.equal(main[12].text,'Quay log');
  assert.equal(main[12].region.kind,'body');
  assert.ok(main.slice(1,5).every(p=>p.confidence==='low'&&p.readOnly));
  assert.equal(main[6].continuation.text,'The vessel needs a transfer before noon.[1]');
  assert.deepEqual(main[6].continuation.from.selections,[main[5].parts[0].selection]);
  assert.deepEqual(main[6].continuation.to.selections,[main[6].parts[0].selection]);
  assert.equal(main[7].region.kind,'caption');
  assert.equal(main[9].region.kind,'note');
  assert.equal(main[9].noteAnchor.id,main[6].id);
  assert.equal(main[10].continuation.kind,'list');
  assert.equal(main[10].continuation.from.id,main[8].id);
  assert.equal(main[11].region.level,2);
  assert.equal(main[11].continuation,undefined);
  const sliced=[];
  for (let offset=0;offset<main.length;offset+=3) sliced.push(...paragraphs(a,{...body,offset,limit:3}));
  assert.deepEqual(sliced,main);
  assert.equal(paragraphs(a,{page:1,regions:'body'}).length,8);
  assert.throws(()=>query(a,'text',{regions:'body'}),/段落/u);
  assert.deepEqual(paragraphs(a,{...body,nodeId:main[5].parts[0].selection.nodeId}),[main[5]]);
  const ledger=parse(get('pdf-core-mokrew-k113-ledger-20261214-d2c1.pdf'));
  const rows=paragraphs(ledger,{regions:'all',lastPage:5,limit:100});
  assert.equal(rows.filter(r=>r.region.kind==='header').length,5);
  assert.equal(rows.filter(r=>r.region.kind==='page-number').length,5);
  assert.ok(rows.some(r=>r.region.kind==='continued-title'));
  assert.equal(rows.filter(r=>r.text==='Approved by' && r.region.kind==='body').length,3);
  const bookmarkHeadings=[];
  for (const [sample,title] of [['pdf-01-operations-report.pdf','Operations report'],['pdf-10-facing-pages.pdf','Quay handoff guide'],
      ['pdf-11-native-presentation.pdf','Quay lift briefing']]) {
    const entries=paragraphs(parse(get(sample)),{regions:'all'}).filter(b=>b.region.kind==='heading');
    const selected=entries.find(b=>b.text===title);
    assert.equal(selected.region.reason,'outline-destination-and-title');
    assert.equal(selected.region.level,1);
    assert.ok(selected.region.bookmark);
    bookmarkHeadings.push([sample,title,selected.region]);
  }
  const tagged=paragraphs(parse(get(fixture)),{regions:'all'});
  assert.ok(tagged.some(r=>r.region.kind==='heading'&&r.region.reason==='structure'));
  const changed='The vessel needs a Trans-';
  s.apply({operation:'replaceText',pageNumber:1,target:main[5].parts[0].editTarget,text:changed});
  const after=paragraphs(s.ast(),body);
  assert.equal(after[5].text,changed);
  assert.equal(after[6].continuation.text,'The vessel needs a Transfer before noon.[1]');
  const physical=groups=>groups.map(g=>[g.text,g.parts.map(p=>p.bounds)]);
  assert.deepEqual(physical(after.slice(6)),physical(main.slice(6)));
  s.undo();
  assert.deepEqual(physical(paragraphs(s.ast(),body)),physical(main));
  s.redo();
  const bytes=compile(s.ast());
  s.close();
  write('linked.pdf',bytes);
  assert.deepEqual(physical(paragraphs(parse(bytes),body)),physical(after));
  const external=execFileSync(process.env.MOKREW_PDF_VERIFY_PYTHON??'python3',['-c',`import pymupdf,sys,hashlib,json
a,b=[pymupdf.open(p) for p in sys.argv[1:]]
assert len(a)==len(b)==3 and 'Trans-' in b[0].get_text()
def stamp(p): return hashlib.sha256(p.get_pixmap().samples).hexdigest()
assert all(stamp(a[i])==stamp(b[i]) and a[i].get_text()==b[i].get_text() for i in [1,2])
print(json.dumps([stamp(p) for p in b]))`,join(fixtures,name),join(output,'linked.pdf')],{encoding:'utf8'});
  const wrap=session(name);
  for(const [i,line] of [[5,'The vessel must stay'],[6,'here until noon.[1]']]) {
    const selected=paragraphs(wrap.ast(),body)[i];
    wrap.apply({operation:'replaceText',pageNumber:selected.page,target:selected.parts[0].editTarget,text:line});
  }
  const wrapped=paragraphs(wrap.ast(),body)[6].continuation;
  assert.equal(wrapped.kind,'wrap');
  assert.equal(wrapped.text,'The vessel must stay here until noon.[1]');
  wrap.undo();
  wrap.redo();
  const wrapBytes=compile(wrap.ast());
  write('wrap.pdf',wrapBytes);
  wrap.close();
  assert.equal(paragraphs(parse(wrapBytes),body)[6].continuation.text,wrapped.text);
  report('regions',{name,wrapped,bookmarkHeadings,original:original.map(p=>[p.page,p.text,p.region,p.continuation,p.noteAnchor]),sha:sha(bytes),hashes:JSON.parse(external)});
});
