import { editableOrderSample } from './docx-control-design-cases.mjs';
import assert from 'node:assert/strict';
import { createHash } from 'node:crypto';
import { channel } from 'node:diagnostics_channel';
import { mkdirSync, readFileSync, readdirSync, writeFileSync } from 'node:fs';
import { join, resolve } from 'node:path';
import { test } from 'node:test';
import { unzipSync, zipSync, strToU8, strFromU8 } from 'fflate';
import { createDocxDocumentSession as open } from '../dist/tree/node_modules/@mokrew/growth.document.docx/dist/engine/docxRuntime/session.js';

const root=join(resolve(process.argv[2]??process.env.MOKREW_TEST1_DIR),'__echoink_document_fixtures__','docx');
const output=process.argv[3];
const file=n=>readdirSync(root).find(f=>f.startsWith('docx-'+n+'-')&&f.endsWith('.docx'));
const bytes=n=>readFileSync(join(root,file(n)));
const sample=n=>open(file(n),bytes(n));
const q=(s,scope,params={})=>s.read({scope,...params}).word;
const digest=s=>q(s,'digest');
const base=s=>s.ast().word.blocks;
const sha=data=>createHash('sha256').update(data).digest('hex');
const archive=(n,modify)=>{
  const parts=unzipSync(bytes(n));
  const xml='word/document.xml';
  parts[xml]=strToU8(modify(strFromU8(parts[xml]),parts));
  return open(file(n),zipSync(parts));
};
function write(name,value) {
  if(!output)return;
  mkdirSync(output,{recursive:true});
  writeFileSync(join(output,name),value instanceof Uint8Array?value:JSON.stringify(value,null,2)+'\n');
}
function commit(s,cmd,check,label){
  const prior=s.ast();
  const status=s.state();
  const result=s.apply(cmd);
  assert.ok(result.changed,label);
  check(s);
  const after=s.ast();
  assert.equal(s.state().cursor,status.cursor+1);
  assert.ok(s.undo());assert.strictEqual(s.ast(),prior);
  assert.ok(s.redo());assert.strictEqual(s.ast(),after);
  const saved=s.save();
  write(label+'.docx',saved);
  const cold=open(status.filePath,saved);
  try {check(cold)} finally {cold.close()}
}
const p4='word:para:E0000003';
const edit=(id,text,from=0,to=from)=>({kind:'word.editTextSelection',paragraphId:id,startOffset:from,endOffset:to,text});
const batch=(...commands)=>({kind:'document.batch',commands});

test('DOCX-K-011 compare effective formatting, relationships, structure and opaque payload independently',()=>{
  const s=sample('04'), peer=sample('04');
  const initial=digest(s);
  assert.deepEqual(digest(peer),initial);
  assert.match(initial.preserved,/^[0-9a-f]{64}$/);
  commit(s,{kind:'word.setRunFormat',paragraphId:p4,startOffset:0,endOffset:1,format:{fontSize:23}},doc=>{
    const d=digest(doc);
    for(const key of ['text','structure','relationships','preserved'])assert.equal(d[key],initial[key],key);
    assert.notEqual(d.semantic,initial.semantic);
    assert.notEqual(d.formatting,initial.formatting);
  },'k011-format');
  const opaque=x=>archive('04',xml=>xml.replace('</w:body>','<q:trace xmlns:q="urn:opaque" q:label="'+x+'"/></w:body>'));
  const a=opaque('one'),b=opaque('two');
  assert.equal(digest(a).text,digest(b).text);
  assert.notEqual(digest(a).preserved,digest(b).preserved);
  write('k011.json',{initial,formatted:digest(s),opaque:[digest(a),digest(b)]});
  for(const doc of [s,peer,a,b])doc.close();
});

test('DOCX-K-012/046 pending work cannot revive a closed session, failure categories omit text',async()=>{
  const s=sample('04'),word='私密校对字串-4037',events=[];
  const trace=channel('mokrew.docx.engine'),log=e=>events.push(e);
  trace.subscribe(log);
  try {
    const before=s.state(),statuses=[];
    const deny=(fn,category)=>{
      assert.throws(fn,e=>{
        assert.equal(e.category,category,e.message);
        statuses.push({category:e.category,action:e.action,retryable:e.retryable});
        return true;
      });
      assert.deepEqual(s.state(),before);
    };
    deny(()=>s.read({scope:'bad-scope'}),'invalid-structure');
    deny(()=>s.apply({kind:'word.unsupportedEdit',text:word}),'unsupported');
    deny(()=>s.apply(edit(p4,word),{expectedRevision:99}),'conflict');
    deny(()=>s.apply(edit('word:para:DEAD0000',word)),'target-missing');
    deny(()=>s.apply(edit(p4,word,-1,4)),'invalid-structure');
    deny(()=>s.read({scope:'search',query:word},AbortSignal.abort()),'cancelled');
    deny(()=>s.readPreviewResource('word/media/missing.png'),'resource');
    const signed='docx-41-signed-ledger.docx',locked=open(signed,readFileSync(join(root,signed)));
    const old=locked.state();
    deny(()=>locked.apply(edit(p4,word)),'read-only');
    assert.deepEqual(locked.state(),old);
    locked.close();
    assert.ok(!JSON.stringify(events).includes(word));
    write('k046.json',{statuses,events});
  } finally { trace.unsubscribe(log) }
  const plan=s.plan(edit(p4,word));
  const pending=s.validateSchema();
  s.close();
  await assert.rejects(pending,{code:'docx-closed'});
  const checks=[()=>s.read({scope:'search',query:word}),s.plan,s.state,s.entries,s.preview,s.undo,s.redo,s.previewMailMerge,s.exportMailMerge,plan.ast,plan.confirm,()=>s.readPreviewResource('word/media/a.png')];
  for(const invoke of checks)assert.throws(invoke,{code:'docx-closed'});
  const again=sample('04');
  assert.equal(q(again,'search',{query:word}).items.length,0);
  assert.equal(again.state().cursor,0);
  again.close();
});

test('DOCX-K-024 grid ownership across two columns, a vertical continuation and two nesting levels',()=>{
  const s=sample('43'),nested=sample('20');
  const t=base(s).find(b=>b.rows),ids=t.rows.slice(1,3).flatMap(r=>r.cells.slice(0,2).map(c=>c.id));
  commit(s,{kind:'word.mergeTableCells',tableId:t.id,cellIds:ids,startCellId:ids[0],endCellId:ids.at(-1)},doc=>{
    const id=base(doc).find(b=>b.rows).id;
    const cols=[1,2].map(column=>q(doc,'table',{id,column}));
    assert.deepEqual(cols[0].items[1].cells,cols[1].items[1].cells);
    const master=cols[0].items[1].cells[0];
    for(const col of cols){
      assert.equal(col.items[2].cells[0].masterCellId,master.id);
      assert.equal(col.depth,1);
      assert.equal(master.rowSpan,2);
      assert.equal(master.colSpan,2);
    }
  },'k024-merged');
  const outer=base(nested).find(b=>b.rows?.some(r=>r.cells.some(c=>c.blocks.some(b=>b.rows))));
  const parent=q(nested,'table',{id:outer.id,limit:100});
  const inner=parent.items.flatMap(r=>r.cells).find(c=>c.nestedTableIds.length);
  const child=q(nested,'table',{id:inner.nestedTableIds[0]});
  assert.equal(child.depth,2);
  assert.deepEqual(child.tablePath,[outer.id]);
  assert.equal(child.cellId,inner.id);
  assert.ok(!child.items.some(row=>parent.items.some(r=>r.id===row.id)));
  write('k024.json',{parent,child});
  s.close();nested.close();
});

test('DOCX-K-025/089 inspect a single character, the inherited style path, mixed states and independent font slots',()=>{
  const s=sample('18'),p=base(s).find(b=>b.text?.startsWith('Transfer entry'));
  const slice=(doc,id,offset=1,limit=1)=>q(doc,'paragraph',{id,offset,limit,explainFormat:true});
  const initial=slice(s,p.id);
  assert.equal(initial.format.common.bold,false);
  assert.ok(initial.format.paragraph.chain.some(layer=>layer.id==='MeasurementBase'));
  assert.ok(slice(s,p.id,0,p.text.length).format.mixed.includes('bold'));
  s.apply({kind:'word.updateStyle',styleId:'TransferNote',runFormat:{bold:null}});
  assert.equal(slice(s,p.id).format.common.bold,true);
  commit(s,{kind:'word.updateStyle',styleId:'MeasurementBase',runFormat:{bold:false}},doc=>{
    assert.equal(slice(doc,p.id).format.common.bold,false);
    assert.ok(slice(doc,p.id,0,p.text.length).runs.some(r=>r.directFormat?.bold===true));
  },'k025-parent');
  const m=sample('04');
  const mixed=base(m).find(b=>b.text?.includes('中文标点'));
  const fonts=(doc)=>slice(doc,mixed.id,0,mixed.text.length).runs;
  const old=fonts(m);
  commit(m,{kind:'word.setRunFormat',paragraphId:mixed.id,startOffset:0,endOffset:mixed.text.length,format:{eastAsiaFont:'Songti SC'}},doc=>{
    const now=fonts(doc);
    for(const r of now){
      const before=old.find(prev=>prev.startOffset<=r.startOffset && prev.endOffset>r.startOffset);
      for(const key of ['asciiFont','highAnsiFont','complexScriptFont','complexScriptFontSize','rightToLeft','language','bidiLanguage','eastAsiaLanguage'])assert.equal(r[key],before[key],key);
      assert.equal(r.eastAsiaFont,'Songti SC');
    }
  },'k089-chinese');
  write('k025-089.json',{initial,old,after:fonts(m)});
  m.close();s.close();
});

test('DOCX-K-031 bound UTF-8 results, page over a wide row, and stop at a cooperative read deadline',()=>{
  const table='<w:tbl><w:tblGrid>'+('<w:gridCol w:w="100"/>').repeat(42)+'</w:tblGrid><w:tr>'+
    Array.from({length:42},(_,i)=>'<w:tc><w:p><w:r><w:t>'+i+'中</w:t></w:r></w:p></w:tc>').join('')+'</w:tr></w:tbl>';
  const text='😃👩‍💻e\u0301甲'.repeat(210);
  const s=archive('04',xml=>xml.replace('<w:body>','<w:body>'+table+'<w:p><w:r><w:t>'+text+'</w:t></w:r></w:p>'));
  const [t,p]=base(s);
  const state=s.state();
  function pages(scope,id) {
    let cursor;
    const seen=new Set(),results=[];
    do {
      const response=s.read({scope,id,limit:scope==='paragraph'?8000:100,maxBytes:3072,cursor});
      const n=Buffer.byteLength(JSON.stringify(response));
      assert.ok(n<=3072);
      cursor=response.word.nextCursor;
      assert.equal(response.word.complete,!cursor);
      assert.ok(!seen.has(cursor));
      seen.add(cursor);
      results.push(response.word);
    } while(cursor);
    assert.ok(results.length>1);
    return results;
  }
  const grid=pages('table',t.id),chunks=pages('paragraph',p.id);
  assert.deepEqual(grid.flatMap(r=>r.items[0].cells.map(c=>c.id)),t.rows[0].cells.map(c=>c.id));
  assert.equal(chunks.map(chunk=>chunk.text).join(''),text);
  const trace=channel('mokrew.docx.engine');
  const delay=e=>{if(e.stage==='read-query')Atomics.wait(new Int32Array(new SharedArrayBuffer(4)),0,0,4)};
  trace.subscribe(delay);
  try{assert.throws(()=>s.read({scope:'search',query:'甲',timeoutMs:1}),{code:'docx-read-timeout'})}
  finally{trace.unsubscribe(delay)}
  assert.equal(q(s,'search',{query:'甲',limit:1}).items[0].paragraphId,p.id);
  assert.deepEqual(s.state(),state);
  write('k031.json',{grid:grid.map(g=>g.items[0].cells.length),text:chunks.map(c=>[c.startOffset,c.endOffset])});
  s.close();
});

test('DOCX-K-069/251 opening a multi-image copy pins the ZIP, inflates a requested image only once, and preserves unseen media',()=>{
  const name=file('24'),input=bytes('24'),parts=unzipSync(input);
  const events=channel('mokrew.docx.engine');
  let count=0;
  const listener=e=>{if(e.stage==='inflate-media')count++};
  events.subscribe(listener);
  try {
    const s=open(name,input);
    input.fill(0);
    q(s,'overview');
    const resources=q(s,'resources').items;
    assert.ok(resources.length>=3);
    assert.equal(count,0);
    const image=base(s).find(block=>block.type==='image');
    assert.ok(Object.isFrozen(image));
    const {id}=resources[0];
    const source=image.pictureSources;
    assert.equal(source.preview.partPath,id);
    assert.ok(source.preview.width>0 && source.preview.height>0);
    assert.ok(Object.isFrozen(source)&&Object.isFrozen(source.preview));
    assert.throws(()=>{source.preview.width=0},TypeError);
    assert.equal(count,1);
    const resource=s.readPreviewResource(id);
    assert.equal(count,1);
    const binary=resource.bytes??resource;
    assert.equal(sha(binary),sha(parts[id]));
    binary.fill(0);
    assert.equal(sha(s.readPreviewResource(id).bytes??s.readPreviewResource(id)),sha(parts[id]));
    assert.equal(count,1);
    const p=base(s).find(b=>b.type==='paragraph'&&b.text?.length>2&&!b.runs.some(r=>r.image));
    s.apply(edit(p.id,'河'));
    assert.equal(count,1);
    assert.ok(s.undo());assert.ok(s.redo());
    const saved=s.save(),after=unzipSync(saved);
    for(const {id} of resources)assert.equal(sha(parts[id]),sha(after[id]));
    write('k069.docx',saved);
    write('k069.json',{onOpen:0,afterReading:1,afterSave:count,parts:resources.map(({id})=>[id,sha(parts[id])])});
    const reopened=open(name,saved);
    assert.equal(q(reopened,'paragraph',{id:p.id}).text,'河'+p.text);
    reopened.close();
    s.close();
  } finally {events.unsubscribe(listener)}
});

test('DOCX-K-070 dependency inventory never follows an external target, unchanged embeds and previews survive edits',()=>{
  const s=sample('48'),parts=unzipSync(bytes('48'));
  const links=doc=>q(doc,'package',{dependencies:true,limit:100}).items;
  const dependencies=links(s);
  assert.ok(dependencies.some(r=>r.external&&r.status==='not-fetched'));
  assert.ok(dependencies.some(r=>r.type==='package'&&r.status==='embedded'));
  const p=base(s).find(b=>b.type==='paragraph'&&b.text?.length>1&&!b.runs.some(r=>r.image));
  commit(s,edit(p.id,'核'),doc=>{
    assert.deepEqual(links(doc),dependencies);
    const after=unzipSync(doc.serialize());
    for(const item of dependencies)if(item.path)assert.deepEqual(after[item.path],parts[item.path]);
  },'k070');
  write('k070.json',dependencies);
  s.close();
});

test('DOCX-K-106 replace all occurrences in an immutable result set even when the replacement contains the search string',()=>{
  const s=sample('50');
  const query='valve';
  const hits=q(s,'search',{query,limit:100}).items;
  const expected=new Map(),ranges=hits.filter(h=>h.replacementCandidate);
  const replacement='valve室';
  assert.ok(ranges.length>=3);
  for(const hit of ranges.slice().reverse()){
    const prior=expected.get(hit.paragraphId)??q(s,'paragraph',{id:hit.paragraphId}).text;
    expected.set(hit.paragraphId,prior.slice(0,hit.startOffset)+replacement+prior.slice(hit.endOffset));
  }
  const change={kind:'word.replaceFoundRanges',ranges,replacement};
  commit(s,change,doc=>{
    for(const [id,text] of expected)assert.equal(q(doc,'paragraph',{id}).text,text);
    assert.equal(q(doc,'search',{query,limit:100}).items.length,hits.length);
  },'k106');
  const last=s.state();
  assert.throws(()=>s.apply(change));
  assert.deepEqual(s.state(),last);
  write('k106.json',{total:hits.length,replaced:ranges.length,skipped:hits.filter(h=>!h.replacementCandidate).map(h=>h.restriction)});
  s.close();
});

const {compareWordDocuments:compare}=await import('../dist/tree/node_modules/@mokrew/growth.document.docx/dist/engine/docxRuntime/wordComparison.js');
const {wordFindMatches}=await import('../dist/tree/node_modules/@mokrew/growth.web/dist/ui/word-advanced-find.js');

test('DOCX-K-206/207 compare, move, atomic merge and stale target',()=>{
  const s=sample('28'), name='docx-28-auxiliary-relay-revised.docx';
  const r=open(name,readFileSync(join(root,name)));
  const w=s.ast().word;
  const plan=compare(w,r.ast().word,w);
  const kinds=plan.changes.map(c=>c.kind);
  for(const k of ['text','run-format','paragraph-format','insert-paragraph','delete-paragraph'])assert.ok(kinds.includes(k),k);
  const shifted={...w,blocks:w.blocks.map((p,i)=>p.text?{...p,id:'word:para:810000'+(10+i)}:p)};
  assert.equal(compare(w,shifted,w).changes.length,0);
  const merge={kind:'word.applyComparisonEdits',edits:[...plan.edits.values()].slice(0,2)};
  commit(s,merge,d=>{
    const text=base(d).map(b=>b.text).join('\n');
    assert.match(text,/08:15/);assert.match(text,/green/);
    assert.equal(compare(d.ast().word,r.ast().word,d.ast().word).changes.length,plan.changes.length-2);
  },'k207');
  const prev=s.ast();
  assert.throws(()=>s.apply(merge),e=>e.code==='docx-comparison-conflict'&&!!e.paragraphId&&e.current!==e.expected);
  assert.strictEqual(s.ast(),prev);
  const mover=sample('28'),origin=mover.ast().word,blocks=[...origin.blocks];
  blocks.splice(7,0,...blocks.splice(4,1));
  const moves=compare(origin,{...origin,blocks},origin);
  assert.deepEqual(moves.changes.map(c=>c.kind),['move-paragraph']);
  commit(mover,{kind:'word.applyComparisonEdits',edits:[...moves.edits.values()]},d=>{
    assert.deepEqual(base(d).map(p=>p.text),blocks.map(p=>p.text));
  },'k206');
  write('k206.json',{kinds,shifted:0,moves:moves.changes.map(c=>c.kind)});
  s.close();r.close();mover.close();
});

test('DOCX-K-106 canonical spelling and emoji boundaries retain native UTF-16 offsets',()=>{
  const find=(text,query)=>wordFindMatches([{story:'body',paragraphs:[{id:p4,text,nodes:[],editable:true}]}],query,{matchCase:false,wholeWord:false});
  assert.equal(find('👩‍💻e\u0301x','👩').length,0);
  const hit=find('👩‍💻e\u0301x','é')[0].replace;
  assert.deepEqual([hit.startOffset,hit.endOffset,hit.expected],[5,7,'e\u0301']);
});

test('DOCX-K-107 change length, track comment endpoints and reject stale transforms',()=>{
  const s=sample('04');
  s.apply(edit(p4,'Straße A1! 题注'));
  const tx=(action,startOffset,endOffset)=>({kind:'word.transformText',action,paragraphId:p4,startOffset,endOffset,expected:q(s,'paragraph',{id:p4}).text});
  const upper=tx('upper',0,6);
  s.apply({kind:'word.addComment',startParagraphId:p4,endParagraphId:p4,startOffset:11,endOffset:13,text:'review',author:'A',date:'2026-12-13T09:00:00Z'});
  const check=(d,prefix)=>{
    const text=q(d,'paragraph',{id:p4}).text;
    assert.equal(text.slice(0,prefix.length),prefix);
    const {startOffset,endOffset}=q(d,'comments').items[0];
    assert.equal(text.slice(startOffset,endOffset),'题注');
  };
  commit(s,upper,d=>check(d,'STRASSE A1! 题注'),'k107a');
  const prior=s.ast();assert.throws(()=>s.apply(upper));assert.strictEqual(s.ast(),prior);
  commit(s,tx('fullWidth',8,11),d=>check(d,'STRASSE Ａ１！ 题注'),'k107b');
  commit(s,tx('halfWidth',8,11),d=>check(d,'STRASSE A1! 题注'),'k107c');
  s.close();
});
test('DOCX-K-012 close re-entrantly during query or media read and reopen without publishing stale data',()=>{
  const events=channel('mokrew.docx.engine');
  for(const stage of ['read-query','read-resource']){
    const s=sample('24'),id=q(s,'resources').items[0].id;
    const close=e=>{if(e.stage===stage)s.close()};
    events.subscribe(close);
    try{assert.throws(()=>stage==='read-query'?s.read({scope:'search',query:'input'}):s.readPreviewResource(id),{code:'docx-closed'})}
    finally{events.unsubscribe(close)}
    const live=sample('24');
    assert.ok(live.readPreviewResource(id).bytes.length);
    assert.equal(live.state().cursor,0);
    live.close();
  }
});

test('SV-14 closing the source during a field update, layout or save leaves an independent copy live',async()=>{
  const field={kind:'word.refreshFields'};
  const sample=()=>archive('23',xml=>xml.replace('<w:body>','<w:body><w:p>'+
    '<w:fldSimple w:instr="QUOTE &quot;Visible&quot;" w:dirty="1"><w:r><w:t>OLD</w:t></w:r></w:fldSimple></w:p>'));
  const peer=sample(),events=channel('mokrew.docx.engine');
  const baseline=peer.ast(),state=peer.state(),entry=q(peer,'resources').items[0];
  const digest=sha(peer.readPreviewResource(entry.path,entry.nodeRef).bytes);
  const check=()=>{
    assert.strictEqual(peer.ast(),baseline);
    assert.deepEqual(peer.state(),state);
    assert.equal(sha(peer.readPreviewResource(entry.path,entry.nodeRef).bytes),digest);
    assert.equal(peer.ast().word.fields[0].result,'OLD');
  };
  const results=[];
  try{
    for(const stage of ['command-start','command-changed','compile-archive','encode-xml']){
      const d=sample(),stages=[];
      const saving=['compile-archive','encode-xml'].includes(stage);
      if(saving){
        assert.ok(d.apply(field).changed);
        assert.equal(d.ast().word.fields[0].result,'Visible');
      }
      const observe=e=>{
        stages.push(e.stage);
        if(e.stage===stage)d.close();
      };
      events.subscribe(observe);
      try{
        assert.throws(()=>saving?d.serializeForSave():d.apply(field),{code:'docx-closed'});
        assert.ok(stages.includes(stage),stage);
        assert.ok(!stages.includes('publish'));
        assert.throws(()=>d.state(),{code:'docx-closed'});
        results.push({stage,stages});
      }finally{events.unsubscribe(observe);d.close()}
      check();
    }
    const d=sample();
    const requests=['paper','paper/print'].map(viewId=>d.scheduleWordFieldLayout(field,undefined,undefined,viewId));
    await new Promise(resolve=>setImmediate(resolve));
    const before=d.layoutStatus();
    assert.deepEqual(before,{started:2,cancelled:0,projected:2,published:0,pending:2});
    d.close();
    for(const request of requests)await assert.rejects(request,{code:'docx-closed'});
    const after=d.layoutStatus();
    assert.deepEqual(after,{started:2,cancelled:2,projected:2,published:0,pending:0});
    check();
    const plan=peer.plan(field);
    assert.equal(plan.ast().word.fields[0].result,'Visible');
    assert.ok(plan.confirm().changed);
    const bytes=peer.save();
    const cold=open(file('23'),bytes);
    try{
      assert.equal(cold.ast().word.fields[0].result,'Visible');
      assert.equal(sha(cold.readPreviewResource(entry.path).bytes),digest);
      assert.throws(()=>cold.readPreviewResource(entry.path,entry.nodeRef),{code:'docx-reference-mismatch'});
    }finally{cold.close()}
    write('sv14-close.json',{results,before,after,peer:sha(bytes),media:digest});
  }finally{peer.close()}
});

test('DOCX-K-031 comment text resumes at a whole grapheme boundary, with a cursor specific to the text',()=>{
  const s=sample('04'),text='👩‍💻e\u0301甲'.repeat(600);
  s.apply({kind:'word.addComment',startParagraphId:p4,endParagraphId:p4,startOffset:1,endOffset:3,text,author:'A',date:'2026-12-13T09:00:00Z'});
  const id=q(s,'comments').items[0].id;
  const state=s.state(),chunks=[];
  const boundaries=new Set([...new Intl.Segmenter('zh').segment(text)].map(r=>r.index));
  let cursor,offset=0;
  do{
    const response=s.read({scope:'comments',id,commentText:true,limit:1600,cursor,maxBytes:2048});
    assert.ok(Buffer.byteLength(JSON.stringify(response))<=2048);
    const part=response.word;
    assert.equal(part.startOffset,offset);
    assert.ok(part.endOffset>offset);
    assert.ok(boundaries.has(offset));
    chunks.push(part.text);
    cursor=part.nextCursor;
    offset=part.endOffset;
    if(cursor)assert.throws(()=>q(s,'comments',{id,cursor}));
  }while(cursor);
  assert.ok(chunks.length>1);
  assert.equal(chunks.join(''),text);
  assert.deepEqual(s.state(),state);
  write('k031-comment.json',{sizes:chunks.map(x=>x.length)});
  s.close();
});
test('DOCX-K-213 alias prefixes and two linked controls share one XML write',()=>{
  const name='docx-76-xml-control-mapping.docx',s=open(name,readFileSync(join(root,name)));
  const controls=d=>d.ast().word.contentControls;
  const [first,second]=controls(s);
  const cmd={kind:'word.setContentControlBinding',contentControlId:first.contentControlId,
    storeItemId:second.dataBinding.storeItemId,prefixMappings:'xmlns:alt="urn:echoink:inspection:forms"',
    xpath:second.dataBinding.xpath.replaceAll('fac:','alt:')};
  s.apply(cmd);
  const before=s.ast();
  assert.throws(()=>s.apply({...cmd,xpath:cmd.xpath+'/alt:missing[1]'}));
  assert.strictEqual(s.ast(),before);
  const prior=controls(s).map(c=>c.text);
  const change={kind:'word.updateContentControl',contentControlId:second.contentControlId,value:'码头 76-A'};
  commit(s,change,d=>{
    assert.equal(controls(d).length,2);
    for(const c of controls(d)){
      assert.equal(c.dataBinding.value,change.value);
      assert.equal(c.text,change.value);
      assert.equal(q(d,'controls',{id:c.contentControlId}).control.text,change.value);
    }
  },'k213');
  assert.ok(s.undo());
  assert.deepEqual(controls(s).map(c=>c.text),prior);
  assert.ok(s.redo());
  s.close();
});

test('DOCX-K-214 insert a repeated picture item, fill only its own XML node and remove the first',()=>{
  const name='sample1-content-controls-e2e.docx';
  const input=editableOrderSample(readFileSync(join(root,'../../__echoink_docx_e2e__',name)));
  const parts=unzipSync(input);
  const xml=strFromU8(parts['word/document.xml']);
  const picture=xml.match(/<w:drawing\b[^>]*>[\s\S]*?<\/w:drawing>/u)[0];
  const i=xml.indexOf('</w:sdtContent></w:sdt></w:sdtContent></w:sdt>',xml.indexOf('w:val="8211"'));
  assert.ok(i>0);
  const at=i+'</w:sdtContent></w:sdt>'.length;
  const variant=(xml.slice(0,at)+'<w:p><w:r>'+picture+'</w:r></w:p>'+xml.slice(at)).replace(picture,'');
  parts['word/document.xml']=strToU8(variant);
  const s=open(name,zipSync(parts));
  const rows=d=>d.ast().word.contentControls.filter(c=>c.title==='订单标题');
  const group=s.ast().word.contentControls.find(c=>c.id==='8200').contentControlId;
  const check=(d,values)=>{
    assert.deepEqual(rows(d).map(c=>c.text),values);
    assert.deepEqual(rows(d).map(c=>c.dataBinding.value),values);
    const raw=d.readPart('word/document.xml').toString();
    const ids=[...raw.matchAll(/<wp:docPr\b[^>]*?\bid="(\d+)"/gu)].map(m=>m[1]);
    assert.equal(new Set(ids).size,ids.length);
    assert.equal(ids.length,[...xml.matchAll(/<wp:docPr\b/gu)].length+values.length-2);
  };
  commit(s,{kind:'word.insertRepeatingSectionItem',contentControlId:group,itemIndex:0,position:'after',copy:true},
    d=>check(d,['Book','Book','Pen']),'k214a');
  commit(s,{kind:'word.updateContentControl',contentControlId:rows(s)[1].contentControlId,value:'台账'},
    d=>check(d,['Book','台账','Pen']),'k214b');
  commit(s,{kind:'word.deleteRepeatingSectionItem',contentControlId:group,itemIndex:0},
    d=>check(d,['台账','Pen']),'k214c');
  s.close();
});
test('DOCX-K-092 continue and restart only the requested numbered range',()=>{
  const s=sample('19'),p=base(s);
  const command={kind:'word.editList',startParagraphId:p[15].id,endParagraphId:p[16].id};
  const except=b=>b.filter((_,i)=>i!==15&&i!==16).map(p=>[p.numberingId,p.listMarker?.text]);
  const verify=(d,labels)=>{
    assert.deepEqual(base(d).slice(15,17).map(p=>p.listMarker?.text),labels);
    assert.deepEqual(except(base(d)),except(p));
  };
  verify(s,['7.','8.']);
  commit(s,{...command,action:'continue'},d=>verify(d,['4.','5.']),'k092-continue');
  commit(s,{...command,action:'restart',start:9},d=>verify(d,['9.','10.']),'k092-restart');
  s.close();
});

test('DOCX-K-094 repeat the same import, reuse style definitions and allocate list instances per insertion',()=>{
  for(const n of ['46','19']){
    const s=sample('04'),original=base(s),cmd={kind:'word.insertDocumentContent',base64:bytes(n).toString('base64')};
    const donor=sample(n),source=base(donor);
    const render=p=>[p.text,p.listMarker?.text,p.runs?.map(r=>[r.bold,r.color,r.fontSize,r.fontFamily])];
    const old=s.ast().word.numbering.instances.length;
    let first;
    for(let i=1;i<=2;i++)commit(s,cmd,d=>{
      const w=d.ast().word,added=w.blocks.slice(original.length);
      assert.deepEqual(w.blocks.slice(0,original.length).map(render),original.map(render));
      const labels=p=>p.map(b=>b.listMarker?.text).filter(Boolean);
      assert.deepEqual(labels(added),Array(i).fill(labels(source)).flat());
      const styles=w.styleSheet.styles.map(s=>s.id);
      assert.equal(styles.length,new Set(styles).size);
      const count=w.numbering.instances.length;
      if(!first)first={styles,instances:count-old};
      assert.deepEqual(styles,first.styles);
      assert.equal(count,old+first.instances*i);
      const defined=new Set(w.numbering.instances.map(n=>String(n.id)));
      for(const p of added)if(p.numberingId)assert.ok(defined.has(p.numberingId),p.numberingId);
    },'k094-'+n+'-'+i);
    donor.close();s.close();
  }
});

const {readChartWorkbookValues}=await import('../dist/tree/node_modules/@mokrew/document/dist/drawing/chartWorkbook.js');
test('DOCX-K-170/171 one chart point and title share an AST transaction and preserve adjacent series and axes',()=>{
  const s=sample('45');
  const view=d=>q(d,'charts',{id:q(d,'charts').items[0].id});
  const prior=view(s),id=prior.chart.drawingId;
  const chart=d=>base(d).flatMap(b=>b.runs??[]).find(r=>r.image?.drawingId===id).image.chart;
  const old=chart(s),values=prior.items[0].values.slice(),title='检验压力';
  values[1]=43;
  commit(s,{kind:'word.updateChart',drawingId:id,title,embeddedSeries:{plotIndex:0,seriesIndex:0,values}},d=>{
    const now=view(d);
    assert.equal(now.chart.title,title);
    assert.deepEqual(now.items[0].values,values);
    assert.deepEqual(now.items[1],prior.items[1]);
    assert.deepEqual(chart(d).axes,old.axes);
    assert.deepEqual(chart(d).plots[0].series[1],old.plots[0].series[1]);
    assert.deepEqual(readChartWorkbookValues(d.readPart(now.chart.workbook.partPath),now.items[0].valueFormula,3),values);
  },'k170');
  s.close();
});

test('DOCX-K-172 edit only a denominator and a matrix slot, compare every other OMML node',()=>{
  const s=sample('33');
  const math=d=>base(d).flatMap(p=>(p.runs??[]).filter(r=>r.math).map(r=>({paragraphId:p.id,...r.math})));
  const tree=d=>math(d).map(m=>m.ast);
  const expected=structuredClone(tree(s));
  for(const [index,path,text] of [[0,[0,1,0,0],'coefficient+8'],[3,[0,1,0,1,0,0,0],'A1']]){
    const m=math(s)[index];
    const leaf=path.reduce((node,i)=>node.children.filter(c=>c.kind==='element')[i],expected[index]);
    const prior=leaf.children[0].text;
    leaf.children[0].text=text;
    const change={kind:'word.editMathSlot',paragraphId:m.paragraphId,ordinal:m.ordinal,path,expected:prior,text};
    commit(s,change,d=>{
      assert.deepEqual(tree(d),expected);
      assert.ok(q(d,'equations',{id:m.id}).item.text.includes(text));
    },'k172-'+index);
    const snapshot=s.ast();
    assert.throws(()=>s.apply(change));
    assert.strictEqual(s.ast(),snapshot);
  }
  s.close();
});

test('DOCX-K-182 rename keeps both the anchor and page reference, duplicate names cannot overwrite',()=>{
  const s=sample('51'),mark=s.ast().word.bookmarks[0];
  const rename={kind:'word.renameBookmark',bookmarkId:mark.id,name:'HarborA'};
  s.apply(edit(mark.startParagraphId,'前言',0));
  const prior=s.ast();
  assert.throws(()=>s.apply({...rename,name:prior.word.bookmarks[1].name}));
  assert.strictEqual(s.ast(),prior);
  commit(s,rename,d=>{
    const w=d.ast().word;
    const b=w.bookmarks.find(x=>x.name===rename.name);
    assert.equal(b.startParagraphId,mark.startParagraphId);
    assert.ok(w.fields.some(f=>f.instruction?.includes('PAGEREF HarborA')));
    assert.ok(w.blocks.some(p=>p.runs?.some(r=>r.href==='#HarborA')));
    assert.equal(q(d,'bookmarks',{id:mark.id}).item.name,rename.name);
  },'k182a');
  commit(s,{kind:'word.deleteBookmark',bookmarkId:mark.id},d=>{
    const w=d.ast().word;
    assert.ok(!w.bookmarks.some(b=>b.id===mark.id));
    assert.ok(w.fields.some(f=>f.instruction?.includes('PAGEREF HarborA')));
  },'k182b');
  s.close();
});

test('DOCX-K-195 convert rich linked footnote to endnote and back, leaving neighboring notes intact',()=>{
  const s=sample('52');
  const signature=n=>[n.text,n.paragraphId,n.blocks.map(p=>p.runs.map(r=>[r.text,r.bold,r.italic,r.href,r.fontSize]))];
  const before=s.ast().word.footnotes.map(signature);
  const check=(d,end)=>{
    const w=d.ast().word;
    const notes=end?w.endnotes:w.footnotes;
    assert.deepEqual(signature(notes.find(n=>n.text===before[0][0])),before[0]);
    assert.deepEqual(signature(w.footnotes.find(n=>n.id==='8')),before[1]);
  };
  commit(s,{kind:'word.convertFootnoteToEndnote',noteId:'7'},d=>check(d,true),'k195a');
  const noteId=s.ast().word.endnotes.find(n=>n.text===before[0][0]).id;
  commit(s,{kind:'word.convertEndnoteToFootnote',noteId},d=>check(d,false),'k195b');
  s.close();
});
test('DOCX-K-171 a shared category refreshes both caches and the embedded worksheet atomically',()=>{
  const s=sample('45');
  const view=d=>q(d,'charts',{id:'11'});
  const before=view(s).items;
  const categories=['Batch 31','分组二','Batch 33'];
  const command=labels=>({kind:'word.updateChart',drawingId:'11',embeddedSeries:{plotIndex:0,seriesIndex:0,categories:labels}});
  const prior=s.ast();
  assert.throws(()=>s.apply(command(categories.slice(1))));
  assert.strictEqual(s.ast(),prior);
  commit(s,command(categories),d=>{
    const {chart,items}=view(d);
    assert.equal(items.length,2);
    for(const [i,item] of items.entries())assert.deepEqual(item,{...before[i],categories});
    const workbook=unzipSync(d.readPart(chart.workbook.partPath));
    const sheet=strFromU8(workbook['xl/worksheets/sheet1.xml']);
    assert.match(sheet,/<c\b[^>]*\br="A3"[^>]*>\s*<is>.*?分组二.*?<\/is><\/c>/su);
  },'k171');
  s.close();
});

test('DOCX-K-153 numeric and lexical row sorting retain the annotated cell and reject partial changes',()=>{
  const s=sample('43'),table=d=>base(d).find(b=>b.caption==='Pressure readings');
  const row=table(s).rows[1],p=row.cells[0].blocks[0];
  s.apply({kind:'word.addComment',startParagraphId:p.id,endParagraphId:p.id,startOffset:0,endOffset:5,
    text:'保留注释',author:'A',date:'2026-12-13T09:00:00Z'});
  const cmd={kind:'word.sortTableRows',tableId:table(s).id,column:1,order:'ascending',dataType:'number'};
  const check=(d,labels)=>{
    const rows=table(d).rows;
    assert.deepEqual(rows.map(r=>r.cells[0].blocks[0].text),['Checkpoint',...labels]);
    const c=q(d,'comments').items.find(n=>n.text==='保留注释');
    const target=rows.find(r=>r.cells[0].blocks[0].text==='Canal west').cells[0].blocks[0];
    assert.equal(c.startParagraphId,target.id);
    assert.equal(target.text.slice(c.startOffset,c.endOffset),'Canal');
  };
  commit(s,cmd,d=>check(d,['Canal east','Canal north','Canal yard','Canal west']),'k153a');
  commit(s,{...cmd,tableId:table(s).id,column:0,dataType:'text'},d=>check(d,['Canal east','Canal north','Canal west','Canal yard']),'k153b');
  const prior=s.ast();
  assert.throws(()=>s.apply({...cmd,tableId:table(s).id,column:80}));
  assert.strictEqual(s.ast(),prior);
  s.close();
});

test('DOCX-K-103 native tabs, protected spaces, soft hyphens and manual breaks survive adjacent input',()=>{
  const fragment='<w:p w14:paraId="10300001"><w:r><w:t xml:space="preserve"> A </w:t><w:tab/><w:t>\u00a0</w:t><w:noBreakHyphen/><w:softHyphen/><w:cr/><w:br/><w:t xml:space="preserve"> Z </w:t></w:r></w:p>';
  const s=archive('04',xml=>xml.replace('<w:body>','<w:body>'+fragment));
  const {id,text}=base(s)[0];
  const tokens=xml=>xml.match(/<w:(?:tab|noBreakHyphen|softHyphen|cr|br)\b[^>]*>/gu);
  assert.ok(text.includes('\t')&&text.includes('\u00a0'));
  commit(s,batch(edit(id,'乙',text.length-2),edit(id,'甲',2)),d=>{
    const value=base(d)[0].text;
    assert.equal(value,text.slice(0,2)+'甲'+text.slice(2,-2)+'乙'+text.slice(-2));
    assert.deepEqual(tokens(d.readPart('word/document.xml').toString().split('</w:p>')[0]),tokens(fragment));
  },'k103');
  s.close();
});

const {parseDocxDocumentAst}=await import('../dist/tree/node_modules/@mokrew/growth.document.docx/dist/engine/docxRuntime/parser/document.js');
test('DOCX-K-265 deterministic edit prefixes identify the first stale projection against an independent rebuild',()=>{
  const replay=inject=>{
    let seed=265;
    const s=sample('04'),entries=new Map(Object.entries(unzipSync(bytes('04'))));
    const ops=[];
    try{
      for(let i=0;i<14;i++){
        seed=(Math.imul(seed,1664525)+1013904223)>>>0;
        const p=base(s).find(p=>p.id===p4);
        const command=edit(p4,seed%2?'甲':'X',seed%(p.text.length+1));
        const prior=s.ast();
        ops.push(command);s.apply(command);
        const current=s.ast();
        const cold=parseDocxDocumentAst(entries,file('04'),current.xmlParts);
        // Simulate one missed invalidation by retaining just that paragraph
        // in the comparison projection, leaving the actual session intact.
        const view=inject===i?{...current.word,blocks:base(s).map(b=>b.id===p4?p:b)}:current.word;
        if(JSON.stringify(view)!==JSON.stringify(cold.word)){
          assert.notStrictEqual(prior,current);
          return {first:i+1,ops,source:sha(bytes('04'))};
        }
        assert.deepEqual(cold.container.relationshipSets,current.container.relationshipSets);
      }
      return {first:null,ops};
    }finally{s.close()}
  };
  const clean=replay(-1),again=replay(-1);
  assert.deepEqual(clean,again);
  assert.equal(clean.first,null);
  const fault=replay(6);
  assert.equal(fault.first,7);
  assert.deepEqual(clean.ops.slice(0,7),fault.ops);
  write('k265.json',{seed:265,clean,fault,minimalOperation:fault.ops.at(-1)});
});

test('DOCX-K-267 minimal canonical spelling regression, one adjacent grapheme on either side',async()=>{
  const input='甲e\u0301乙';
  const query=(find,needle)=>find([{story:'body',paragraphs:[{id:p4,text:input,nodes:[],editable:true}]}],needle,{matchCase:false,wholeWord:false});
  const probes=['甲é','é','é乙'];
  const results=probes.map(n=>query(wordFindMatches,n)[0].replace);
  assert.deepEqual(results.map(v=>[v.startOffset,v.endOffset]),[[0,3],[1,3],[1,4]]);
  const known=new URL('../tmp/docx-core/e1d16d5/dist/tree/node_modules/@mokrew/growth.web/dist/ui/word-advanced-find.js',import.meta.url);
  const {existsSync}=await import('node:fs');
  let old;
  if(existsSync(known)){
    const previous=await import(known);
    old=probes.map(n=>query(previous.wordFindMatches,n).length);
    assert.deepEqual(old,[0,0,0]);
  }
  write('k267.json',{input,probes,baseline:'e1d16d5',old,results});
});
const {wordParagraphInsets}=await import('../dist/tree/node_modules/@mokrew/growth.web/dist/ui/word/render/word-paragraph-width.js');
test('DOCX-K-090 mixed character and point indents keep their units on style or spacing edits',()=>{
  const s=archive('17',xml=>xml.replace('<w:body>','<w:body><w:p w14:paraId="90000017"><w:pPr><w:ind w:left="120" w:leftChars="200" w:firstLineChars="150" w:right="240"/></w:pPr><w:r><w:rPr><w:sz w:val="20"/></w:rPr><w:t>测量</w:t></w:r></w:p>'));
  const p=base(s)[0];
  const measure=d=>wordParagraphInsets(base(d)[0].paragraphFormat,base(d)[0].runs[0].fontSize);
  assert.deepEqual(measure(s),{start:20,end:12,first:15});
  const changed=d=>{
    assert.deepEqual(measure(d),{start:32,end:12,first:24});
    const xml=d.readPart('word/document.xml').toString().split('</w:p>')[0];
    for(const v of ['left="120"','right="240"','leftChars="200"','firstLineChars="150"'])assert.ok(xml.includes(v),v);
  };
  commit(s,{kind:'word.setRunFormat',paragraphId:p.id,startOffset:0,endOffset:2,format:{fontSize:16}},changed,'k090a');
  commit(s,{kind:'word.setParagraphFormat',paragraphId:p.id,paragraphFormat:{spaceAfter:6}},d=>{
    changed(d);
    assert.equal(base(d)[0].paragraphFormat.spaceAfter,6);
  },'k090b');
  commit(s,{kind:'word.setParagraphFormat',paragraphId:p.id,paragraphFormat:{leftIndent:18}},d=>{
    assert.deepEqual(measure(d),{start:18,end:12,first:24});
    assert.equal(base(d)[0].directParagraphFormat.leftChars,undefined);
  },'k090c');
  s.close();
});

test('DOCX-K-153 an annotation spanning two rows rejects a partial reorder',()=>{
  const s=sample('43'),t=base(s).find(b=>b.caption==='Pressure readings');
  const ids=t.rows.slice(1,3).map(r=>r.cells[0].blocks[0].id);
  s.apply({kind:'word.addComment',startParagraphId:ids[0],endParagraphId:ids[1],startOffset:0,endOffset:3,
    text:'跨行',author:'A',date:'2026-12-13T09:00:00Z'});
  const before=s.ast();
  assert.throws(()=>s.apply({kind:'word.sortTableRows',tableId:t.id,column:1,order:'ascending',dataType:'number'}),/review ranges/u);
  assert.strictEqual(s.ast(),before);
  s.close();
});

test('DOCX-K-154 tab conversion retains an empty column, a line break and a native hyperlink',()=>{
  const s=archive('16',xml=>xml.replace('<w:body>','<w:body><w:p w14:paraId="15400001"><w:r><w:t>甲</w:t><w:tab/><w:tab/></w:r><w:hyperlink w:anchor="CalibrationProcedure"><w:r><w:t>乙</w:t><w:br/><w:t>丙</w:t></w:r></w:hyperlink></w:p>'));
  const {id,text}=base(s)[0];
  const links=p=>p.runs.filter(r=>r.href==='#CalibrationProcedure').map(r=>r.text).join('');
  assert.equal(text,'甲\t\t乙\n丙');
  commit(s,{kind:'word.convertTextToTable',startParagraphId:id,endParagraphId:id,separator:'tab'},d=>{
    const cols=base(d)[0].rows[0].cells.map(c=>c.blocks[0]);
    assert.deepEqual(cols.map(p=>p.text),['甲','','乙\n丙']);
    assert.equal(links(cols[2]),'乙\n丙');
  },'k154a');
  commit(s,{kind:'word.convertTableToText',tableId:base(s)[0].id,separator:'tab'},d=>{
    assert.equal(base(d)[0].text,text);
    assert.equal(links(base(d)[0]),'乙\n丙');
  },'k154b');
  s.close();
});
test('DOCX-K-216 explicit refresh stamps a local snapshot, offline cold open never re-fetches',()=>{
  const when='2026-12-13T09:10:11.000Z';
  for(const [id,name,sourceName] of [
    ['72','docx-72-linked-field-register.docx','docx-72-berth-conditions.txt'],
    ['74','docx-74-hydraulic-query-register.docx','docx-74-hydraulic-readings.csv'],
  ]){
    const source=readFileSync(join(root,sourceName));
    const s=open(name,readFileSync(join(root,name)),{clock:{now:()=>new Date(when)}});
    const find=d=>id==='74'?d.ast().word.databaseFields[0]:d.ast().word.fields.find(f=>f.linked?.name===sourceName);
    const cache=d=>q(d,'fields',{id:find(d).id}).field.cache;
    assert.equal(cache(s).lastRefresh,'unknown');
    const cmd={kind:id==='74'?'word.refreshDatabaseField':'word.refreshLinkedField',fieldId:find(s).id,
      sourceName,base64:source.toString('base64')};
    const expected={source:'not-checked',encoding:'utf-8',sha256:sha(source),lastRefresh:when};
    commit(s,cmd,d=>{
      assert.deepEqual(cache(d),expected);
      assert.ok(q(d,'fields',{limit:100}).items.some(f=>f.id===find(d).id));
    },'k216-'+id);
    const prior=s.ast();
    assert.throws(()=>s.apply({...cmd,sourceName:'missing.bin',base64:''}));
    assert.strictEqual(s.ast(),prior);
    const log=[],bus=channel('mokrew.docx.engine'),record=e=>log.push(e.stage);
    const data=s.save();
    bus.subscribe(record);
    try{
      const offline=open('isolated.docx',data);
      assert.deepEqual(cache(offline),expected);
      assert.equal(log.filter(e=>e==='external-source-start').length,0);
      offline.close();
    }finally{bus.unsubscribe(record)}
    write('k216-'+id+'.json',expected);
    s.close();
  }
});
test('DOCX-K-166 replacing a native SVG swaps its source and compatibility raster as one transaction',async()=>{
  const {createCanvas,loadImage}=await import('@napi-rs/canvas');
  const fileName='docx-96-intake-signal.svg',raw=readFileSync(join(root,fileName));
  const picture=async svg=>{
    const canvas=createCanvas(320,200);
    canvas.getContext('2d').drawImage(await loadImage(svg),0,0,320,200);
    return {base64:canvas.toBuffer('image/png').toString('base64'),mimeType:'image/png',svgBase64:svg.toString('base64'),fileName};
  };
  const s=sample('96');
  s.apply({kind:'word.insertImage',width:96,height:60,alt:'Test vector',...await picture(raw)});
  const find=d=>base(d).find(p=>p.alt==='Test vector');
  const initial=find(s),drawingId=initial.drawingId;
  const next=await picture(Buffer.from('<svg xmlns="http://www.w3.org/2000/svg" width="320" height="200"><circle cx="160" cy="100" r="94" fill="#2043c0"/></svg>'));
  const change={kind:'word.replaceImage',drawingId,...next};
  const prior=s.ast();
  assert.throws(()=>s.apply({...change,svgBase64:'AA=='}));
  assert.strictEqual(s.ast(),prior);
  commit(s,change,d=>{
    const view=find(d);
    assert.deepEqual([view.width,view.height,view.drawingId],[initial.width,initial.height,drawingId]);
    assert.equal(Buffer.from(d.readPart(view.vectorPartPath)).toString('base64'),next.svgBase64);
    assert.equal(Buffer.from(d.readPart(view.fallbackResourceId)).toString('base64'),next.base64);
  },'k166');
  const files=unzipSync(s.save());
  files[find(s).vectorPartPath]=strToU8('<svg>');
  const fallback=open(file('96'),zipSync(files));
  assert.equal(find(fallback).resourceId,find(s).fallbackResourceId);
  fallback.close();s.close();
});
test('DOCX-K-175 parent transaction owns a single, cancellable child DOCX edit',()=>{
  const name='docx-87-reservoir-attachment-return.docx';
  const s=open(name,readFileSync(join(root,name))),fileName=file('04');
  const preview='docx-87-fallback-certificate.png';
  const original=base(s).find(p=>p.drawingKind==='embedded-object');
  const neighbor=sha(s.readPart(original.partPath));
  const payload=bytes('04');
  const child=d=>base(d).find(p=>p.attachmentName===fileName);
  s.apply({kind:'word.insertFileAttachment',fileName,base64:payload.toString('base64'),previewImage:{
    fileName:preview,mimeType:'image/png',base64:readFileSync(join(root,preview)).toString('base64')}});
  const prior=s.ast(),state=s.state(),drawingId=child(s).drawingId;
  const initial=sha(s.readPart(child(s).partPath));
  assert.throws(()=>s.editAttachedDocx(original.drawingId));
  const draft=s.editAttachedDocx(drawingId);
  draft.apply(edit(p4,'取消'));
  draft.cancel();
  assert.throws(()=>draft.confirm());
  assert.strictEqual(s.ast(),prior);
  assert.deepEqual(s.state(),state);
  const editor=s.editAttachedDocx(drawingId),stale=s.editAttachedDocx(drawingId);
  const text=d=>d.read({scope:'paragraph',id:p4}).word.text;
  const before=text(editor);
  editor.apply(edit(p4,'已核对'));
  assert.equal(text(editor),'已核对'+before);
  assert.strictEqual(s.ast(),prior);
  assert.ok(editor.confirm().changed);
  assert.equal(s.state().cursor,state.cursor+1);
  assert.throws(()=>stale.confirm());stale.cancel();
  const edited=s.ast();
  const check=d=>{
    assert.equal(sha(d.readPart(original.partPath)),neighbor);
    const nested=d.editAttachedDocx(child(d).drawingId);
    assert.equal(text(nested),'已核对'+before);
    nested.cancel();
  };
  check(s);
  assert.ok(s.undo());assert.strictEqual(s.ast(),prior);
  assert.equal(sha(s.readPart(child(s).partPath)),initial);
  assert.ok(s.redo());assert.strictEqual(s.ast(),edited);
  const saved=s.save();
  write('k175.docx',saved);
  const cold=open(name,saved);
  check(cold);
  const openDraft=cold.editAttachedDocx(child(cold).drawingId);
  cold.close();
  assert.throws(()=>text(openDraft));
  s.close();
});

test('DOCX-K-026 start with list IDs, edit a caption and inspect the new detail in the committed AST',()=>{
  const s=sample('52');
  const list=q(s,'drawings');
  const drawing=list.items.find(d=>d.objectKind==='image'&&d.paragraphId);
  assert.ok(drawing);
  const selected=q(s,'drawings',{id:drawing.id}).item;
  assert.ok(selected.operations.includes('word.replaceImage'));
  s.apply({kind:'word.insertCaption',paragraphId:selected.paragraphId,objectKind:'picture',objectId:selected.drawingId,
    label:'Figure',text:'保留图注',placement:'after'});
  const p=base(s).find(p=>p.text?.includes('保留图注'));
  const field=q(s,'fields',{limit:100}).items.find(f=>f.paragraphId===p.id&&f.instruction.startsWith('SEQ Figure'));
  assert.equal(q(s,'fields',{id:field.id}).field.paragraphId,p.id);
  const offset=p.text.indexOf('保留图注');
  commit(s,{...edit(p.id,'更新图注',offset,offset+4),expectedLength:p.text.length},d=>{
    const id=q(d,'fields',{limit:100}).items.find(f=>f.paragraphId===p.id&&f.instruction.startsWith('SEQ Figure')).id;
    const paragraphId=q(d,'fields',{id}).field.paragraphId;
    assert.ok(q(d,'paragraph',{id:paragraphId}).text.includes('更新图注'));
  },'k026');
  s.close();
});

test('DOCX-K-187 replay uses explicit time, locale and zone, unanswered fields preserve dependent caches',()=>{
  const refresh={kind:'word.refreshFields',now:'2026-07-31T16:30:00.000Z',timeZone:'Asia/Shanghai',locale:'zh-CN'};
  const replay=n=>{
    const s=sample(n);
    const results=()=>s.ast().word.fields.map(f=>[f.instruction,f.result]);
    const initial=results();
    const original=s.ast();
    q(s,'overview');
    assert.equal(s.ast(),original);
    assert.deepEqual(results(),initial);
    if(n==='59'){
      const ask=s.ast().word.fields.find(f=>f.instruction.startsWith('ASK '));
      const plan=s.plan({kind:'word.answerFieldPrompt',fieldId:ask.id,answer:'取消此次输入'});
      plan.discard();
      assert.deepEqual(results(),initial);
      const pending=s.apply(refresh);
      assert.equal(pending.changed,false);
      assert.equal(s.state().cursor,0);
      assert.deepEqual(pending.diagnostics.map(d=>d.reason),
        ['field-input-required','field-dependency-blocked','field-dependency-blocked']);
      assert.deepEqual(results(),initial);
      s.apply({kind:'word.answerFieldPrompt',fieldId:ask.id,answer:'第六期'});
      s.apply(refresh);
      assert.equal(results().filter(([,r])=>r==='第六期').length,3);
    }else{
      const p=base(s).find(b=>b.type==='paragraph'&&b.text&&!b.runs.some(r=>r.fieldId));
      s.apply({kind:'word.insertField',paragraphId:p.id,offset:p.text.length,representation:'simple',
        instruction:'DATE \\@ "yyyy-MM-dd"',result:'cached'});
      s.apply(refresh);
      assert.ok(results().some(([,r])=>r==='2026-08-01'));
      s.apply({...refresh,timeZone:'UTC'});
      assert.ok(results().some(([,r])=>r==='2026-07-31'));
    }
    const final=results();
    const cold=open(file(n),s.save());
    assert.deepEqual(cold.ast().word.fields.map(f=>[f.instruction,f.result]),final);
    cold.close();s.close();
    return final;
  };
  for(const n of ['56','59']){
    const record=replay(n);
    assert.deepEqual(replay(n),record);
    write('k187-'+n+'.json',{refresh,record});
  }
});

test('DOCX-K-217 mail merge preview and separate archives isolate the AST, recipient source and page fields',()=>{
  const source=join(root,'docx-65-recipients.csv'),original=readFileSync(source);
  const csv=original.toString().replaceAll('Asha Lane','江岚').replaceAll('Denu Ali','李阳')
    .replace('Call the site office.','"前台\n签收"').replace('Mooring Unit','');
  const s=sample('65'),picture=readFileSync(join(root,'docx-87-fallback-certificate.png'));
  s.apply({kind:'word.insertImage',width:96,height:60,fileName:'logo.png',mimeType:'image/png',
    base64:picture.toString('base64'),alt:'信笺图'});
  s.apply({kind:'word.setMailMergeSource',sourceName:'demo.csv',dataBase64:Buffer.from(csv).toString('base64')});
  const mappings=s.ast().word.mailMergeSource.mappings;
  s.apply({kind:'word.setMailMergeMappings',mappings:{...mappings,'First Name':'Given','Last Name':'Family'}});
  const first=base(s).find(p=>p.text);
  s.apply({kind:'word.insertField',paragraphId:first.id,offset:0,representation:'simple',instruction:'PAGE',result:'1'});
  const start=s.save(),before=s.ast(),cursor=s.state().cursor;
  const rows=[0,3],recipients=['江岚','李阳'];
  const text=blocks=>blocks.map(b=>b.text);
  for(const [index,recipient] of recipients.entries()){
    const preview=s.previewMailMerge({rows,index});
    assert.ok(text(preview.word.blocks).includes('Recipient: '+recipient));
    if(index)assert.ok(text(preview.word.blocks).includes('Dispatch instructions: 前台\n签收'));
    assert.equal(s.ast(),before);
  }
  const inspect=(data,expected)=>{
    const d=open('merged.docx',data),word=d.ast().word;
    assert.equal(word.sections.length,expected.length);
    assert.equal(word.mailMergeSource,undefined);
    assert.deepEqual(word.fields.map(f=>f.instruction),expected.map(()=>'PAGE'));
    assert.equal(base(d).filter(b=>b.alt==='信笺图').length,expected.length);
    assert.equal(sha(d.readPart('word/media/logo.png')),sha(picture));
    assert.deepEqual(text(base(d)).filter(t=>t?.startsWith('Recipient: ')),expected.map(name=>'Recipient: '+name));
    d.close();
  };
  for(const destination of ['combined','separate']){
    const result=s.exportMailMerge({destination,rows});
    const data=Buffer.from(result.base64,'base64');
    assert.equal(result.count,2);
    if(destination==='combined')inspect(data,recipients);
    else{
      const files=Object.values(unzipSync(data));
      assert.equal(files.length,2);
      files.forEach((blob,i)=>inspect(blob,[recipients[i]]));
    }
    write('k217-'+destination+(destination==='combined'?'.docx':'.zip'),data);
  }
  assert.equal(s.ast(),before);
  assert.equal(s.state().cursor,cursor);
  assert.equal(sha(s.serialize()),sha(start));
  assert.deepEqual(readFileSync(source),original);
  s.close();
});
test('DOCX-K-196 keep authored separator run sizes and isolate continuation notice text from body search',()=>{
  const s=sample('12');
  const part='word/footnotes.xml';
  const separator=d=>d.readPart(part).toString().match(/<w:footnote [^>]*w:type="continuationSeparator"[\s\S]*?<\/w:footnote>/u)?.[0];
  const first=separator(s);
  const sizes=xml=>[...xml.matchAll(/<w:sz w:val="(\d+)"/gu)].map(m=>m[1]);
  assert.deepEqual(sizes(first),['20','20']);
  const changes=['footnote','endnote'].map(noteType=>({kind:'word.updateNoteSpecialStory',
    noteType,storyKind:'continuation-notice',text:'续页专用'+noteType}));
  changes.push({kind:'word.updateNoteSpecialStory',noteType:'footnote',storyKind:'continuation-separator',text:'保留字号'});
  commit(s,{kind:'document.batch',commands:changes},d=>{
    const next=separator(d);
    assert.ok(next.includes('保留字号')&&next.includes('<w:continuationSeparator'));
    assert.deepEqual(sizes(next),sizes(first));
    assert.equal(q(d,'search',{query:'续页专用'}).items.length,0);
    for(const noteType of ['footnote','endnote']){
      const story=d.ast().word.noteSpecialStories.find(o=>o.kind==='continuation-notice'&&o.noteType===noteType);
      assert.equal(story.blocks[0].text,'续页专用'+noteType);
    }
  },'k196');
  s.close();
});
