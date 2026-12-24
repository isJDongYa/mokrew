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
import assert from 'node:assert/strict';
import {test} from 'node:test';
import {readdirSync,readFileSync} from 'node:fs';
import {join} from 'node:path';
import { documentCheck, installed } from './document-check.mjs';
const { createXlsxDocumentSession: open,createEmptyXlsxDocumentSession: blank } = await installed('growth.document.xlsx/dist/engine/xlsxRuntime/session.js');
const { changeLog } = await installed('growth.document.xlsx/dist/engine/xlsxRuntime/ast/sessionRecords.js');
const { readWorkbookAst } = await installed('growth.documents/dist/xlsx-read.js');
const { sheetDrawingBox,sheetAxes } = await installed('document/dist/sheet-layout.js');

const { fixtures } = documentCheck('xlsx', 'agent-snapshots');
const sheetId='workbook:sheet:1';
function load(prefix,options={preview:false}){
  const file=readdirSync(fixtures).find(name=>name.startsWith('xlsx-'+prefix+'-')&&name.endsWith('.xlsx'));
  return open(file,readFileSync(join(fixtures,file)),options);
}
const set=(cell,value)=>({kind:'sheet.setCell',cell,value,sheet:sheetId});
const query=(book,selector)=>book.readWorkbookView({view:'xlsx-agent-ast',selector}).xlsx;
// Intentionally hold the outer document revision steady. The native stamp
// must still distinguish new sessions, calculation inputs and undo branches.
const page=async (book,xlsx)=>(await readWorkbookAst({xlsx},{id:'live',revision:7,cursor:1,cleanCursor:0},
  async request=>book.readWorkbookWindow(request))).xlsx;
async function collect(book,selector){
  const rows=[];
  let cursor;
  const seen=new Set();
  do{
    assert.ok(!seen.has(cursor));
    seen.add(cursor);
    const result=await page(book,{...selector,cursor});
    rows.push(...result.items);
    cursor=result.nextCursor;
  }while(cursor);
  return rows;
}

test('C-005 grid, style and drawing hit coordinates agree with one immutable revision',async()=>{
  const book=load('91',{preview:true});
  const original=book.serialize();
  const without=load('91');
  const selector={scope:'cell',sheetId,cell:'A1'};
  const cell=query(book,selector).cell;
  assert.deepEqual(query(without,selector).cell,cell);
  const detail=query(without,{...selector,scope:'details'});
  const request={view:'grid',sheet:sheetId,rowStart:1,rowCount:8,columnStart:1,columnCount:5};
  assert.throws(()=>without.readWorkbookView(request),{code:'XLSX_PREVIEW_DISABLED'});
  const item=(await book.readWorkbookWindow(request)).rows[0].cells[0];
  assert.deepEqual([item.row,item.column,item.rawValue,item.value],[cell.row,cell.column,cell.value,cell.formattedValue]);
  assert.equal(detail.styleSource,'cell');
  assert.equal(item.style.fontSize,detail.style.font.size);
  assert.equal(item.style.fontFamily,detail.style.font.name);
  assert.equal(item.style.fontColorSource.rgb,detail.style.font.color.rgb);
  assert.deepEqual(book.serialize(),original);
  assert.deepEqual(without.serialize(),original);
  book.close();
  without.close();

  const images=load('97',{preview:true});
  const outline=images.readWorkbookView({view:'workbench'}).workbook.sheets[0];
  const drawing=outline.drawings[0],frozen={row:2,column:1};
  const ast=query(images,{scope:'object',sheetId,query:drawing.id});
  const {start,width,height}=sheetDrawingBox(sheetAxes(outline.layout),drawing.anchor,frozen);
  const before=images.serialize(),state=images.state();
  for(const [zoom,scrollX,scrollY] of [[.75,17,9],[1.5,35,26],[2,9,7]]){
    const {hit}=await images.readWorkbookWindow({view:'drawing-hit',sheet:sheetId,
      point:{x:zoom*(start.x+width/2-scrollX),y:zoom*(start.y+height/2-scrollY)},
      viewport:{frozen,zoom,width:1500,height:1200,scrollX,scrollY}});
    assert.deepEqual([hit.id,hit.column,hit.row],[ast.id,4,5]);
  }
  assert.deepEqual(images.serialize(),before);
  assert.deepEqual(images.state(),state);
  images.close();
});

test('C-007 every published worksheet object can be addressed on its unsaved sheet',async()=>{
  const kinds=new Set();
  for(const prefix of ['04','61','78','91','109']){
    const book=load(prefix);
    book.apply(set('AA42',42));
    const overview=await page(book,{scope:'overview'});
    assert.equal(overview.origin.dirty,true);
    for(const {id} of overview.items){
      const sheet=await page(book,{scope:'sheet',sheetId:id});
      assert.equal(sheet.sheet.id,id);
      const read=scope=>collect(book,{scope,sheetId:id,limit:2});
      for(const name of await read('names')){
        const field=await page(book,{scope:'field',sheetId:id,query:name.id});
        assert.deepEqual([field.id,field.owner,field.text],[name.id,name.scope,name.formula]);
        kinds.add('name');
      }
      for(const item of [...await read('tables'),...await read('objects')]){
        const selector={scope:'object',query:item.id,sheetId:id,limit:2};
        const detail=await page(book,selector);
        const kind=item.drawingKind??item.kind??'table';
        assert.deepEqual([detail.sheet.id,detail.id,detail.kind],[id,item.id,kind]);
        kinds.add(kind);
        if(item.reference)assert.equal(detail.reference,item.reference);
        if(item.ranges)assert.deepEqual(await collect(book,selector),item.ranges);
        if(kind==='table'){
          const columns=await collect(book,selector);
          assert.equal(columns.length,item.columnCount);
          assert.equal(detail.range,item.range);
          assert.ok(columns.every(c=>c.name&&c.id));
        }
        if(kind==='chart')assert.ok(detail.anchor&&detail.items.length);
        if(kind==='pivot')assert.ok(detail.reference&&detail.freshness&&detail.source);
      }
    }
    await assert.rejects(page(book,{scope:'object',sheetId,query:'not-a-real-id'}),/Unknown worksheet object/u);
    book.close();
  }
  for(const kind of ['table','name','chart','pivot','merge','hyperlink','sparklineGroup','note','threadedComment',
    'dataValidation','conditionalFormattingRule'])assert.ok(kinds.has(kind),kind);
});

test('C-008/009/018 selectors, sort, branches, replacement, RTD and provider revisions invalidate cursors',async()=>{
  const environment={locale:'zh-CN',externalVersion:0};
  const options={preview:false,formulaEnvironment:environment};
  const book=blank('same.xlsx',options);
  book.apply({kind:'sheet.setRange',sheet:sheetId,startCell:'A1',values:[[2],[3],[1]]});
  const selector={scope:'range',sheetId,range:'A1:A3',limit:1,selectorVersion:1};
  const cursor=async()=>({...selector,cursor:(await page(book,selector)).nextCursor});
  const stale=(request,session=book)=>assert.rejects(page(session,request),{code:'XLSX_STALE_READ'});
  assert.deepEqual((await collect(book,selector)).map(c=>c.value),[2,3,1]);
  for(const patch of [{range:'A1:A2'},{limit:2}])await stale({...await cursor(),...patch});
  await assert.rejects(page(book,{...await cursor(),selectorVersion:0}),{code:'XLSX_UNSUPPORTED_PROTOCOL'});
  const explicit=await cursor();
  assert.deepEqual(await page(book,{...explicit,selectorVersion:undefined}),await page(book,explicit));
  const before=await cursor();
  book.apply({kind:'sheet.sortRange',sheetId,range:'A1:A3',keys:[{column:1,order:'ascending'}]});
  await stale(before);
  assert.deepEqual((await collect(book,selector)).map(c=>c.value),[1,2,3]);
  const sorted=await cursor();
  book.undo();
  book.apply(set('A1',8));
  await stale(sorted);
  const feed=payload=>book.readWorkbookView({view:'rtd-feed',connection:'feed',payload});
  const state=book.state();
  for(const change of [()=>environment.locale='en-US',()=>environment.externalVersion++,()=>environment.rtd=()=>undefined,
    ()=>environment.rtd=undefined,()=>feed(JSON.stringify({program:'test',topics:[{arguments:['A'],value:2}]})),()=>feed(null)]){
    const prior=await cursor();
    change();
    await stale(prior);
    assert.deepEqual(book.state(),state);
  }
  const last=await cursor();
  const bytes=book.serialize();
  book.close();
  const reopened=open('same.xlsx',bytes,options);
  await stale(last,reopened);
  reopened.close();
});

test('C-012 mutable results and copied member buffers cannot change a session or revive a closed edit',async()=>{
  const book=load('04');
  const selector={scope:'tables',sheetId};
  const first=await page(book,selector);
  const reference=structuredClone(first);
  const original=book.serialize(),state=book.state(),part='xl/workbook.xml';
  const data=book.readPart(part);
  first.items[0].name='modified';
  first.items.length=0;
  first.sheet.name='other';
  book.readPart(part).fill(0);
  const entries=book.entries();
  entries.get(part).fill(0);
  entries.clear();
  book.serialize().fill(0);
  assert.deepEqual(await page(book,selector),reference);
  assert.deepEqual(book.readPart(part),data);
  assert.deepEqual(book.serialize(),original);
  assert.deepEqual(book.state(),state);
  const plan=book.prepare(set('AA42',3));
  book.close();
  assert.throws(()=>book.commit(plan.token),{code:'XLSX_CLOSED'});
  assert.throws(()=>book.entries(),{code:'XLSX_CLOSED'});
});

test('C-013 publication detail pages reverse reference edits and cannot be reused across branches',async()=>{
  const book=load('04',{preview:false,historyLimit:1});
  const edit=book.apply({kind:'sheet.insertRows',sheetId,beforeRow:1,count:1});
  const read=section=>collect(book,{scope:'changes',section,limit:2});
  const changed=await read('references');
  assert.ok(changed.length>2);
  assert.deepEqual(changed,edit.referenceChanges);
  assert.deepEqual(await read('nodes'),edit.changedNodeIds);
  assert.deepEqual(await read('parts'),edit.changedParts);
  assert.deepEqual(await read('structural'),edit.structuralChanges);
  const request={scope:'changes',section:'references',limit:2};
  const first=await page(book,request);
  assert.ok(first.nextCursor);
  assert.equal(first.generation,book.state().generation);
  assert.ok(book.undo());
  assert.deepEqual(await read('references'),changed.map(row=>({...row,before:row.after,after:row.before})));
  assert.ok(book.redo());
  assert.deepEqual(await read('references'),changed);
  assert.ok(book.undo());
  book.apply(set('AA42',42));
  assert.equal(book.redo(),false);
  await assert.rejects(page(book,{...request,cursor:first.nextCursor}),{code:'XLSX_STALE_READ'});
  book.apply(set('AA42',43));
  assert.equal(book.historyInfo().discarded,1);
  assert.deepEqual(await read('references'),[]);
  const log=await collect(book,{scope:'changeLog',since:0,limit:2});
  assert.deepEqual(log.map(r=>r.direction),['apply','undo','redo','undo','apply','apply']);
  assert.deepEqual(log.map(r=>r.generation),[1,2,3,4,5,6]);
  assert.ok(log.slice(0,4).every(r=>r.requiresSnapshot&&r.referenceCount===changed.length));
  book.close();
});

test('C-016 charge only measured scans and distinguish mixed inventory records from graph cells',async()=>{
  const book=load('04');
  const cost=async selector=>(await page(book,{...selector,includeCost:true})).cost;
  const selection={scope:'range',sheetId,range:'A3:F21',limit:2};
  const payload=await cost(selection);
  assert.equal(payload.measurement,'payload-only');
  assert.equal(payload.scanned,null);
  assert.equal(payload.scanLimit,null);
  assert.equal(payload.payloadBytes,Buffer.byteLength(JSON.stringify(query(book,selection))));
  assert.equal(payload.truncated,true);
  const search=await cost({scope:'search',query:'never-match-abc',scanLimit:3});
  assert.deepEqual([search.scanned,search.scanLimit,search.continuation,search.truncated],[3,3,'cell-index',true]);
  const inventory=await cost({scope:'dependencies',sheetId,limit:1});
  assert.equal(inventory.measurement,'input-records');
  assert.equal(inventory.scanLimit,16384);
  assert.ok(inventory.scanned>0&&inventory.dependencyQuery);
  const graph={scope:'precedents',sheetId,cell:'A3'};
  await assert.rejects(cost({...graph,scanLimit:1}),{code:'XLSX_READ_BUDGET'});
  const full=await cost(graph);
  const cells=[...book.ast().worksheets.values()].reduce((total,s)=>total+s.cells.length,0);
  assert.deepEqual([full.measurement,full.scanned,full.scanLimit,full.dependencyQuery],['input-cells',cells,null,true]);
  book.close();
});

test('C-017 exact, oversized, reference and evicted publications have distinct gap semantics',()=>{
  const log=changeLog();
  const ids=n=>Array.from({length:n},(_,i)=>'id'+i);
  for(const [index,[nodes,parts,references]] of [[128,64,0],[129,1,0],[1,65,0],[1,1,1],[0,0,0]].entries())
    log.append(index+1,'apply',{changedNodeIds:ids(nodes),changedParts:ids(parts),referenceChanges:ids(references)});
  const result=log.read({scope:'changeLog',since:0},5);
  assert.equal(result.gap,false);
  assert.equal(result.requiresSnapshot,true);
  assert.deepEqual(result.items.map(i=>i.requiresSnapshot),[false,true,true,true,true]);
  assert.equal(result.items[1].nodes.length,128);
  assert.equal(result.items[2].parts.length,64);
  assert.equal(log.read({scope:'changeLog',since:0,limit:1},5).requiresSnapshot,true);
  for(let i=6;i<=520;i++)log.append(i,'apply',{changedNodeIds:['x']});
  const tooOld=log.read({scope:'changeLog',since:7},520);
  assert.equal(tooOld.earliest,8);
  assert.ok(tooOld.gap&&tooOld.requiresSnapshot);
  const current=log.read({scope:'changeLog',since:8},520);
  assert.equal(current.gap,false);
  assert.equal(current.requiresSnapshot,false);
  assert.equal(current.items[0].generation,9);
  assert.equal(current.total,512);
});

test('C-019 late observation follows a single move, and a replace batch must be prepared again',()=>{
  const book=blank('original.xlsx',{preview:false});
  book.apply({kind:'sheet.setRange',sheet:sheetId,startCell:'A1',values:[[1],[2],[3]]});
  const insert={kind:'sheet.insertRows',sheetId,beforeRow:1,count:1};
  const move=book.prepare(insert);
  const first=book.observeCell(sheetId,'A1');
  book.commit(move.token);
  assert.equal(book.resolveCell(first).cell,'A2');
  assert.ok(book.undo());
  assert.equal(book.resolveCell(first).cell,'A1');
  const replace={kind:'document.batch',commands:[
    {kind:'sheet.deleteRows',sheetId,startRow:2,count:1},
    {kind:'sheet.insertRows',sheetId,beforeRow:2,count:1},set('A2',99)]};
  const draft=book.prepare(replace);
  const observed=book.observeCell(sheetId,'A2');
  assert.throws(()=>book.commit(draft.token),{code:'XLSX_STALE_PLAN',cause:'observation-registered',retryable:true});
  assert.equal(query(book,{scope:'cell',sheetId,cell:'A2'}).cell.value,2);
  book.commit(book.prepare(replace).token);
  assert.equal(query(book,{scope:'cell',sheetId,cell:'A2'}).cell.value,99);
  assert.equal(book.resolveCell(observed),undefined);
  assert.notEqual(book.observeCell(sheetId,'A2'),observed);
  book.close();
});
