import assert from 'node:assert/strict';
import { readFileSync } from 'node:fs';
import { join,resolve } from 'node:path';
import { test } from 'node:test';
import { createHash } from 'node:crypto';
import { createXlsxDocumentSession } from '../dist/tree/node_modules/@mokrew/growth.document.xlsx/dist/engine/xlsxRuntime/session.js';
import { calculateXlsxModel } from '../dist/tree/node_modules/@mokrew/growth.document.xlsx/dist/engine/xlsxRuntime/spreadsheet/formulaCalculation.js';

const fixtures = join(resolve(process.argv[2] ?? '../../test_echo_code/test1'),'__echoink_document_fixtures__','xlsx');
const original = readFileSync(join(fixtures,'xlsx-05-formula-references-and-errors.xlsx'));
const first='workbook:sheet:1', sheetId='workbook:sheet:2';
const open=(input=original,options)=>createXlsxDocumentSession('contract.xlsx',input,options);
const read=(s,selector)=>s.readWorkbookView({view:'xlsx-agent-ast',selector}).xlsx;
const value=(s,cell,sheet=sheetId)=>read(s,{scope:'cell',sheetId:sheet,cell}).cell.value;
const set=(cell,value)=>({kind:'sheet.setCell',sheet:sheetId,cell,value});
const note={kind:'sheet.setComment',sheetId,cell:'B4',author:'local',text:{kind:'plain',text:'hello'}};
const digest=a=>createHash('sha256').update(JSON.stringify(a,(_,v)=>v instanceof Map?[...v]:v)).digest('hex');

test('K001 K004 K006 K007 K111 K112 K113 K120 source edits retain sibling trees, caller buffers and full/incremental equivalence',()=>{
  const s=open(), before=s.ast(), hash=digest(before);
  const bytes=s.serialize();
  bytes.fill(0);
  assert.deepEqual(s.serialize(),original);
  const other=before.worksheets.get(first);
  s.apply(note);
  assert.equal(s.ast().worksheets.get(first),other);
  assert.equal(s.ast().preview.workbook.sheets[0],before.preview.workbook.sheets[0]);
  assert.equal(s.ast().worksheets.get(sheetId).comments.at(-1).text.text,'hello');
  s.apply(set('B4',18));
  const incremental=s.compile(),full=s.compile({mode:'full'});
  assert.deepEqual(incremental.report.unplanned,[]);
  assert.ok(incremental.report.changed.some(part=>part.includes('comment')));
  for(const candidate of [incremental,full]){
    const reopened=open(candidate.bytes);
    assert.equal(value(reopened,'B4'),18);
    assert.equal(value(reopened,'C4',first),61);
    assert.equal(reopened.ast().worksheets.get(sheetId).comments.at(-1).text.text,'hello');
  }
  assert.equal(digest(before),hash);
  assert.throws(()=>before.worksheets.clear(),/read-only/u);
  s.undo();s.undo();
  assert.deepEqual(s.serialize(),original);
  assert.equal(digest(before),hash);
});

test('K003 K015 K071 K072 K080 handles move with rows and transfers, retire on deletion, restore on undo',()=>{
  const s=open(), h=s.observeCell(sheetId,'B4');
  const address=()=>s.resolveCell(h)?.cell;
  s.apply({kind:'sheet.insertRows',sheetId,beforeRow:4,count:2});
  assert.equal(address(),'B6');
  assert.throws(()=>s.apply({...set('B4',90),preconditions:[{handle:h,sheetId,cell:'B4'}]}),{code:'XLSX_PRECONDITION'});
  s.apply({...set('B6',15),preconditions:[{handle:h,sheetId,cell:'B6'}]});
  s.apply({kind:'workbook.renameSheet',sheetId,name:'Moved data'});
  assert.equal(address(),'B6');
  s.apply({kind:'sheet.copyCell',sourceSheetId:sheetId,destinationSheetId:sheetId,sourceCell:'B6',destinationCell:'K9',paste:'values'});
  assert.notEqual(s.observeCell(sheetId,'K9'),h);
  s.apply({kind:'sheet.deleteRows',sheetId,startRow:6,count:1});
  assert.equal(address(),undefined);
  s.apply(set('B6',98));
  assert.notEqual(s.observeCell(sheetId,'B6'),h);
  s.undo();s.undo();assert.equal(address(),'B6');
  s.redo();assert.equal(address(),undefined);
});

test('K010 K012 K020 unversioned replay, required feature rejection and paginated capabilities',()=>{
  const s=open(), v0=open();
  v0.replay(set('B4',17));
  s.apply({...set('B4',17),commandVersion:1,requires:['atomicBatches']});
  assert.deepEqual(s.serialize(),v0.serialize());
  const state=s.state();
  for(const change of [{commandVersion:2},{requires:['unrecognized']}]){
    assert.throws(()=>s.apply({...set('B4',27),...change}),{code:'XLSX_UNSUPPORTED_PROTOCOL'});
  }
  assert.deepEqual(s.state(),state);
  let offset=0;
  const commands=[];
  do {
    const p=read(s,{scope:'capabilities',offset,limit:17});
    assert.equal(p.modelVersion,1);
    commands.push(...p.items);
    offset=p.nextOffset;
  } while(offset!==undefined);
  assert.deepEqual(commands,s.capabilities().commands);
  assert.equal(commands.length,new Set(commands.map(x=>x.kind)).size);
  assert.equal(commands.filter(x=>x.agent).length,175);
  assert.deepEqual(commands.filter(x=>!x.agent).map(x=>x.kind),['workbook.importWorksheet']);
  for(const kind of ['sheet.setPivotCalculation','sheet.setPivotConnections','sheet.setPivotOptions']){
    const command=commands.find(x=>x.kind===kind);
    assert.ok(command?.agent&&command.human&&command.headless,kind);
  }
  assert.ok(!commands.some(x=>x.kind==='sheet.setChart'));
});

test('K014 K017 K018 K121 K122 K125 permission checked again and prepared candidate published exactly once',()=>{
  let authorized=true,passes=0;
  const s=open(original,{authorize:()=>authorized,onProgress:p=>{if(p.phase==='calculate' && p.completed===0) passes++;}});
  const state=s.state(), before=s.ast();
  const first=s.prepare(set('B4',78),state);
  assert.equal(s.ast(),before);
  assert.equal(s.cancel(first.token),true);
  assert.throws(()=>s.commit(first.token),{code:'XLSX_STALE_PLAN'});
  assert.deepEqual(s.state(),state);
  const second=s.prepare(set('B4',79));
  authorized=false;
  assert.throws(()=>s.commit(second.token),{code:'XLSX_FORBIDDEN'});
  authorized=true;
  const count=passes;
  const result=s.commit(second.token);
  assert.ok(count>=2);
  assert.equal(passes,count);
  assert.deepEqual(result.summary,second.summary);
  assert.equal(value(s,'B4'),79);
  assert.throws(()=>s.commit(second.token),{code:'XLSX_STALE_PLAN'});
  assert.throws(()=>s.acceptSaved(state),{code:'XLSX_STALE_REVISION'});
  assert.equal(s.state().dirty,true);
  const initial=s.ast();
  assert.throws(()=>s.apply({kind:'document.batch',commands:[set('B4',888),
    {...set('B4',888),preconditions:[{sheetId,cell:'B4',exists:false}]}]}),
    {code:'XLSX_PRECONDITION',commandIndex:1,cell:'B4'});
  assert.equal(s.ast(),initial);
  const edit=s.apply({kind:'sheet.setRange',sheet:sheetId,startCell:'P1',values:[Array.from({length:45},(_,i)=>i)]});
  assert.equal(edit.summary.truncated,true);
  const collect=[];
  for(let offset=0;offset<edit.summary.nodeCount;offset+=20)
    collect.push(...s.changes({generation:s.state().generation,limit:20,offset}).items);
  assert.deepEqual(collect,edit.changedNodeIds);
});

test('K023 K059 K126 abort and archive budgets do not leak candidate data or publish a revision',()=>{
  assert.throws(()=>open(original,{archiveLimits:{maxCompressedBytes:16}}),/limit/u);
  const controller=new AbortController();
  const s=open(original,{signal:controller.signal,onProgress:p=>{if(p.phase==='calculate') controller.abort();}});
  const ast=s.ast(),state=s.state();
  assert.throws(()=>s.apply(set('B4',111)),{name:'AbortError'});
  assert.deepEqual(s.state(),state);
  assert.equal(s.ast(),ast);
  assert.deepEqual(open().serialize(),original);
});

test('K123 K124 K128 K129 K130 bounded snapshots, audit privacy, fork and close',()=>{
  const s=open(original,{historyLimit:3});
  for(let i=1;i<=7;i++) s.apply(set('B4','secret'+i));
  assert.equal(s.state().revision,7);
  s.undo();s.undo();s.undo();
  assert.equal(s.undo(),false);
  assert.equal(value(s,'B4'),'secret4');
  assert.equal(s.state().dirty,true);
  s.apply(set('B4',33));
  assert.equal(s.redo(),false);
  assert.equal(s.auditTrail().filter(r=>r.kind==='undo').length,3);
  assert.doesNotMatch(JSON.stringify(s.auditTrail()),/secret/iu);
  s.close();
  assert.throws(()=>s.apply(set('B4',34)),{code:'XLSX_CLOSED'});
  assert.deepEqual(s.auditTrail(),[]);
});

function calculate(cells,options={}){
  const sheet={id:'s',name:'Grid',kind:'worksheet'};
  const workbook={sheets:[sheet],properties:{dateSystem:'1900'},definedNames:[]};
  return calculateXlsxModel(workbook,new Map([['s',{...sheet,cells,tables:[],rows:[]}]]),[],options);
}

test('K051 K052 K053 K055 K059 K135 reverse 10000-dependency chain and wide 100000 dependents agree on full and incremental results',()=>{
  const count=10_000;
  const chain=Array.from({length:count},(_,i)=>({row:i+1,column:1,reference:'A'+(i+1),
    ...(i===count-1?{content:{kind:'number',value:1}}:{formula:{kind:'normal',text:'A'+(i+2)+'+1'}})}));
  const reverse=calculate(chain);
  assert.equal(reverse.value('s','A1').value,count);
  assert.equal(reverse.metrics.evaluatedFormulas,count-1);
  const fan=[{row:1,column:1,reference:'A1',content:{kind:'number',value:4}},...
    Array.from({length:100_000},(_,i)=>({row:i+1,column:2,reference:'B'+(i+1),formula:{kind:'normal',text:'A1+1'}}))];
  let bindingPlan;
  const ref=calculate(fan,{captureBindings:plan=>{bindingPlan=plan;}});
  assert.equal(ref.value('s','B100000').value,5);
  const controller=new AbortController();
  assert.throws(()=>calculate(fan,{references:[['s','A1']],bindingPlan,signal:controller.signal,
    onProgress:p=>{if(p.completed>1024) controller.abort();}}),{name:'AbortError'});
  fan[0]={...fan[0],content:{kind:'number',value:9}};
  const hot=calculate(fan,{references:[['s','A1']],bindingPlan});
  const full=calculate(fan);
  assert.equal(hot.metrics.parsedFormulas,0);
  assert.equal(hot.metrics.evaluatedFormulas,100_000);
  for(let i=1;i<=100_000;i++){
    assert.equal(hot.value('s','B'+i).value,10);
    assert.deepEqual(hot.value('s','B'+i),full.value('s','B'+i));
  }
  console.log(JSON.stringify({chain:reverse.metrics,fanout:hot.metrics,peakKiB:process.resourceUsage().maxRSS}));
});

test('K014 K020 K142 every engine entry is denied before work with missing capability, including nested actions',()=>{
  const before=open(), used=before.capabilities().commands.filter(command=>command.headless);
  const locked=open(original,{authorize:()=>false});
  const base=locked.state(),snapshot=locked.ast();
  for(const command of used){
    const input=command.kind==='document.batch'?{kind:command.kind,commands:[set('B4',113)]}:{kind:command.kind};
    assert.throws(()=>locked.apply(input),{code:'XLSX_FORBIDDEN'});
    assert.throws(()=>before.apply({...input,requires:['unknown-capability']}),{code:'XLSX_UNSUPPORTED_PROTOCOL'});
  }
  assert.equal(used.length,175);
  assert.deepEqual(before.capabilities().commands.filter(c=>!c.headless).map(c=>c.kind),['workbook.copyWorksheetFrom']);
  assert.deepEqual(locked.state(),base);
  assert.equal(locked.ast(),snapshot);
  assert.deepEqual(locked.serialize(),original);
  assert.deepEqual(locked.auditTrail(),[]);
  before.close();locked.close();
});

import {createBlankXlsx} from '../dist/tree/node_modules/@mokrew/growth.document.xlsx/dist/blank.js';
import {unzipSync,zipSync} from 'fflate';

test('K052 K053 K135 S5 overlapping column ranges and 100-sheet fan-in are equivalent on full and focused calculation',t=>{
  const sheets=Array.from({length:101},(_,i)=>({id:'T'+i,name:'Input'+i,kind:'worksheet'}));
  const literal=n=>({reference:'A1',row:1,column:1,content:{kind:'number',value:n}});
  const sum=Array.from({length:100},(_,i)=>'Input'+(i+1)+'!A1').join('+');
  const cells=[literal(2),...['SUM(A:A)','SUM(A1:A900000)','SUM(A1:A1000000)',sum,'SUM(B1:B4)'].map((text,i)=>({
    reference:'B'+(i+1),row:i+1,column:2,formula:{kind:'normal',text}}))];
  const tables=new Map(sheets.map((sheet,i)=>[sheet.id,{...sheet,cells:i?[literal(i)]:cells,tables:[],rows:[]}]));
  const workbook={sheets,properties:{dateSystem:'1900'},definedNames:[]};
  const calc=options=>calculateXlsxModel(workbook,tables,[],options);
  const start=performance.now();
  let plan;
  const baseline=calc({captureBindings:known=>{plan=known;}});
  assert.equal(baseline.value('T0','B5').value,5056);
  tables.get('T80').cells[0]=literal(123);
  cells[0]=literal(7);
  const changed=calc({references:[['T80','A1'],['T0','A1']],bindingPlan:plan});
  const rebuilt=calc({});
  assert.equal(changed.metrics.evaluatedFormulas,5);
  assert.equal(changed.value('T0','B5').value,5114);
  assert.deepEqual(changed.value('T0','B5'),rebuilt.value('T0','B5'));
  t.diagnostic(JSON.stringify({scenario:'S5',ms:performance.now()-start,full:rebuilt.metrics,incremental:changed.metrics}));
});
test('K031 K132 S6 extreme corner, whole-column formatting, enormous declared extent and empty grid',t=>{
  const start=performance.now();
  for(const variant of ['corners','column','declared','empty']){
    const archive=unzipSync(createBlankXlsx());
    const target='xl/worksheets/sheet1.xml';
    const initial=variant==='corners'||variant==='column';
    const body=initial?'<sheetData><row r="1"><c r="A1"><v>1</v></c></row><row r="1048576"><c r="XFD1048576"><v>2</v></c></row></sheetData>':'<sheetData/>';
    archive[target]=Buffer.from(Buffer.from(archive[target]).toString()
      .replace('dimension ref="A1"','dimension ref="A1:XFD1048576"')
      .replace('<sheetData/>',(variant==='column'?'<cols><col min="1" max="16384" width="12" customWidth="1"/></cols>':'')+body));
    const session=open(zipSync(archive));
    const grid=()=>session.ast().worksheets.get(first);
    assert.equal(grid().cells.length,initial?2:0);
    assert.ok(grid().rows.length<=2);
    assert.equal(value(session,'XFD1048576',first),initial?2:null);
    const corner={kind:'sheet.setCell',sheet:first,cell:'XFD1048576',value:4};
    const prev=session.ast();
    assert.throws(()=>session.apply({...corner,cell:'XFE1048576'}));
    assert.equal(prev,session.ast());
    session.apply(corner);
    session.apply({...corner,cell:'B1',value:null,formula:{kind:'normal',text:'SUM(XFD:XFD)'}});
    assert.equal(value(session,'B1',first),4);
    const compiled=session.compile();
    const reopened=open(compiled.bytes);
    assert.equal(value(reopened,'B1',first),4);
    assert.ok(reopened.ast().worksheets.get(first).cells.length<=3);
    assert.ok(compiled.bytes.length<10000);
    t.diagnostic(JSON.stringify({scenario:'S6',variant,rows:grid().rows.length,cells:grid().cells.length,bytes:compiled.bytes.length,
      elapsed:performance.now()-start,peakKiB:process.resourceUsage().maxRSS}));
    session.close();reopened.close();
  }
});
