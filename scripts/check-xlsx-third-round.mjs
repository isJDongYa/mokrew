import { packageFile } from './document-check.mjs';
// Run at the root of a built checkout. No desktop or external connection is needed.
import assert from 'node:assert/strict';
import {writeFileSync,existsSync,mkdirSync} from 'node:fs';
import {vectors,consistent,cases} from './xlsx-third-round-cases.mjs';
import {readFileSync} from 'node:fs';
import {join,resolve} from 'node:path';
import {pathToFileURL} from 'node:url';
import {createRequire} from 'node:module';
import {createHash} from 'node:crypto';
const root=process.cwd();
const req=createRequire(join(root,'package.json'));
const {zipSync,unzipSync}=req('fflate');
const toolsPath=packageFile('');
const {createXlsxDocumentSession:open,createEmptyXlsxDocumentSession:blank}=await import(pathToFileURL(join(toolsPath,'growth.document.xlsx/dist/engine/xlsxRuntime/session.js')));

const sid='workbook:sheet:1';
const set=(cell,value,sheet=sid)=>({kind:'sheet.setCell',cell,value,sheet});
const formula=(cell,text,sheet=sid)=>({...set(cell,null,sheet),formula:{kind:'normal',text}});
const run=(s,...commands)=>s.apply({kind:'document.batch',commands});
const read=(s,selector)=>s.readWorkbookView({view:'xlsx-agent-ast',selector}).xlsx;
const cell=(s,cell,sheetId=sid)=>read(s,{scope:'cell',cell,sheetId}).cell;
const val=(b,address,sheet)=>cell(b,address,sheet).value;
const grid=(s,row=1,count=4,column=1,width=5,sheet=sid)=>s.readWorkbookView({view:'grid',sheet,rowStart:row,rowCount:count,columnStart:column,columnCount:width}).rows.flatMap(r=>r.cells);
const bytes=(s,mode='incremental')=>s.compile({mode}).bytes;
const reopen=(s,options)=>open('roundtrip.xlsx',s.serialize(),options);

const options={preview:false,clock:{now:()=>new Date(2026,11,13,12)},random:()=>.5,formulaEnvironment:{locale:'zh-CN',documentPath:'check.xlsx'}};
const output=resolve(process.argv[2]??'dist/test-results/xlsx-round-three');
mkdirSync(output,{recursive:true});
const write=(name,data)=>writeFileSync(join(output,name),typeof data==='string'||Buffer.isBuffer(data)?data:JSON.stringify(data,null,2)+'\n');
const saveJson=(s,keys)=>keys.map(address=>{
  const c=cell(s,address);
  return {address,kind:c.valueKind,value:c.value??null,formula:c.formula?.text,issue:c.calculationIssue?.code};
});
function seed(){
 const book=blank('check.xlsx',options);
 const cmds=[set('A1',1),formula('E2','SEQUENCE(2,1,1)'),formula('K2','1+2'),set('M2',true),set('M3','ABC'),
  {kind:'sheet.setRange',sheet:sid,startCell:'B2',values:[['No','Price'],[1,5],[2,7],[3,8],[4,9]]},
  {kind:'sheet.setRange',sheet:sid,startCell:'G2',values:[[1,1,1],[2,2,3],[3,2,1],[4,3,3],[5,5,1],[6,7,3]]}];
 run(book,...cmds);
 return book;
}

const engine=await import(pathToFileURL(join(toolsPath,'growth.documents/dist/xlsx-read.js')));
const {formulaPolicy,analyzeFormulaCompatibility}=await import(pathToFileURL(join(toolsPath,'growth.document.xlsx/dist/engine/xlsxRuntime/spreadsheet/formulaCompatibility.js')));
const {xlsxFunctionInventory}=await import(pathToFileURL(join(toolsPath,'growth.document.xlsx/dist/engine/xlsxRuntime/spreadsheet/functionInventory.js')));
const ids=cases.map(x=>x[0]);
assert.equal(new Set(ids).size,72);
assert.deepEqual(xlsxFunctionInventory.filter(v=>formulaPolicy(v.name)).map(v=>v.name).sort(),[...ids].sort());
assert.equal(ids.filter(n=>formulaPolicy(n).risk==='unrecognized-name').length,60);
{
 const s=seed(),results=[];
 for(let i=0;i<vectors.length;i++)vectors[i].address='O'+(12+4*i);
 run(s,...vectors.map(v=>formula(v.address,v.expression)));
 const keys=vectors.map(v=>v.address),base=saveJson(s,keys);
 base.forEach((c,i)=>{
   const v=vectors[i],trace=read(s,{scope:'calculation',sheetId:sid,cell:v.address});
   if(v.name==='RATE'&&typeof v.expected==='number'){
     const [n,p,pv,fv=0,due=0]=v.expression.slice(5,-1).split(',').map(Number);
     let balance=pv;
     for(let j=0;j<n;j++)balance=(balance+(due?p:0))*(1+c.value)+(due?0:p);
     assert.ok(Math.abs(balance+fv)<1e-9&&Math.abs(c.value-v.expected)<1e-12);
   }else assert.ok(consistent(c.value,v.expected),JSON.stringify({c,v}));
   assert.equal(c.kind,typeof v.expected==='number'?'number':v.expected.startsWith('#')?'error':'formulaString',v.expression);
   assert.equal(trace.execution,'evaluated',v.expression);
   results.push({...c,name:v.name,expected:v.expected,execution:trace.execution});
 });
 for(const mode of ['incremental','full']){
   const compiled=bytes(s,mode);
   write('vectors-'+mode+'.xlsx',compiled);
   const t=open('check.xlsx',compiled,options);
   t.apply({kind:'workbook.recalculate'});
   assert.deepEqual(saveJson(t,keys),base,mode);
   t.close();
 }
 write('vectors.json',results);
 s.close();
 console.log('numeric and typed references',results.length,'distinct',ids.length,'dual compile and recalculate OK');
}
{
 const s=seed();
 for(const value of [{v:3},'\ud800',Infinity]){
   const p=read(s,{scope:'availability',commandKind:'sheet.setCell',parameters:{cell:'B1',value},sheetId:sid});
   assert.equal(p.code,'XLSX_INVALID_ARGUMENT');
   assert.notEqual(p.status,'available');
   assert.throws(()=>s.prepare(set('B1',value)),{code:'XLSX_INVALID_ARGUMENT'});
 }
 let p=s.prepare(set('B1',7));
 const a=s.observeCell(sid,'A1');
 assert.equal(read(s,{scope:'cell',cell:'B3',sheetId:sid}).cell.value,1);
 s.commit(p.token);
 assert.equal(s.resolveCell(a).cell,'A1');
 assert.equal(val(s,'B1'),7);
 p=s.prepare({kind:'sheet.insertRows',sheetId:sid,beforeRow:1,count:1});
 const b=s.observeCell(sid,'B1');
 s.commit(p.token);assert.equal(s.resolveCell(b).cell,'B2');
 s.undo();assert.equal(s.resolveCell(b).cell,'B1');
 p=s.prepare({kind:'document.batch',commands:[set('C10',1),set('C11',2)]});
 s.observeCell(sid,'C3');
 assert.throws(()=>s.commit(p.token),{code:'XLSX_STALE_PLAN',cause:'observation-registered',retryable:true});
 assert.equal(val(s,'C10'),null);
 p=s.prepare(set('C10',1));s.apply(set('C11',2));assert.throws(()=>s.commit(p.token),{code:'XLSX_STALE_PLAN'});
 s.close();
 console.log('preflight and reviewed cell handles OK');
}
{
 const s=seed(),source={id:'same',revision:1};
 const call=async selector=>(await engine.readWorkbookAst({xlsx:selector},source,async q=>s.readWorkbookView(q))).xlsx;
 const selector={scope:'range',sheetId:sid,range:'B2:C6',limit:2,scanLimit:4,includeCost:true};
 let page=await call(selector);
 const first=page;
 const rows=[];
 while(true){
   rows.push(...page.items.map(x=>x.reference));
   assert.ok(page.cost.scanned<=4);
   if(!page.nextCursor)break;
   page=await call({...selector,cursor:page.nextCursor});
 }
 assert.equal(rows.length,10);assert.equal(new Set(rows).size,10);
 const stable=await call({scope:'overview'});
 s.apply(set('C20',1));s.undo();
 await assert.rejects(call({...selector,cursor:first.nextCursor}),{code:'XLSX_STALE_READ'});
 await assert.rejects(call({scope:'overview',snapshot:stable.snapshot}),{code:'XLSX_STALE_READ'});
 const cost=await call({scope:'search',query:'nonexistent',scanLimit:2,includeCost:true});
 assert.equal(cost.items.length,0);assert.equal(cost.cost.scanned,2);assert.ok(cost.nextCursor);
 assert.throws(()=>read(s,{scope:'precedents',cell:'K2',sheetId:sid,scanLimit:2}),{code:'XLSX_READ_BUDGET'});
 s.apply(set('A20','x'.repeat(2000)));
 assert.throws(()=>read(s,{scope:'cell',sheetId:sid,cell:'A20',maxBytes:1024}),{code:'XLSX_READ_BUDGET'});
 assert.equal((await call({scope:'cell',sheetId:sid,cell:'A20'})).cell.value.length,2000);
 const cal=await call({scope:'calculation',sheetId:sid,cell:'K2'});
 const same=await call({scope:'overview'});
 s.apply({kind:'workbook.recalculate'});
 assert.equal(same.snapshot,(await call({scope:'overview'})).snapshot);
 await assert.rejects(call({scope:'calculation',sheetId:sid,cell:'K2',snapshot:cal.snapshot}),{code:'XLSX_STALE_READ'});
 s.close();
 console.log('snapshot, cursor, generation, scan and byte budgets OK');
}
{
 const s=blank('test.xlsx',{historyLimit:1});
 for(let i=1;i<=515;i++)s.apply(set('A1',i));
 const log=read(s,{scope:'changeLog',since:0});
 assert.equal(log.gap,true);assert.equal(log.requiresSnapshot,true);
 const last=read(s,{scope:'changeLog',since:512,limit:2});
 assert.equal(last.total,3);assert.equal(last.nextOffset,2);assert.equal(last.items[0].generation,513);
 s.undo();s.redo();
 assert.deepEqual(read(s,{scope:'changeLog',since:515}).items.map(x=>x.direction),['undo','redo']);
 s.close();
 console.log('bounded change journal and explicit history gap OK');
}
{
 const s=seed();
 run(s,formula('A11','IF(A1=1,RANK.AVG(2,{1;2;2;3},0),0)'),formula('A12','RANK.EQ(2,{1;2;2;3},0)'),
   formula('A13','RMB(-1234.565,2)'),formula('A14','CHISQ.DIST.RT(B3,2)'),formula('A15','1+1'));
 const a=s.ast(),state=s.state(),original=s.compile().bytes,receipt=s.outputReceipt();
 const copy=s.compile({target:'compatible-copy'});
 assert.equal(copy.copy,true);assert.equal(copy.report.compatibility.rewritten.length,4);
 assert.deepEqual(s.outputReceipt(),receipt);assert.deepEqual(s.state(),state);assert.equal(s.ast(),a);
 assert.deepEqual(s.compile().bytes,original);
 const t=open('copy.xlsx',copy.bytes,options);
 assert.ok(!cell(t,'A11').formula.text.includes('RANK'));
 assert.ok(cell(t,'A13').formula.text.startsWith('DOLLAR('));
 assert.ok(cell(t,'A14').formula.text.startsWith('CHIDIST('));
 assert.equal(val(t,'A11'),2.5);assert.equal(val(t,'A12'),2);
 t.apply(set('A1',0));assert.equal(val(t,'A11'),0);
 t.apply(set('B3',6));assert.ok(consistent(val(t,'A14'),Math.exp(-3)));
 t.close();
 assert.equal(analyzeFormulaCompatibility('"RANK.AVG(2,{1;2;2;3})"').issues.length,0);
 assert.equal(analyzeFormulaCompatibility('RANK.EQ(A1,{1;2;2;3})').proposal,undefined);
 assert.equal(analyzeFormulaCompatibility('LET(x,1,RANK.EQ(2,{1;2;2;3}))').proposal,undefined);
 assert.equal(analyzeFormulaCompatibility('RMB(2,2)','en-US').proposal,undefined);
 assert.equal(analyzeFormulaCompatibility('F.DIST(1,2,3,TRUE)').proposal,'1-FDIST(1,2,3)');
 assert.equal(analyzeFormulaCompatibility('F.DIST(1,2,3,FALSE)').proposal,undefined);
 assert.equal(analyzeFormulaCompatibility('F.DIST(A1,2,3,TRUE)').proposal,undefined);
 s.apply(formula('A16','RANK.AVG(B3,{1;2;2;3})'));
 assert.throws(()=>s.compile({target:'compatible-copy'}),{code:'XLSX_UNSAFE_COMPATIBLE_COPY'});
 s.close();
 console.log('compatible copy, source isolation, name and loss controls OK');
}

{
 const b=seed();
 const branches=b.capabilities().commands;
 // Check each published shape against the reviewed protocol fixture. Counts
 // alone miss a removed command replaced by another, or a duplicate profile.
 const expected=new Map();
 for(const row of readFileSync(new URL('xlsx-command-profiles-v1.tsv',import.meta.url),'utf8').trim().split('\n').slice(1)){
   const [kind,readPolicy,routes,profiles]=row.split('\t');
   assert.ok(!expected.has(kind),'duplicate expected command '+kind);
   expected.set(kind,{readPolicy,routes:routes.split(','),profiles:profiles.split('|')});
 }
 const {XLSX_COMMAND_CATALOG}=await import(pathToFileURL(join(toolsPath,'growth.document.xlsx/dist/engine/xlsxRuntime/spreadsheet/commandProtocol.js')));
 const registered=new Set(XLSX_COMMAND_CATALOG.map(item=>item.kind));
 assert.equal(registered.size,XLSX_COMMAND_CATALOG.length);
 for(const kind of registered)assert.ok(expected.has(kind),'unlisted handler '+kind);
 const editor=join(root,'packages/growth.document.xlsx/src/engine/xlsxRuntime/editor');
 const mentions=(...files)=>new Set(files.flatMap(file=>[...readFileSync(file,'utf8')
   .matchAll(/['"]((?:document|workbook|sheet)\.\w+)['"]/gu)].map(match=>match[1])));
 const transaction=join(editor,'transaction.ts');
 const handlers={
   domain:mentions(join(editor,'workbook.ts'),transaction),
   source:new Set([...registered,...mentions(join(editor,'sourceCommands.ts'),transaction)]),
   transaction:mentions(transaction),
   service:mentions(join(root,'packages/growth.documents/src/documents.ts')),
 };
 function validateCatalog(entries){
   const seen=new Set();
   for(const entry of entries){
     const {kind,profiles,readPolicy,routes}=entry;
     assert.ok(!seen.has(kind),'duplicate command '+kind);
     seen.add(kind);
     assert.ok(expected.has(kind),'unexpected command '+kind);
     assert.equal(new Set(profiles).size,profiles.length,'duplicate profile '+kind);
     assert.deepEqual({readPolicy,routes,profiles:[...profiles].sort()},expected.get(kind),kind);
     for(const route of routes)assert.ok(handlers[route]?.has(kind),'missing '+route+' handler '+kind);
     const service=kind==='workbook.copyWorksheetFrom',internal=kind==='workbook.importWorksheet';
     assert.deepEqual(entry.versions,[1],kind);
     assert.deepEqual([entry.agent,entry.human,entry.headless],[!internal,!internal,!service],kind);
     assert.equal(entry.permission,internal?'internal':service?'read-source/write-target':'write',kind);
     assert.equal(entry.inverse,'transaction-snapshot',kind);
   }
   for(const kind of expected.keys())assert.ok(seen.has(kind),'missing command '+kind);
 }
 validateCatalog(branches);
 assert.throws(()=>validateCatalog(branches.slice(1)),/missing command/u);
 assert.throws(()=>validateCatalog([branches[0],...branches]),/duplicate command/u);
 assert.throws(()=>validateCatalog([{...branches[0],profiles:[...branches[0].profiles,...branches[0].profiles]}]),/duplicate profile/u);
 const profiles=[...expected.values()].reduce((n,x)=>n+x.profiles.length,0);
 write('command-profiles.json',branches);
 // Exercise each published envelope independently of workbook-specific
 // object IDs. Live command replays exercise the domain checks separately.
 const {checkXlsxProtocol}=await import(pathToFileURL(join(toolsPath,'growth.document.xlsx/dist/engine/xlsxRuntime/ast/contract.js')));
 const sample=(field,tag)=>{
   if(tag==='array0')return [];
   if(tag==='array1'||tag==='arrayN') {
     const size=tag==='array1'?1:2;
     return Array.from({length:size},(_,i)=>field==='keys'?{column:i+1}:
       field==='commands'?set('A'+(i+1),i):field==='values'?[i]:i);
   }
   if(field==='content'||['anchor','formula','item','criteria','text','visual','sharingVerifier','workbookVerifier','revisionsVerifier'].includes(field)&&
      !['null','object','string'].includes(tag))return {kind:tag};
   if(field==='source' && tag==='object')return {sheetId:sid,cell:'A1',range:'A1:B2'};
   if(['range','reference'].includes(field))return tag==='area'?'A1:B3':'A1';
   switch(tag){
     case 'string':return 'A1';
     case 'one':case 'number':return 1;
     case 'many':return 2;
     case 'object':return {};
     case 'true':return true;
     case 'false':return false;
     case 'null':return null;
     default:return tag;
   }
 };
 const checked=[];
 const initial=b.ast(),before=b.state(),history=b.historyInfo();
 for(const {kind,profiles} of branches)for(const profile of profiles){
   const fields=profile==='default'?[]:profile.split(',').map(entry=>entry.split('='));
   const command={kind,commandVersion:1,argumentProfile:profile,requires:['argumentProfiles'],
      ...Object.fromEntries(fields.map(([field,tag])=>[field,sample(field,tag)]))};
   assert.doesNotThrow(()=>checkXlsxProtocol(command),kind+' '+profile);
   const {commandVersion, ...local} = command;
   assert.equal(commandVersion,1);
   assert.doesNotThrow(()=>checkXlsxProtocol(local));
   for(const [field] of fields){
     const removed={...command};
     delete removed[field];
     assert.throws(()=>checkXlsxProtocol(removed),{code:'XLSX_INVALID_ARGUMENT'});
     // Replacing a tag with an invalid instance must not fall through to
     // a different shape of the same command.
     const invalid=typeof command[field]==='boolean'? !command[field]:
       typeof command[field]==='string'&&['mode','operation','paste','direction','type','order','action','chartType','state'].includes(field)
         ? 'InvalidEnum':Number.NaN;
     assert.throws(()=>checkXlsxProtocol({...command,[field]:invalid}),{code:'XLSX_INVALID_ARGUMENT'});
   }
   for(const patch of [{commandVersion:0},{commandVersion:99},{requires:['unknown']}]){
     assert.throws(()=>checkXlsxProtocol({...command,...patch}),{code:'XLSX_UNSUPPORTED_PROTOCOL'});
   }
   for(const patch of [{sourceEntries:{}},{argumentProfile:'unknown'},{unexpected:true}]){
     assert.throws(()=>checkXlsxProtocol({...command,...patch}),{code:'XLSX_INVALID_ARGUMENT'});
   }
   assert.throws(()=>b.apply({kind:'document.batch',commandVersion:1,commands:[
     set('D13',9),{...command,argumentProfile:'unknown'}]}));
   assert.equal(b.ast(),initial);
   assert.deepEqual(b.state(),before);
   assert.deepEqual(b.historyInfo(),history);
   checked.push({kind,profile,fields:fields.length,missing:fields.length,invalid:fields.length,
     versionAndFeature:3,internalAndUnknown:3,rollback:true});
 }
 assert.equal(checked.length,profiles);
 write('command-validation.json',checked);
 const good={...set('A11',1),commandVersion:1,argumentProfile:'cell=string,sheet=string,value=number'};
 b.apply(good);
 const state=b.state(),original=b.ast();
 for(const patch of [{value:'x'},{value:undefined},{extra:'?'},{argumentProfile:'?'},{sourceEntries:[]}]) {
   assert.throws(()=>b.apply({kind:'document.batch',commands:[set('D13',9),{...good,...patch}]}));
   assert.deepEqual(state,b.state());assert.equal(b.ast(),original);
 }
 const second={kind:'workbook.addSheet',name:'Other'};
 b.apply(second);
 b.apply(formula('A12',"'Other'!A3+1"));
 const deps=read(b,{scope:'dependencies',sheetId:sid,limit:25});
 assert.ok(deps.items.some(i=>i.address==='A12'&&i.blocker==='external-reference'));
 const list=read(b,{scope:'dependencies',cell:'A12',sheetId:sid});
 assert.equal(list.items.length,1);
 const sheet=b.ast().workbook.sheets[1].id;
 b.apply(set('A3',8,sheet));assert.equal(val(b,'A12'),9);
 b.undo();assert.equal(val(b,'A12'),1);
 b.redo();assert.equal(val(b,'A12'),9);
 b.close();
 console.log('command profiles',profiles,'dependency inventory, mutation and rollback OK');
}
{
 const s=seed(),results=[];
 const worksheet=['RATE(12,-100,1200)','RATE(12,-100,1100)','RATE(2,1,1)',
   'FORECAST.ETS(7,I2:I7,G2:G7,2)','PHONETIC(B3)','RANK.AVG(-1,{-2;-1;-1;3},1)'];
 run(s,...worksheet.map((expr,i)=>formula('T'+(i+1),expr)));
 s.apply({kind:'workbook.recalculate'});
 for(let i=1;i<=6;i++)results.push([val(s,'T'+i),read(s,{scope:'calculation',sheetId:sid,cell:'T'+i})]);
 assert.equal(results[0][1].solver.method,'zero');
 assert.equal(results[1][1].solver.status,'converged');
 assert.equal(results[2][1].solver.status,'invalid-domain');
 assert.equal(results[3][1].solver.model,'additive-ETS-v2');
 assert.equal(results[4][0],'');assert.equal(results[5][0],2.5);
 const w=open('copy.xlsx',s.compile({target:'compatible-copy'}).bytes,options);
 assert.equal(val(w,'T6'),2.5);assert.ok(!cell(w,'T6').formula.text.includes('RANK'));
 w.close();s.close();
 write('solver.json',results);
 console.log('calculation method, normalized residual, phonetic and negative ties OK');
}
{
 const {forecastSeries}=await import(pathToFileURL(join(toolsPath,'growth.document.xlsx/dist/engine/xlsxRuntime/spreadsheet/formulaForecast.js')));
 const base={fill:1,aggregation:1,period:0,dateSystem:'1900'};
 const times=Array.from({length:14},(_,i)=>Date.UTC(2024,1+i,0)/86400000+25569);
 const tests=[];
 const runModel=(name,times,values,target,expected,extra={})=>{
  const cache={};
  const opts={...base,times,values,target,cache,...extra};
  const prediction=forecastSeries(opts);
  if(typeof expected==='number')assert.ok(consistent(prediction,expected),name+' '+prediction+' != '+expected);
  if(typeof expected==='string')assert.equal(prediction,expected);
  if(typeof prediction==='number'){
    const stat=Array.from({length:8},(_,i)=>forecastSeries({...opts,metric:i+1}));
    const ci=forecastSeries({...opts,level:.95});
    assert.ok(stat.every(Number.isFinite)&&ci>=0);
    assert.equal(cache.fits,1);
    tests.push({name,times,values,target,prediction,stat,ci,expected,fitCount:cache.fits});
  }else tests.push({name,prediction,expected});
 };
 const range=Array.from({length:12},(_,i)=>i+1);
 runModel('linear',range,range,13,13);
 runModel('constant',range,range.map(()=>5),13,5);
 runModel('month ends',times.slice(0,12),range,times[12],13);
 runModel('duplicate',[1,2,2,3,4],[1,1,3,3,4],5,5);
 runModel('30 percent',[1,2,3,4,6,8,10],[1,2,3,4,6,8,10],11,11);
 runModel('40 percent',[1,2,3,4,6,10],[1,2,3,4,6,10],11,'#NUM!');
 runModel('over budget',[1,2,100001],[1,2,3],100002,'#NUM!');
 runModel('noise',range,range.map((v,i)=>v+Math.sin(i)*.15),13);
 runModel('outlier',range,range.map((v,i)=>i===5?66:v),13);
 write('ets.json',tests);
 console.log('ETS grid, duplicate, 30% threshold, end-of-month, shared STAT 1–8 OK');
}

{
 const matrices=[];
 for(const kind of ['normal','array','dynamicArray']){
   for(const expression of ['MUNIT(3)','TRANSPOSE(A1:B3)','TRANSPOSE({1,2;3,4;5,6})',
     'IF(TRUE,TRANSPOSE(A1:B3),0)','IF(TRUE,MUNIT(3),0)']){
     const b=blank('matrix.xlsx',options);
     const unit=expression.includes('MUNIT');
     const range=unit?'D1:F3':'D1:F2';
     const refs=unit?['D1','E1','F1','D2','E2','F2','D3','E3','F3']:['D1','E1','F1','D2','E2','F2'];
     const vector=unit?[1,0,0,0,1,0,0,0,1]:[1,3,5,2,4,6];
     const verify=(s,updated=false)=>{
       const expected=vector.slice();
       if(updated&&expression.includes('A1:B3'))expected[4]=9;
       if(kind==='normal')expected.fill(null,1);
       assert.deepEqual(refs.map(x=>val(s,x)??null),expected,kind+' '+expression);
       const anchor=cell(s,'D1').formula;
       assert.equal(anchor.kind,kind);
       if(kind!=='normal')assert.equal(anchor.range,range);
     };
     run(b,{kind:'sheet.setRange',sheet:sid,startCell:'A1',values:[[1,2],[3,4],[5,6]]},
         {...set('D1',null),formula:{kind,text:expression,...(kind==='normal'?{}:{range})}});
     verify(b);
     b.apply(set('B2',9));verify(b,true);
     for(const mode of ['incremental','full']){
       const raw=bytes(b,mode);
       const t=open('reopened.xlsx',raw,options);
       t.apply({kind:'workbook.recalculate'});verify(t,true);
       matrices.push({kind,expression,mode,cells:saveJson(t,refs)});
       t.close();
     }
     b.undo();verify(b);b.close();
   }
 }
 write('matrices.json',matrices);
 console.log('scalar, fixed, dynamic × 5 matrices × 2 compilation modes, edits and undo OK');
}
{
 const s=seed();
 run(s,set('L1',1),set('L2',2),set('L3',2),set('L4',3),
  formula('N1','AGGREGATE(13,0,L1:L4)'),formula('N2','AGGREGATE(14,6,L1:L4,1)'),
  formula('N3','AGGREGATE(14,7,L1:L4,1)'),formula('N4','AGGREGATE(9,0,L1:L4)'),
  formula('N5','AGGREGATE(9,4,L1:L4)'));
 const snap=()=>[1,2,3,4,5].map(i=>val(s,'N'+i));
 assert.deepEqual(snap(),[2,3,3,8,8]);
 s.apply({kind:'sheet.setRowProperties',sheetId:sid,row:4,hidden:true});
 assert.deepEqual(snap(),[2,3,2,8,8]);
 s.apply(formula('L4','1/0'));assert.deepEqual(snap(),['#DIV/0!',2,2,'#DIV/0!','#DIV/0!']);
 s.apply(formula('L4','SUBTOTAL(9,L1:L3)'));assert.deepEqual(snap(),[2,5,2,5,10]);
 s.close();
 console.log('aggregate hidden, nested, errors and order statistic options OK');
}

{
 const s=seed();
 const tests=[
  ['PROPER("i I ı İ ß éCOLE éCOLE 汉字a-b c2d")','I I I İ SS École ÉCole 汉字a-B C2D'],
  ['MAXA("12",1)',12],['AVERAGEA(TRUE,"ABC")','#VALUE!'],['MINA({TRUE;"ABC"})',0],
  ['MAXA({-5;"abc"})',0],['AVERAGEA({TRUE;"ABC"})',.5],['MAX({-5;"abc"})',-5],
  ['COMBINA(0,0)',1],['COMBINA(0,1)','#NUM!'],['PERMUTATIONA(0,0)',1],['PERMUTATIONA(0,3)','#NUM!'],
  ['INDEX(FILTERXML("<r><x>1</x><x>2</x></r>","/r/x"),2,1)',2],
  ['FILTERXML("<!DOCTYPE r><r/>","/r")','#VALUE!'],['FILTERXML("<r/>",REPT("a",513))','#VALUE!'],
  ['RMB(1.005,2)','￥1.01'],['DOLLAR(-1.005,2)','￥-1.01'],['USDOLLAR(-1.005,2)','($1.01)'],
  ['IMSQRT("-3+4j")','1+2j'],['IMSQRT("-3-4i")','1-2i'],['IMSQRT("-4-0i")','2i'],
  ['RIGHTB("中A",2)',' A'],['RIGHTB("é",1)','́'],['MIDB("A中B",2,1)',' '],
  ['CHISQ.TEST({2,3;3,2},{2.5,2.5;2.5,2.5})',.5270892568655381],
  ['F.TEST(B3:B6,C3:C6)',.657106920005599],
  ['BETA.INV(1-1E-12,1,1)',1-1e-12],['BETA.DIST(1E-12,1,1,TRUE)',1e-12],
  ['F.INV.RT(1E-12,2,2)',1e12-1],['CHISQ.DIST.RT(CHISQ.INV.RT(1E-20,2),2)',1e-20],
  ['Z.TEST({1;2;3},4,1)',.9997339972474304],['ZTEST({1;2;3},4,1)',.9997339972474304],
  ['Z.TEST({3;3;3},3)','#DIV/0!'],['ZTEST({1},2)','#DIV/0!'],
  ['IMREAL(IMSQRT(-4))',0],['LEN(IMSQRT(-4))',2],
  ['EXACT(IMSQRT(-4),"2i")',true],['FORMULATEXT(K2)&"!"','=1+2!'],
  ['RIGHTB("😀",2)','😀'],['PHONETIC(M3)','ABC'],['PHONETIC(B3)',''],
 ];
 run(s,...tests.map(([text],i)=>formula('U'+(i+1),text)));
 const check=b=>tests.forEach(([expr,expected],i)=>{
  const actual=val(b,'U'+(i+1));
  assert.ok(consistent(actual,expected),JSON.stringify([expr,actual,expected]));
 });
 check(s);
 for(const mode of ['incremental','full']){
   const t=open('check.xlsx',bytes(s,mode),options);
   t.apply({kind:'workbook.recalculate'});check(t);t.close();
 }
 write('extra-results.json',tests.map(([formula,expected],i)=>({formula,expected,actual:val(s,'U'+(i+1))})));
 s.close();console.log('typed text, field, coercion, XML and numerical boundaries',tests.length,'OK');
}

{
 const results=[];
 for(const locale of ['zh-CN','en-US']){
   const env={...options,formulaEnvironment:{...options.formulaEnvironment,locale}};
   const b=blank('locale.xlsx',env);
   const inputs=[[1234.565,2,'1,234.57'],[-1234.565,2,'1,234.57'],[125,-1,'130'],[-25,-1,'30'],
     [0,0,'0'],[1.005,2,'1.01'],[1234567,0,'1,234,567']];
   const tests=inputs.flatMap(([num,dec,display],i)=>['RMB','DOLLAR','USDOLLAR'].map((name,k)=>{
     const c='BCD'[k]+(i+1);
     const yuan=name==='RMB'||name==='DOLLAR'&&locale==='zh-CN';
     const symbol=yuan?'￥':'$';
     const formatted=num<0?yuan?'￥-'+display:'($'+display+')':symbol+display;
     return {cell:c,expression:name+'(A'+(i+1)+','+dec+')',formatted};
   }));
   const rich={kind:'rich',runs:[{text:'東'},{text:'京'}]};
   const annotated={...rich,phoneticRuns:[{start:0,end:1,text:'トウ'},{start:1,end:2,text:'キョウ'}]};
   run(b,...inputs.map(([value],i)=>set('A'+(i+1),value)),
     ...tests.map(t=>formula(t.cell,t.expression)),
     {kind:'sheet.setTypedCell',sheetId:sid,cell:'E1',content:{kind:'inlineString',value:annotated}},
     {kind:'sheet.setSharedString',sheetId:sid,cell:'E2',item:annotated},
     {kind:'sheet.setSharedString',sheetId:sid,cell:'E3',item:rich},
     ...[1,2,3].map(i=>formula('F'+i,'PHONETIC(E'+i+')')));
   const verify=(s,phase)=>{
     const data=saveJson(s,tests.map(t=>t.cell));
     for(const [i,t] of tests.entries()){
       assert.equal(data[i].formula,t.expression);
       assert.equal(data[i].value,t.formatted,locale+' '+t.expression);
     }
     const phonetic=saveJson(s,['F1','F2','F3']);
     assert.deepEqual(phonetic.map(t=>t.value),['トウキョウ','トウキョウ','東京']);
     results.push({locale,phase,data,phonetic});
   };
   verify(b,'created');
   b.apply(set('A1',-1.005));assert.equal(val(b,'B1'),'￥-1.01');
   assert.ok(b.undo());
   let current=b;
   for(const mode of ['incremental','full']){
     const saved=current.compile({mode}).bytes;
     write('locale-'+locale+'-'+mode+'.xlsx',saved);
     current.close();
     current=open('locale.xlsx',saved,env);
     current.apply({kind:'workbook.recalculate'});
     verify(current,mode);
     current.apply(set('G1',1));
   }
   current.close();
 }
 write('locale.json',results);
 console.log('zh-CN and en-US, 42 currency formulas and annotated vs plain text edited, saved twice and recalculated OK');
}

{
 const breakdown=[];
 assert.throws(()=>blank('history.xlsx',{historyBudgets:{objects:-1}}),RangeError);
 assert.throws(()=>blank('history.xlsx',{historyBudgets:{unknown:0}}),TypeError);
 for(const key of ['strings','objects','calculation','resources']){
   const image='iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mNk+A8AAQUBAScY42YAAAAASUVORK5CYII=';
   const inputs={
     strings:set('A1','跨表😀'),objects:set('A1',1),calculation:formula('B1','A1+1'),
     resources:{kind:'sheet.addImage',sheetId:sid,name:'one',anchor:{kind:'oneCell',from:{row:2,column:3},width:60,height:36},mimeType:'image/png',dataBase64:image},
   };
   for(const limited of [false,true]){
     const s=blank('history.xlsx',{...options,historyBudgets:limited?{[key]:0}:{}});
     if (key === 'resources') {
       // The previous history fixture has a corrupt IDAT checksum. It must
       // neither create a drawing nor consume the history resource budget.
       const corrupted='iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M/wHwAF/gL+AvzZVQAAAABJRU5ErkJggg==';
       assert.throws(()=>s.apply({...inputs.resources,dataBase64:corrupted}),/picture content/);
       assert.equal(s.state().revision,0);
       assert.equal(s.historyInfo({breakdown:true}).usage.resources,0);
     }
     s.apply(inputs[key]);
     const info=s.historyInfo({breakdown:true});
     assert.equal(info.undo,limited?0:1,key);
     assert.equal(info.discarded,limited?1:0);
     assert.equal(info.usage[key]>0,!limited);
     assert.equal(s.state().dirty,true);
     if (key==='resources'&&!limited)assert.equal(info.usage.resources,Buffer.from(image,'base64').length);
     const t=reopen(s,options);
     if(key==='resources')assert.equal(t.ast().worksheets.get(sid).drawings.length,1);
     else assert.equal(val(t,inputs[key].cell),key==='calculation'?1:inputs[key].value);
     if(!limited){
       assert.ok(s.undo());s.apply(set('C1',1));
       assert.equal(s.historyInfo().redo,0);
       if(['calculation','resources'].includes(key))assert.equal(s.historyInfo({breakdown:true}).usage[key],0);
     }
     breakdown.push({key,limited,usage:info.usage,undo:info.undo,discarded:info.discarded});
     t.close();s.close();
     assert.ok(Object.values(s.historyInfo({breakdown:true}).usage).every(x=>x===0));
   }
 }
 write('history-charges.json',breakdown);
 console.log('history strings, objects, calculation cache and resources charged, evicted and released OK');
}
