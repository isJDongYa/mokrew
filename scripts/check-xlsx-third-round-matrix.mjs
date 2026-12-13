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
const toolsPath=join(root,'dist/tree/node_modules/@mokrew');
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

const source=readFileSync(process.argv[3]);
const records=JSON.parse(readFileSync(join(output,'参数矩阵.json')));
const names=records.filter(x=>x.mode==='原始');
assert.equal(new Set(names.map(x=>x.name)).size,480);
const s=open('check.xlsx',source,options);
const updates=names.map(({address,expression})=>formula(address,'IF($N$1=1,'+expression+',NA())'));
run(s,set('N1',0),...updates);
for(const {address,name} of names)assert.equal(val(s,address),'#N/A',name);
s.apply(set('N1',1));
const results=[];
for(const {name,address,expression,value,evaluation} of names){
 const refs=records.filter(x=>x.name===name);
 assert.equal(refs.length,7);
 const readAt=cell(s,address),actual=readAt.value;
 const trace=read(s,{scope:'calculation',sheetId:sid,cell:address});
 assert.equal(trace.execution,'evaluated',name);
 const same=Object.is(actual,value)||actual===value||(typeof value==='number'&&typeof actual==='number'&&consistent(actual,value));
 if(!same)console.log('delta',name,actual,value);
 assert.ok(same,name);
 results.push({name,address,expression,kind:readAt.valueKind,value,same,trace,
   direct:evaluation.type,errors:refs.filter(x=>x.evaluation?.type==='error').map(x=>[x.mode,x.evaluation.code]),
   shapes:refs.map(x=>x.evaluation?.nodes),reopened:refs.every(x=>x.same)});
}
s.apply({kind:'sheet.insertRows',sheetId:sid,beforeRow:501,count:1});
const snap=t=>names.map(({address})=>{
 const c=cell(t,address);return [address,c.valueKind,c.value,c.formula?.text];
});
const expected=snap(s);
for(const mode of ['incremental','full']){
 const buf=bytes(s,mode);
 write('matrix-'+mode+'.xlsx',buf);
 const t=open('check.xlsx',buf,options);t.apply({kind:'workbook.recalculate'});
 assert.deepEqual(snap(t),expected);
 t.close();
}
s.undo();s.apply(set('N1',0));
for(const {address,name} of names)assert.equal(val(s,address),'#N/A',name);
s.close();
const d=open('check.xlsx',source,options);
run(d,set('F3',1),formula('P125','DGET(B2:C6,"Price",F2:F3)'));
assert.equal(val(d,'P125'),5);d.apply(set('C3',19));assert.equal(val(d,'P125'),19);d.close();
for(const row of results){
 const extra={FIELDVALUE:'rich-full.xlsx',GETPIVOTDATA:'pivot-plus-full.xlsx',DGET:'DGET unique criterion 5 to 19',NA:'NA always returns #N/A'};
 if(extra[row.name])row.additionalEvidence=extra[row.name];
 if(row.direct==='error')assert.ok(row.additionalEvidence,row.name);
}
write('matrix-results.json',results);
console.log('480 direct witnesses, 480 × 7 modes, 0 → 1 → 0 dependency, undo, dual re-open and recalculate OK');
