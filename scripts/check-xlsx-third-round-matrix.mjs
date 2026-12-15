// Run after check-xlsx-function-matrix.mjs. A private matrix needs its original workbook.
import assert from 'node:assert/strict';
import {readFileSync,writeFileSync} from 'node:fs';
import {join,resolve} from 'node:path';
import {consistent} from './xlsx-third-round-cases.mjs';
import {formulaMatrixInput,checkMatrix,localFunctions,modes,sha} from './xlsx-regression-contract.mjs';
import {createXlsxDocumentSession as open,createEmptyXlsxDocumentSession as blank} from '../dist/tree/node_modules/@mokrew/growth.document.xlsx/dist/engine/xlsxRuntime/session.js';
import {xlsxFunctionInventory as inventory} from '../dist/tree/node_modules/@mokrew/growth.document.xlsx/dist/engine/xlsxRuntime/spreadsheet/functionInventory.js';

const sid='workbook:sheet:1';
const set=(cell,value,sheet=sid)=>({kind:'sheet.setCell',cell,value,sheet});
const formula=(cell,text,sheet=sid)=>({...set(cell,null,sheet),formula:{kind:'normal',text}});
const run=(s,...commands)=>s.apply({kind:'document.batch',commands});
const read=(s,selector)=>s.readWorkbookView({view:'xlsx-agent-ast',selector}).xlsx;
const cell=(s,cell,sheetId=sid)=>read(s,{scope:'cell',cell,sheetId}).cell;
const val=(b,address,sheet)=>cell(b,address,sheet).value;
const options={preview:false,clock:{now:()=>new Date(2026,11,13,12)},random:()=>.5,formulaEnvironment:{locale:'zh-CN',documentPath:'check.xlsx'}};
const output=resolve(process.argv[2]??'dist/test-results/xlsx-matrix');
const write=(name,data)=>writeFileSync(join(output,name),ArrayBuffer.isView(data)?data:JSON.stringify(data,null,2)+'\n');
const info=JSON.parse(readFileSync(join(output,'回归版本.json')));
const source=process.argv[3] ? readFileSync(process.argv[3])
  : info.fixture ? readFileSync(join(output,'Mokrew-Core2.xlsx')) : formulaMatrixInput(blank,options);
const data=readFileSync(join(output,'参数矩阵.json'));
const records=JSON.parse(data);
const local=localFunctions(inventory);
assert.equal(info.input,sha(source),'matrix source changed');
assert.equal(info.catalog,sha(JSON.stringify(inventory)),'matrix inventory changed');
assert.equal(info.matrix,sha(data),'matrix record changed');
assert.deepEqual(info.modes,modes);
assert.equal(info.local,local.length);
assert.equal(info.rows,local.length*modes.length);
checkMatrix(records,local);
const names=records.filter(x=>x.mode==='原始');
const s=open('check.xlsx',source,options);
const updates=names.map(({address,expression})=>formula(address,'IF($N$1=1,'+expression+',NA())'));
run(s,set('N1',0),...updates);
for(const {address,name} of names)assert.equal(val(s,address),'#N/A',name);
s.apply(set('N1',1));
const results=[];
for(const {name,address,expression,value,evaluation} of names){
 const refs=records.filter(x=>x.name===name);
 assert.equal(refs.length,modes.length);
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
s.apply({kind:'sheet.insertRows',sheetId:sid,beforeRow:10+names.length,count:1});
const snap=t=>names.map(({address})=>{
 const c=cell(t,address);return [address,c.valueKind,c.value,c.formula?.text];
});
const expected=snap(s);
for(const mode of ['incremental','full']){
 const buf=s.compile({mode}).bytes;
 write('matrix-'+mode+'.xlsx',buf);
 const t=open('check.xlsx',buf,options);t.apply({kind:'workbook.recalculate'});
 assert.deepEqual(snap(t),expected);
 t.close();
}
s.undo();s.apply(set('N1',0));
for(const {address,name} of names)assert.equal(val(s,address),'#N/A',name);
s.close();
const d=open('check.xlsx',source,options);
run(d,set('F2','No'),set('F3',1),formula('P125','DGET(B2:C6,"Price",F2:F3)'));
assert.equal(val(d,'P125'),5);d.apply(set('C3',19));assert.equal(val(d,'P125'),19);
d.close();
const spill=blank('check.xlsx',options);
try {
  run(spill,formula('E2','SEQUENCE(2)'),formula('G2','SUM(_xlfn.ANCHORARRAY(E2))'),formula('G3','FORMULATEXT(E2)'));
  assert.equal(val(spill,'G2'),3);
  assert.equal(val(spill,'G3'),'=_xlfn.SEQUENCE(2)');
  spill.apply(formula('E2','SEQUENCE(3)'));
  assert.equal(val(spill,'G2'),6);
  assert.equal(val(spill,'G3'),'=_xlfn.SEQUENCE(3)');
} finally { spill.close(); }
for(const row of results){
 const extra={
   FIELDVALUE:'check-xlsx-third-round-fixtures.mjs / rich-full.xlsx',
   GETPIVOTDATA:'check-xlsx-third-round-fixtures.mjs / pivot-plus-full.xlsx',
   DGET:'DGET unique criterion 5 to 19',NA:'NA always returns #N/A',
   ANCHORARRAY:'SEQUENCE source, sum 3 to 6',FORMULATEXT:'SEQUENCE(2) to SEQUENCE(3)',
 };
 if(extra[row.name])row.additionalEvidence=extra[row.name];
 if(row.direct==='error')assert.ok(row.additionalEvidence,row.name);
}
write('matrix-results.json',results);
console.log(names.length+' direct witnesses, '+names.length+' × '+modes.length+' modes, 0 → 1 → 0 dependency, undo, dual re-open and recalculate OK');
