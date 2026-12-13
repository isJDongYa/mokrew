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

const makeGrid=N=>{
 const seed=blank(),parts=unzipSync(seed.serialize());seed.close();
 const body=Array.from({length:N},(_,i)=>'<row r="'+(i+1)+'"><c r="A'+(i+1)+'"><v>'+(i+1)+'</v></c></row>').join('');
 parts['xl/worksheets/sheet1.xml']=Buffer.from('<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData>'+body+'</sheetData></worksheet>');
 return Buffer.from(zipSync(parts,{level:1}));
};
const memory=()=>{global.gc?.();return {...process.memoryUsage(),active:process.getActiveResourcesInfo()}};
const histories=[];
for(const [name,config] of [['default',{}],['limited',{historyLimit:25,historyByteLimit:4096}],['oversize',{historyByteLimit:512}]]){
 const s=blank('book.xlsx',{...config,preview:false});
 const samples=[memory()];
 for(let i=1;i<=10000;i++){
   s.apply(set('A1',name==='oversize'&&i%100===0?'x'.repeat(2048)+i:i));
   if(i%2000===0)samples.push({i,info:s.historyInfo({breakdown:true}),...memory()});
 }
 const h=s.historyInfo();assert.equal(h.discarded+h.undo,10000);
 assert.equal(h.undo,name==='default'?1024:name==='limited'?25:0);
 const last=val(s,'A1');
 if(h.undo){s.undo();assert.equal(val(s,'A1'),9999);s.redo();assert.equal(val(s,'A1'),last);}
 assert.equal(read(s,{scope:'changeLog',since:4096}).requiresSnapshot,true);
 const saved=s.compile();s.acceptSaved(saved.revision);assert.equal(s.state().dirty,false);
 const t=open('book.xlsx',saved.bytes,options);assert.equal(val(t,'A1'),last);
 t.close();s.close();
 histories.push({name,samples,after:memory()});console.log(name,h);
 write('history-10000.json',histories);
}
const tests=[];
for(const N of [249999,250000,250001,1000000]){
 const opts={paged:true,preview:false},s=open('grid.xlsx',makeGrid(N),opts);
 const availability=read(s,{scope:'availability',sheetId:sid,commandKind:'sheet.setRangeStyle'});
 assert.equal(availability.pagedCells,N);
 assert.equal(availability.status,N>250000?'limited':'may-expand');
 const before=s.state(),history=s.historyInfo(),initial=s.ast();
 if(N>250000){
   assert.throws(()=>s.prepare({kind:'sheet.setRangeStyle',sheetId:sid,range:'A1',style:{font:{bold:true}}}),{code:'XLSX_GRID_NEEDS_FULL_LOAD'});
 }
 const proposal=s.prepare(set('A3',55));assert.ok(s.cancel(proposal.token));assert.deepEqual(s.state(),before);
 assert.equal(s.ast(),initial);assert.deepEqual(s.historyInfo(),history);
 s.apply(set('A3',-44444));
 const scans=[];
 if(N===1000000)for(const query of ['-44444','not-found']){
    let offset=0,scanned=0,pages=0,found=[];
    do{
     const view=read(s,{scope:'search',sheetId:sid,query,scanLimit:16384,limit:25,offset});
     pages++;scanned+=view.scanned;found.push(...view.items.map(x=>x.reference));offset=view.nextOffset;
     assert.ok(view.scanned<=16384&&pages<100);
    }while(offset!==undefined);
    assert.equal(scanned,N);assert.deepEqual(found,query==='-44444'?['A3']:[]);
    scans.push({query,scanned,pages,found});
 }
 const t=open('reopened.xlsx',bytes(s),opts);
 assert.equal(val(t,'A3'),-44444);assert.equal(val(t,'A'+N),N);
 t.close();s.close();tests.push({N,availability,scans,after:memory()});write('grid-budget.json',tests);console.log('grid',N);
}
