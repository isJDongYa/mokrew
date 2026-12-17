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

const dst=join(output,'K3-entry.xlsx');
const meta=JSON.parse(readFileSync(join(output,'改进兼容','交互复算.json'))).meta;
const s=seed();
const extra=[
 ['V2','TRANSPOSE(B3:C5)'],['V8','IF(A1,TRANSPOSE(B3:C5),0)'],
 ['V14','TRANSPOSE({1,5;2,7;3,8})'],['V20','IF(A1,TRANSPOSE({1,5;2,7;3,8}),0)'],
 ['V26','MUNIT(3)'],['V32','IF(A1,MUNIT(3),0)'],
 ['V38','SUM(TRANSPOSE(B3:C5))'],['V39','SUM(IF(A1,TRANSPOSE(B3:C5),0))'],
 ['V40','AGGREGATE(13,0,H2:H5)'],['V41','AGGREGATE(13,0,{1;2;2;3})'],
 ['V42','IF(A1,AGGREGATE(13,0,{1;2;2;3}),0)'],
 ['V43','MAXA({TRUE;"ABC"})'],['V44','MAXA(M2:M3)'],['V45','MAXA(TRUE,"ABC")'],
 ['X48','RMB(-1234.565,2)'],['X49','DOLLAR(-1234.565,2)'],['X50','USDOLLAR(-1234.565,2)'],
 ['X51','RMB(B3/2,0)'],['X52','RMB(-25,-1)'],['X53','DOLLAR(B3/2,0)'],['X54','USDOLLAR(B3/2,0)'],
 ['X55','RANK.AVG(-1,{-2;-1;-1;3},1)'],['X56','RANK.EQ(-1,{-2;-1;-1;3},1)'],
 ['X57','RANK.AVG(77,H2:H7,0)'],['X58','RANK.EQ(2,H2:H7,1)'],
 ['X59','ERFC((AVERAGE(H2:H7)-2)*SQRT(COUNT(H2:H7)/2))/2'],
 ['X60','ERFC((AVERAGE(H2:H7)-2)*SQRT(COUNT(H2:H7)/2)/STDEV(H2:H7))/2'],
 ['X61','PHONETIC(B3)'],['X62','PHONETIC(B2)'],['X63','PHONETIC(M3)'],
 ['X64','MIDB("A中B",2,1)'],['X65','RIGHTB("中A",2)'],['X66','MIDB("😀A",1,2)'],
 ['X67','EXACT(IMSQRT(-4),"2i")'],['X68','LEN(IMSQRT("-4j"))'],['X69','IMREAL(IMSQRT(-4))'],
 ['X70','FORMULATEXT(E2)&"!"'],['X71','EXACT(PROPER("éCOLE"),"École")'],
 ['X72','_xlfn.GROUPBY(H2:H7,G2:G7,SUM)'],['X82','_xlfn.PIVOTBY(H2:H7,I2:I7,G2:G7,SUM)'],
 ['X92','_xlfn.TRIMRANGE(B2:D7)']
];
const test=meta.map((x,i)=>['T'+(i+2),x.paste[0]]);
const addresses=[...test,...extra];
run(s,set('A1',0),...addresses.map(([k,expr])=>formula(k,expr)));
const raw=bytes(s);
if(!existsSync(dst)){
 write('K3-entry-source.xlsx',raw);
 write('K3-entry.xlsx',raw);
}
s.apply(set('A1',1));s.apply({kind:'workbook.recalculate'});
const local=saveJson(s,addresses.map(x=>x[0]));
write('input-paths.json',{test,extra,local});
s.close();
console.log('source',local.length);
