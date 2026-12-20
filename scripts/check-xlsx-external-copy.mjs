import { packageFile } from './document-check.mjs';
// Run at the root of a built checkout. No desktop or external connection is needed.
import assert from 'node:assert/strict';
import {writeFileSync,existsSync,mkdirSync} from 'node:fs';
import {cases} from './xlsx-third-round-cases.mjs';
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

const K=resolve(process.argv[3]);
const input=readFileSync(join(K,'基线/K3-输入.xlsx'));
const m=JSON.parse(readFileSync(join(K,'基线/本机重算.json')));
assert.deepEqual(cases.map(x=>x[0]),m.meta.map(x=>x.name));
const s=open('check.xlsx',input,options);
const extra=[
 ['P2','MIDB("A中B",2,2)'],['P3','RIGHTB("A中B",3)'],['P4','PHONETIC(B3)'],
 ['P5','DOLLAR(-1234.565,2)'],['P6','USDOLLAR(-1234.565,2)'],['P7','RMB(-1234.565,2)'],
 ['P8','PROPER("éCOLE i-ß 2b")'],['P9','ISERROR(FIELDVALUE(B3,"missing"))'],
 ['P12','ZTEST(H2:H7,2,1)'],['P13','SKEW.P({1000000000001;1000000000002;1000000000002;1000000000003;1000000000005;1000000000007})'],
 ['P14','RECEIVED(45000,45100,100,3.65,3)'],['P15','CONFIDENCE.T(0.1,1,1)'],
 ['P16','IMSQRT("-4j")'],['P17','RATE(12,-100,1200)'],['P18','RATE(12,-100,1100)'],
 ['P20','AGGREGATE(13,0,{1;2;2;3})'],['P21','AGGREGATE(13,0,H2:H5)'],
 ['P22','SUM(TRANSPOSE(B3:C4))'],['P23','SUM(TRANSPOSE({1,5;2,7}))'],
 ['P24','MAXA({TRUE;"ABC"})'],['P25','MAXA(TRUE,"ABC")'],['P26','MAXA(M2:M3)'],
 ['P28','RANK.AVG(2,{1;2;2;3},1)'],['P29','RANK.EQ(2,{1;2;2;3},1)'],
 ['P30','RANK.AVG(9,{1;2;2;3},0)'],['P31','RANK.EQ(3,{2;2;2;3},1)'],
 ['P32','RANK.AVG(2,H2:H5,1)'],['P33','RANK.EQ(2,H2:H5,1)'],
 ['P35','BETA.DIST(0.5,2,3,FALSE)'],['P36','F.DIST(2,2,2,TRUE)'],['P37','F.DIST.RT(2,2,2)'],
 ['P38','F.INV(0.25,2,2)'],['P39','F.INV.RT(0.25,2,2)'],
 ['R2','TRANSPOSE(B3:C5)'],['R8','MUNIT(3)'],
 ['R14','_xlfn.GROUPBY(H2:H7,G2:G7,SUM)'],['R24','_xlfn.PIVOTBY(H2:H7,I2:I7,G2:G7,SUM)'],
 ['R35','_xlfn.TRIMRANGE(B2:D7)'],
 ['R46','_xlfn.GROUPBY(H2:H7,G2:G7,LAMBDA(x,SUM(x)))'],
 ['R57','_xlfn.PIVOTBY(H2:H7,I2:I7,G2:G7,LAMBDA(x,SUM(x)))']
];
const edits=[...m.meta.flatMap(x=>x.paste.map((v,i)=>formula('HIJ'[i]+x.index,v))),...extra.map(([k,v])=>formula(k,v))];
run(s,...edits);
const address=[...m.meta.flatMap(x=>[...'CDEFGHIJ'].map(k=>k+x.index)),...extra.map(x=>x[0])];
const expected=saveJson(s,address);
const state=s.state();
const standard=s.compile({inspectCompatibility:true});
const digest=b=>createHash('sha256').update(b).digest('hex');
const record={original:digest(standard.bytes),before:expected,extra,meta:m.meta};
write('K3-普通导出.xlsx',standard.bytes);
const created=s.compile({target:'compatible-copy',acceptFormulaTextChange:true});
assert.deepEqual(s.state(),state);
assert.deepEqual(saveJson(s,address),expected);
assert.equal(created.copy,true);
record.copy=digest(created.bytes);
record.report=created.report.compatibility;
write('K3-兼容导出.xlsx',created.bytes);
if(process.argv.includes('--prepare')){
  writeFileSync(join(output,'K3-native-recalc.xlsx'),created.bytes,{flag:'wx'});
}
for(const [key,data] of [['original',standard.bytes],['copy',created.bytes]]){
 const t=open('check.xlsx',data,options);
 t.apply(set('A1',1));t.apply({kind:'workbook.recalculate'});
 const rows=saveJson(t,address);
 const traces=rows.map(x=>read(t,{scope:'calculation',sheetId:sid,cell:x.address}));
 record[key+'Results']=rows;
 record[key+'Traces']=traces;
 for(const mode of ['incremental','full']){
   const saved=t.compile({mode}).bytes;
   const u=open('check.xlsx',saved,options);
   u.apply({kind:'workbook.recalculate'});
   const after=saveJson(u,address);
   assert.deepEqual(after,rows);
   write(key+'-'+mode+'.xlsx',saved);
   u.close();
 }
 t.close();
}
const delta=record.originalResults.filter((x,i)=>x.kind!==record.copyResults[i].kind ||
 (x.value!==record.copyResults[i].value && !(typeof x.value==='number'&&typeof record.copyResults[i].value==='number'&&
  x.value!==0&&Math.abs((x.value-record.copyResults[i].value)/x.value)<1e-12)));
assert.deepEqual(delta,[]);
const native=join(output,'K3-native-recalc.xlsx');
if(existsSync(native)&&digest(readFileSync(native))!==record.copy){
 const t=open('check.xlsx',readFileSync(native),options);
 assert.equal(val(t,'A1'),1);
 record.native=digest(readFileSync(native));
 record.nativeRead=saveJson(t,address);
 t.apply({kind:'workbook.recalculate'});
 record.nativeRecalculated=saveJson(t,address);
 t.close();
}
write('交互复算.json',record);
console.log('External export',record.copy,record.report.rewritten.length,'conversions, no local drift',address.length);
s.close();
