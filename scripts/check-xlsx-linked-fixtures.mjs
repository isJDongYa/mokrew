import {createXlsxDocumentSession as open} from '../dist/tree/node_modules/@mokrew/growth.document.xlsx/dist/engine/xlsxRuntime/session.js';
import {readFileSync as read,writeFileSync as write,existsSync} from 'node:fs';
import {createHash} from 'node:crypto';
import {unzipSync,zipSync,strFromU8,strToU8} from 'fflate';
import {join} from 'node:path';
import assert from 'node:assert/strict';
const root=join(process.env.MOKREW_TEST1_DIR,'__echoink_document_fixtures__','xlsx');
const hash=b=>createHash('sha256').update(b).digest('hex');
const a='workbook:sheet:1', b='workbook:sheet:2', path='xl/worksheets/sheet1.xml';
const set=(cell,value,sheet=a)=>({kind:'sheet.setCell',sheet,cell,value});
const formula=(cell,text,sheet=a)=>({...set(cell,null,sheet),formula:{kind:'normal',text}});
const report={};
function generate(parent,tag,make,patch=x=>x){
 const bytes=read(join(root,parent)),s=open(parent,bytes,{preview:false,calculateOnOpen:true});
 let raw;
 try{
   make(s);raw=s.serialize();
 }finally{s.close()}
 const parts=unzipSync(raw);
 parts[path]=strToU8(patch(strFromU8(parts[path])));
 const compiled=zipSync(parts,{mtime:new Date(2026,0,1),level:5});
 const name='arch07-'+tag+'-'+hash(compiled).slice(0,12)+'.xlsx';
 const dest=join(root,name);
 const check=open(name,compiled,{preview:false});
 try{
   assert.deepEqual(check.ast().parseDiagnostics??[],[]);
 }finally{check.close()}
 if(existsSync(dest))assert.equal(hash(read(dest)),hash(compiled));
 else if(process.argv.includes('--publish'))write(dest,compiled,{flag:'wx'});
 report[tag]={parent,source:hash(bytes),name,original:hash(compiled)};
}
generate('arch07-X417-73b932fb.xlsx','linked',s=>{
 s.apply({kind:'workbook.addSheet',name:'Other'});
 s.apply({kind:'document.batch',commands:[set('A1',3),set('A2',17),set('A3',9),set('A4','A3'),formula('D1','INDIRECT(A4)'),formula('E1','SEQUENCE(A1,1)'),formula('F1','SUM(E1#)'),formula('G1','SUM(Z:Z)'),formula('A1','Data!H1+1',b),formula('I1','_xlfn.DEMONSTRATE(A1,"7")'),set('Z1',2)]});
},x=>x.replace(/<c r="I1".*?<\/c>/,'<c r="I1"><f>_xlfn.DEMONSTRATE(A1,"7")</f><v>74</v></c>'));
generate('arch07-group-601712a61d8a.xlsx','regroup',s=>s.apply(formula('D24','A24*3')));
const parent='arch07-X417-73b932fb.xlsx';
generate(parent,'iteration',()=>{},x=>x.replace('</row>',
 '<c r="E1"><f>(E1+1)/2</f><v>0</v></c><c r="F1"><f>1-F1</f><v>0</v></c></row>'));
generate(parent,'span',s=>{
 const c='workbook:sheet:3',d='workbook:sheet:4';
 for(const name of ['East','West','Center'])s.apply({kind:'workbook.addSheet',name});
 s.apply({kind:'document.batch',commands:[
  set('A1',12,b),set('A1',28,c),set('A1',7,d),formula('D1','SUM(East:West!A1)'),formula('E1','East!A1'),
 ]});
 s.apply({kind:'workbook.moveSheet',sheetId:d,position:2});
 s.apply({kind:'workbook.renameSheet',sheetId:b,name:'Far East'});
 s.apply({kind:'workbook.setSheetState',sheetId:b,state:'veryHidden'});
});
for(const year of ['1900','1904'])generate(parent,'date'+year,s=>{
 s.apply({kind:'workbook.addSheet',name:'Hidden dates'});
 for(const sheetId of [a,b]){
   s.apply({kind:'sheet.setRangeStyle',sheetId,range:'D1',style:{numberFormat:'yyyy-mm-dd'}});
   s.apply({kind:'sheet.setColumnProperties',sheetId,min:4,max:4,width:18});
   s.apply(set('D1',60,sheetId));
 }
 s.apply({kind:'workbook.setSheetState',sheetId:b,state:'veryHidden'});
 if(year==='1904')s.apply({kind:'workbook.setProperties',commandVersion:1,argumentProfile:'dateSystem=1904',dateSystem:year});
});
generate(parent,'display',s=>{
 const commands=[];
 const width=(column,width)=>commands.push({kind:'sheet.setColumnProperties',sheetId:a,min:column,max:column,width});
 const format=(range,numberFormat)=>commands.push({kind:'sheet.setRangeStyle',sheetId:a,range,style:{numberFormat}});
 width(4,22);width(5,7);width(6,3);width(7,22);
 format('D2','yyyy-mm-dd');format('F2','yyyy-mm-dd');format('F1','0.00');format('G1','0.00');
 s.apply({kind:'document.batch',commands});
 s.apply({kind:'document.batch',commands:[set('D1',-1254.56),set('D2',60),formula('E1','1/83'),
  formula('E2','-1/83'),set('F1',-1254.56),set('F2',60),set('G1',-1254.56),formula('G2','1/83')]});
});
generate('xlsx-31-cold-chain-rule-priorities.xlsx','priority',s=>{
 s.apply({kind:'sheet.setDataValidation',sheetId:a,source:'base',type:'custom',showErrorMessage:true,ranges:['D5:D14'],formula1:'AND(ISNUMBER(D5),D5>0)'});
},x=>x.replace(/(<x:dataValidation [^>]*xr:uid=")\{[^}]+\}/u,'$1{5912808E-99FB-3F29-7EC3-08CA58F1057C}'));
console.log(JSON.stringify(report,null,2));
