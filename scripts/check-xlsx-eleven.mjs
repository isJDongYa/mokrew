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
import { packageFile } from './document-check.mjs';
// Run at the root of a built checkout. No desktop or external connection is needed.
import assert from 'node:assert/strict';
import {readFileSync,writeFileSync,mkdirSync} from 'node:fs';


import {join,resolve} from 'node:path';
import {pathToFileURL} from 'node:url';
import {createRequire} from 'node:module';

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
const bytes=(s,mode='incremental')=>s.compile({mode}).bytes;

const options={preview:false,clock:{now:()=>new Date(2026,11,13,12)},random:()=>.5,formulaEnvironment:{locale:'zh-CN',documentPath:'check.xlsx'}};
const output=resolve(process.argv[2]??'dist/test-results/xlsx-eleven');
mkdirSync(output,{recursive:true});
const write=(name,data)=>writeFileSync(join(output,name),typeof data==='string'||Buffer.isBuffer(data)?data:JSON.stringify(data,null,2)+'\n');
const trace=(s,cell)=>read(s,{scope:'calculation',sheetId:sid,cell});
const recalc=s=>s.apply({kind:'workbook.recalculate'});
const check=(b,expected)=>{for(const [a,v] of Object.entries(expected))assert.equal(val(b,a),v,a);};
const verifyModes=(s,verify)=>{
 for(const mode of ['incremental','full']){
  const b=open('saved.xlsx',bytes(s,mode),options);
  recalc(b);verify(b);b.close();
 }
};
const {analyzeFormulaCompatibility:analyze}=await import(pathToFileURL(join(toolsPath,'growth.document.xlsx/dist/engine/xlsxRuntime/compatibility/formulas.js')));
{
 const b=blank('fields.xlsx',options);
 run(b,set('A1',7),formula('B1','FIELDVALUE(A1,"Height")'),formula('B2','FIELDVALUE("sample","Height")'),
  formula('B3','ERROR.TYPE(B2)'),formula('B4','IFERROR(B1,33)'),formula('B5','ERROR.TYPE(1/0)'));
 const expected={B1:'#FIELD!',B2:'#FIELD!',B3:13,B4:33,B5:2};
 check(b,expected);verifyModes(b,t=>check(t,expected));
 recalc(b);
 assert.equal(trace(b,'B1').diagnostic.reason,'not-rich');
 assert.equal(trace(b,'B2').diagnostic.reason,'not-one-reference');
 b.apply(formula('C1','IFERROR(#FIELD!,7)'));
 assert.equal(analyze('IFERROR(#FIELD!,7)').issues[0].risk,'formula-loss');
 verifyModes(b,t=>{assert.equal(val(t,'C1'),7);assert.equal(cell(t,'C1').formula.text,'IFERROR(#FIELD!,7)')});
 assert.ok(!analyze('"#FIELD!"').issues.length);
 b.close();
 if(process.argv[3]){
  const raw=readFileSync(process.argv[3]),s=open('rich.xlsx',raw,options);
  run(s,formula('T1','FIELDVALUE(D2,"Height")'),formula('T2','IFERROR(T1*2,-1)'),formula('T3','ERROR.TYPE(T1)'));
  const valid={T1:17.25,T2:34.5,T3:'#N/A'},deleted={T1:'#FIELD!',T2:-1,T3:13};
  check(s,valid);
  const samples=[trace(s,'T1')];
  s.apply({kind:'sheet.setRichValue',sheetId:sid,cell:'D2',richValue:null});
  check(s,deleted);samples.push(trace(s,'T1'));
  verifyModes(s,t=>check(t,deleted));
  assert.ok(s.undo());check(s,valid);assert.ok(s.redo());check(s,deleted);
  s.close();
  const parts=unzipSync(raw),path='xl/worksheets/sheet1.xml';
  const xml=Buffer.from(parts[path]).toString();
  const changed=xml.replace(/(<(?:x:)?c [^>]*r="D2"[^>]*vm=")\d+"/u,(_,prefix)=>prefix+'9999"');
  assert.notEqual(changed,xml);
  parts[path]=Buffer.from(changed);
  const broken=Buffer.from(zipSync(parts));
  write('broken-vm.xlsx',broken);
  const z=open('broken.xlsx',broken,options);
  // A broken vm blocks parsing of this worksheet. Keep its original bytes
  // and reject mutation instead of fabricating a scalar or a formula result.
  const state=z.state();
  assert.throws(()=>z.apply(formula('T1','FIELDVALUE(D2,"Height")')),e=>{
    samples.push({code:e.code,message:e.message});
    return e.code==='XLSX_COMMAND_FAILED'&&/value metadata index is out of range/u.test(e.message);
  });
  assert.deepEqual(z.state(),state);assert.deepEqual(z.serialize(),broken);
  z.close();
  write('field.json',samples);
 }
 console.log('F021 FIELDVALUE and error identity OK');
}
{
 const b=blank('xml.xlsx',options);
 const xml='<r><n a="z">19</n><n a="b">2E2</n><n a="1">tail</n></r>';
 const cases=[
 [xml,'/r/n[1]',19,'matched'],[xml,'/r/n[2]/@a','b','matched'],[xml,'//n',19,'matched'],
 [xml,'/r/f','#VALUE!','no-match'],['<r xmlns="urn:x"><n>1</n></r>','/r/n','#VALUE!','unsupported-namespace'],
 ['<r></f>','/r','#VALUE!','invalid-xml'],['<!DOCTYPE r><r>v</r>','/r','#VALUE!','declarations-blocked'],
 [xml,'/r/n[0]','#VALUE!','unsupported-path'],[xml,'/r'.repeat(33),'#VALUE!','depth-limit'],
 [xml,'/r'.repeat(257),'#VALUE!','path-limit'],['<r>'+'<n/>'.repeat(4097)+'</r>','//n','#VALUE!','result-limit'],
 [xml,'/r','#VALUE!','mixed-content'],[xml,'/r/n/@unknown','#VALUE!','no-match']];
 run(b,...cases.flatMap(([v,path],i)=>[set('A'+(i+1),v),set('B'+(i+1),path),formula('C'+(i+1),'FILTERXML(A'+(i+1)+',B'+(i+1)+')')]),
  {...set('D1',null),formula:{kind:'dynamicArray',range:'D1:D3',text:'FILTERXML(A1,"//n")'}},
  formula('E1','FILTERXML(REPT("a",20000)&REPT("b",20000),"/r")'));
 recalc(b);
 const rows=cases.map(([v,path,out,reason],i)=>{
  const a='C'+(i+1),t=trace(b,a).diagnostic;
  assert.equal(val(b,a),out,a);assert.equal(t.reason,reason,a);
  return {a,...t};
 });
 check(b,{D1:19,D2:200,D3:'tail',E1:'#VALUE!'});
 const {localXmlValues}=await import(pathToFileURL(join(toolsPath,'growth.document.xlsx/dist/engine/xlsxRuntime/spreadsheet/formulaXml.js')));
 const limit={};assert.equal(localXmlValues('a'.repeat(32768),'/n',limit),undefined);assert.equal(limit.reason,'input-limit');
 verifyModes(b,z=>check(z,{D1:19,D2:200,D3:'tail',C6:'#VALUE!'}));
 write('xml.json',[...rows,limit]);b.close();
 console.log('F022 XML paths, order, conversion and limits OK');
}
{
 const b=blank('models.xlsx',options);
 const history=[3,6,3,6,4,7,4.1,7,5,8,5,8];
 const range='B1:B12,A1:A12';
 const formulas=['FORECAST.ETS(13,'+range+')','FORECAST.ETS.SEASONALITY('+range+')',
  ...Array.from({length:8},(_,i)=>'FORECAST.ETS.STAT('+range+','+(i+1)+')'),
  ...[13,16].flatMap(t=>[.8,.95].map(p=>'FORECAST.ETS.CONFINT('+t+','+range+','+p+')'))];
 const errors=['FORECAST.ETS.STAT('+range+',0)','FORECAST.ETS.STAT('+range+',9)',
  'FORECAST.ETS.CONFINT(13,'+range+',-0.1)','FORECAST.ETS.CONFINT(13,'+range+',1)',
  'FORECAST.ETS(13,'+range+',12)'];
 run(b,{kind:'sheet.setRange',sheet:sid,startCell:'A1',values:history.map((v,i)=>[i+1,v])},
  ...[...formulas,...errors].map((v,i)=>formula('C'+(i+1),v)));
 recalc(b);
 const snapshot=s=>formulas.map((f,i)=>({f,answer:val(s,'C'+(i+1)),...trace(s,'C'+(i+1)).solver}));
 const before=snapshot(b);
 for(let i=0;i<errors.length;i++)assert.equal(val(b,'C'+(i+15)),'#NUM!');
 assert.equal(trace(b,'C19').solver.fitId,undefined);
 b.apply(set('B10',8.25));
 const after=snapshot(b);
 assert.ok(before[0].fitId&&before[0].fitId!==after[0].fitId);
 for(const group of [before,after]){
  assert.equal(new Set(group.map(x=>x.fitId)).size,1);
  assert.equal(group[1].answer,group[0].period);
  assert.deepEqual(group.slice(2,10).map(x=>x.statistic),['alpha','beta','gamma','MASE','sMAPE','MAE','RMSE','step']);
  assert.deepEqual(group.slice(2,10).map(x=>x.unit),['ratio','ratio','ratio','ratio','ratio','value','value','timeline']);
  assert.equal(group[9].answer,1);
  assert.equal(group[8].answer,group[0].rmse);
  for(const i of [10,12]){
   assert.ok(group[i].answer>0&&group[i+1].answer>=group[i].answer);
   assert.equal(group[i].horizon,i===10?1:4);
  }
  assert.ok(group[12].answer>=group[10].answer);
 }
 verifyModes(b,s=>assert.deepEqual(snapshot(s),after));
 b.close();
 const {forecastSeries:predict}=await import(pathToFileURL(join(toolsPath,'growth.document.xlsx/dist/engine/xlsxRuntime/spreadsheet/formulaForecast.js')));
 const cases=[
  ['constant',[3,3,3,3,3,3],0],['trend',[1,2,3,4,5],0],['short',[1,3],0],
  ['p2',[1,3,1,3,1,3],2],['p4',[1,1,1,5,1,1,1,5,1,1,1,5],4],
  ['unsorted',[1,1,3,1,3,3],2,[3,1,4,5,2,6]],['gap',[2,4,8,10],0,[1,2,4,5]],
  ['duplicate',[2,3,5,6,8],0,[1,2,2,3,4]]];
 const axes=cases.map(([label,values,period,axis])=>{
  const times=axis??values.map((_,i)=>i+1);
  const input={values,times,period:1,fill:1,aggregation:1,target:Math.max(...times)+1};
  const report={},forecast=predict({...input,report});
  assert.equal(period,predict({...input,metric:0}),label);
  assert.equal(period,report.period,label);
  if(period===2){assert.equal(forecast,1);assert.equal(predict({...input,period}),forecast);}
  if(label==='gap'){assert.equal(report.interpolated,'3=6');assert.equal(forecast,12);}
  if(label==='duplicate'){assert.equal(report.duplicates,1);assert.equal(forecast,10);}
  return {label,values,times,forecast,...report};
 });
 // Independent recursion and errors, including season updates. Cases have
 // nonlinear trend and a 4-step seasonal pattern, with 32 held-out forecasts.
 const series=Array.from({length:40},(_,i)=>20+Math.sin(i*.71)*.75+.025*i*i+[0,3,-2,5][i%4]);
 const trials=[];
 const close=(a,b)=>assert.ok(Math.abs(a-b)<1e-9,JSON.stringify([a,b]));
 for(let n=18;n<34;n++){
  const values=series.slice(0,n),times=values.map((_,i)=>i+1);
  const data={values,times,period:1,fill:1,aggregation:1,cache:{}};
  const stats=Array.from({length:8},(_,i)=>predict({...data,metric:i+1}));
  const p=predict({...data,metric:0});
  assert.equal(p,4);
  const [a,b,g]=stats;
  const mean=arr=>arr.reduce((x,y)=>x+y,0)/arr.length;
  let slope=(mean(values.slice(p,p*2))-mean(values.slice(0,p)))/p;
  let base=mean(values.slice(0,p))-slope*(p-1)/2;
  const cycle=values.slice(0,p).map((y,i)=>y-base-i*slope);
  const error=[],scale=[],percentage=[];
  for(let i=1;i<n;i++){
   const y=values[i],j=i%p,yhat=base+slope+cycle[j],e=y-yhat;
   const next=a*(y-cycle[j])+(1-a)*(base+slope);
   slope=b*(next-base)+(1-b)*slope;
   cycle[j]=g*(y-next)+(1-g)*cycle[j];base=next;
   error.push(Math.abs(e));scale.push(Math.abs(y-values[i-1]));percentage.push(2*Math.abs(e)/(Math.abs(y)+Math.abs(yhat)));
  }
  const rmse=Math.sqrt(mean(error.map(e=>e*e)));
  [mean(error)/mean(scale),mean(percentage),mean(error),rmse,1].forEach((x,i)=>close(x,stats[i+3]));
  for(const h of [1,4]){
   const target=n+h,report={},forecast=predict({...data,target,report});
   const actual=series[target-1],naive=series[target-1-p],independent=base+h*slope+cycle[(target-1)%p];
   close(forecast,independent);
   let multiplier=1;
   for(let k=1;k<h;k++)multiplier+=(a*(1+k*b))**2;
   const widths=[.8,.95].map((level,i)=>{
    const width=predict({...data,target,level});
    close(width,[1.2815515655446004,1.959963984540054][i]*rmse*Math.sqrt(multiplier));
    return {level,width,covered:Math.abs(actual-forecast)<=width};
   });
   assert.ok(widths[0].width>0&&widths[0].width<=widths[1].width);
   trials.push({n,h,actual,naive,forecast,independent,error:forecast-actual,naiveError:naive-actual,widths,stats,...report});
  }
  assert.equal(data.cache.fits,1);
 }
 write('forecasts.json',{before,after,axes,trials});
 console.log('F025–028 shared fits, STAT, gaps, interval and 32 holdouts OK');
}
{
 const b=blank('spelling.xlsx',options);
 run(b,formula('K2','1+2'),set('B2',19),
  {...set('E2',null),formula:{kind:'dynamicArray',text:'_xlfn.SEQUENCE(2,1,1)',range:'E2:E3'}},
  {...set('H2',null),formula:{kind:'array',text:'TRANSPOSE({1,2})',range:'H2:H3'}},
  ...['K2','E2','E3','H2','H3','B2'].map((a,i)=>formula('L'+(i+1),'FORMULATEXT('+a+')')));
 const verify=s=>{
  const k=cell(s,'K2'),a=cell(s,'E2');
  check(s,{L1:'=1+2',L2:'=SEQUENCE(2,1,1)',L3:'#N/A',L4:'{=TRANSPOSE({1,2})}',L5:'{=TRANSPOSE({1,2})}',L6:'#N/A'});
  assert.equal(k.formulaForms.readable,'=1+2');
  assert.equal(a.formulaForms.arrayDisplay,'{=SEQUENCE(2,1,1)}');
  assert.equal(a.formulaForms.stored,'_xlfn.SEQUENCE(2,1,1)');
  assert.equal(cell(s,'E3').formulaForms,undefined);
 };
 verify(b);verifyModes(b,verify);
 const results={normal:cell(b,'K2'),anchor:cell(b,'E2'),spill:cell(b,'E3'),legacy:cell(b,'H2')};
 // The reader observes the formula bar. The source and quoted parts remain lossless.
 const spellings=[
  ['K4','_xlfn.ERF.PRECISE(K2)','=ERF.PRECISE(K2)'],
  ['K5','_xlfn.LET(_xlpm.x,2,_xlpm.x+1)','=LET(x,2,x+1)'],
  ['K6','IF(K2=3,"_xlfn.SEQUENCE(3)",_xlfn.ERF.PRECISE(1))','=IF(K2=3,"_xlfn.SEQUENCE(3)",ERF.PRECISE(1))'],
  ['K7','SUM(_xlfn.ANCHORARRAY(E2))','=SUM(E2#)'],
  ['K8','"_xlfn.X(_xlpm.x)"','="_xlfn.X(_xlpm.x)"'],
  ['K9','_xlfn.SINGLE(H2:H5)','=@H2:H5'],
  ['K10','_xlfn.FORMULATEXT(E2)','=FORMULATEXT(E2)'],
 ];
 run(b,...spellings.flatMap(([ref,source],i)=>[formula(ref,source),formula('M'+(i+4),'FORMULATEXT('+ref+')')]));
 const verifyBar=s=>{
  for(const [i,[ref,source,expected]]of spellings.entries()){
   const c=cell(s,ref);
   assert.equal(c.formula.text,source);
   assert.equal(c.formulaForms.bar,expected);
   assert.equal(val(s,'M'+(i+4)),expected);
  }
 };
 verifyBar(b);verifyModes(b,verifyBar);
 b.apply(formula('K2','2+1'));check(b,{K2:3,L1:'=2+1'});
 b.apply(set('K2',3));check(b,{L1:'#N/A'});
 assert.ok(b.undo());check(b,{L1:'=2+1'});assert.ok(b.redo());check(b,{L1:'#N/A'});
 assert.ok(b.undo());assert.ok(b.undo());verify(b);
 run(b,{kind:'sheet.setRangeStyle',sheetId:sid,range:'K2',style:{protection:{hidden:true,locked:true}}},
  {kind:'sheet.setRangeStyle',sheetId:sid,range:'H2',style:{protection:{hidden:true,locked:true}}},
  {kind:'sheet.setProtection',sheetId:sid,protection:{sheet:true}});
 check(b,{L1:'#N/A',L4:'#N/A',L5:'#N/A'});
 results.hidden=cell(b,'K2');
 assert.equal(read(b,{scope:'syntax',sheetId:sid,cell:'K2'}).source,null);
 assert.equal(read(b,{scope:'search',sheetId:sid,target:'formula',query:'1+2'}).items.length,0);
 assert.equal(results.hidden.formulaForms,undefined);assert.equal(results.hidden.formula,undefined);
 verifyModes(b,s=>check(s,{L1:'#N/A',L4:'#N/A',L5:'#N/A'}));
 b.apply({kind:'sheet.setProtection',sheetId:sid,protection:null});
 verify(b);b.close();
 if(process.argv[4]){
  const shared=open('shared.xlsx',readFileSync(process.argv[4]),options);
  const id='workbook:sheet:2';
  shared.apply(formula('Q2','FORMULATEXT(E5)',id));
  const inspect=s=>{
   const forms=cell(s,'E5',id).formulaForms;
   assert.equal(forms.effective,'B5+10');assert.equal(forms.readable,val(s,'Q2',id));
   assert.equal(forms.stored,'');
   return forms;
  };
  results.shared=inspect(shared);verifyModes(shared,inspect);shared.close();
 }
 write('spelling.json',results);console.log('F030 AST spelling, spill, legacy and hidden OK');
}
{
 const b=blank('root.xlsx',options);
 const cases=[['-4',-4,0,'2i'],['3+4j',3,4,'2+j'],['-4+1E-20i',-4,1e-20],['-4-1E-20j',-4,-1e-20],
  ['8i',0,8,'2+2i'],['-8j',0,-8,'2-2j'],['-1E-200',-1e-200,0],['0',0,0,'0'],[' 3-4i ',3,-4,'2-i']];
 run(b,...cases.flatMap(([str],i)=>[set('A'+(i+1),str),formula('B'+(i+1),'IMSQRT(A'+(i+1)+')'),
  formula('C'+(i+1),'IMREAL(B'+(i+1)+')'),formula('D'+(i+1),'IMAGINARY(B'+(i+1)+')')]),formula('B10','IMSQRT("2+3k")'));
 const roots=cases.map(([input,x,y,expected],i)=>{
  const [text,u,v]=['B','C','D'].map(a=>val(b,a+(i+1)));
  if(expected!==undefined)assert.equal(text,expected);
  assert.ok(u>=0&&(y<0?v<0:v>=0));
  if(x<0&&y)assert.ok(u>0);
  assert.ok(Math.abs(u*u-v*v-x)<=Math.hypot(x,y)*1e-13);
  assert.ok(Math.abs(2*u*v-y)<=Math.abs(y)*1e-13);
  return {input,text,u,v,x,y,squared:[u*u-v*v,2*u*v]};
 });
 assert.equal(val(b,'B10'),'#NUM!');write('roots.json',roots);b.close();
 console.log('F036 principal root, signs, small nonzero terms and spelling OK');
}
{
 const b=blank('case.xlsx',options);
 const cases=[['éCOLE a-b c2d','École A-B C2D'],['ßETA straße','SSeta Straße'],
  ['i ı İ ISTANBUL','I I İ Istanbul'],['中文abc-123g','中文abc-123G'],['e\u0301COLE','E\u0301Cole'],
  ['xİz','Xi\u0307z'],['éCOLE i-ß 2b','École I-SS 2B'],['z\u{10428}1\u{10428}a','Z\u{10428}1\u{10400}a']];
 const points=str=>Array.from(str).map(c=>'U+'+c.codePointAt(0).toString(16).toUpperCase().padStart(4,'0'));
 run(b,...cases.flatMap(([str],i)=>[set('A'+(i+1),str),formula('B'+(i+1),'PROPER(A'+(i+1)+')')]));
 const samples=cases.map(([input,result],i)=>{
  const actual=val(b,'B'+(i+1));assert.deepEqual(points(actual),points(result));
  return {input,result,before:points(input),after:points(actual),lengthDelta:points(actual).length-points(input).length,
   boundaries:Array.from(input).flatMap((c,i,chars)=>/\p{L}/u.test(c)&&!/\p{L}/u.test(chars[i-1]??'')?[i]:[])};
 });
 verifyModes(b,s=>cases.forEach(([,v],i)=>assert.equal(val(s,'B'+(i+1)),v)));
 write('proper.json',samples);b.close();
 console.log('F050 Unicode casing, boundaries, expansion and code points OK');
}
for(const f of ['PROPER(A1)','PROPER("中ß")','IMSQRT("-4+1e-12i")','FILTERXML(A1,"//x")',
 'FORECAST.ETS(5,{2;4;6;9},{1;2;3;4})','FORECAST.ETS(5,{2;4;6;8},{1;2;3;4},2)',
 'FORECAST.ETS.STAT({2;4;6;8},{1;2;3;4},9)','FORMULATEXT(E2)']){
 assert.ok(analyze(f).issues.length>0,f);
}
assert.equal(analyze('PROPER("ß")').issues[0].risk,'unicode-case');
// An offline witness for native recalc. The cached inputs all contain zero.
// Only the reader of a separately saved External file can attest the native values.
{
 const s=blank('witness.xlsx',options);
 const rich=height=>({kind:'sheet.setRichValue',sheetId:sid,cell:'D2',richValue:{type:'Dimension',
  entries:[{key:'_DisplayString',valueType:'string',value:'Meter'},{key:'Height',valueType:'number',value:height}],
  fallback:{type:'string',value:'Meter'}}});
 run(s,set('A1',0),set('D2','Meter'),set('D3','Meter'));
 s.apply(rich(17.25));
 // Model a producer that explicitly marks Height as visible. No command
 // may infer this permission from an entry name or a fallback scalar.
 const pkg=unzipSync(bytes(s));s.close();
 pkg['xl/richData/flags.xml']=Buffer.from('<rvTypesInfo xmlns="http://schemas.microsoft.com/office/spreadsheetml/2017/richdata2"><types><type name="Dimension"><keyFlags><key name="Height"><flag name="ShowInDotNotation" value="1"/></key></keyFlags></type></types></rvTypesInfo>');
 pkg['xl/richData/_rels/rich-value-structures.xml.rels']=Buffer.from('<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rFlags" Type="http://schemas.microsoft.com/office/2017/06/relationships/rdRichValueTypes" Target="flags.xml"/></Relationships>');
 pkg['[Content_Types].xml']=Buffer.from(Buffer.from(pkg['[Content_Types].xml']).toString().replace('</Types>','<Override PartName="/xl/richData/flags.xml" ContentType="application/vnd.ms-excel.rdRichValuetypes+xml"/></Types>'));
 const seeded=open('seeded.xlsx',Buffer.from(zipSync(pkg,{mtime:new Date(2026,11,13)})),options);
 const tests=['_xlfn.FIELDVALUE(D2,"Height")','_xlfn.FIELDVALUE(D2,"Missing")','_xlfn.FIELDVALUE(D3,"Height")',
  'ERROR.TYPE(_xlfn.FIELDVALUE("sample","Height"))','IFERROR(_xlfn.FIELDVALUE(D2,"Height"),-1)',
  'ISERROR(_xlfn.FIELDVALUE(D2,"Height"))','_xlfn.FILTERXML("<r><n>19</n></r>","/r/n")',
  ...['-4','-4+1E-20i','-4-1E-20j','3+4j','8i','-8j'].map(v=>'IMSQRT("'+v+'")'),
  ...['éCOLE a-b c2d','ßETA straße','i ı İ ISTANBUL','中文abc-123g','e\u0301COLE','xİz'].map(v=>'PROPER("'+v+'")')];
 const addresses=tests.map((_,i)=>'B'+(i+2));
 run(seeded,...tests.map((f,i)=>formula(addresses[i],'IF($A$1=0,0,'+f+')')));
 const raw=bytes(seeded);seeded.close();
 write('witness.xlsx',raw);
 const b=open('witness.xlsx',raw,options);
 b.apply(set('A1',1));recalc(b);
 check(b,{B2:17.25,B3:'#FIELD!',B4:'#FIELD!',B5:13,B6:17.25,B7:false,B8:19});
 write('witness.json',addresses.map((a,i)=>({address:a,formula:tests[i],value:val(b,a),kind:cell(b,a).valueKind})));
 b.apply(rich(9.75));check(b,{B2:9.75,B6:9.75});
 b.apply({kind:'sheet.setRichValue',sheetId:sid,cell:'D2',richValue:null});check(b,{B2:'#FIELD!',B6:-1});
 assert.ok(b.undo());check(b,{B2:9.75,B6:9.75});
 b.close();console.log('Rich witness creation, edit and removal OK');
}
{
 // Seed plain errors so the simulated producer owns all vm bindings.
 // Writing FIELDVALUE here would already create a rich value catalog.
 const input=blank('encoding.xlsx',options);
 run(input,set('A1',1),set('E1','sample'),formula('B1','VALUE("B1")'),
  formula('C1','VALUE("C1")'),formula('D1','VALUE("x")'));
 const parts=unzipSync(bytes(input));
 input.close();
 const sheet='xl/worksheets/sheet1.xml';
 let contents=Buffer.from(parts[sheet]).toString();
 assert.ok(!contents.includes(' vm='));
 const field='_xlfn.FIELDVALUE(E1,"Height")';
 for(const [ref,vm,expression] of [['B1',1,'IF(A1=1,'+field+',VALUE("x"))'],['C1',2,field]]){
  const seed='<f>VALUE("'+ref+'")</f>';
  assert.ok(contents.includes(seed));
  contents=contents.replace('r="'+ref+'"','r="'+ref+'" vm="'+vm+'"').replace(seed,'<f>'+expression+'</f>');
 }
 parts[sheet]=Buffer.from(contents);
 const main='http://schemas.openxmlformats.org/spreadsheetml/2006/main';
 const rich='http://schemas.microsoft.com/office/spreadsheetml/2017/richdata';
 const rel='http://schemas.microsoft.com/office/2017/06/relationships/';
 const targets=[['metadata.xml','http://schemas.openxmlformats.org/officeDocument/2006/relationships/sheetMetadata','sheetMetadata'],
  ['richData/x.xml',rel+'rdRichValue','rdRichValue'],['richData/s.xml',rel+'rdRichValueStructure','rdRichValueStructure']];
 const append=(p,tag,items)=>{parts[p]=Buffer.from(Buffer.from(parts[p]).toString().replace('</'+tag+'>',items.join('')+'</'+tag+'>'));};
 append('xl/_rels/workbook.xml.rels','Relationships',targets.map(([path,type],i)=>'<Relationship Id="bind'+i+'" Type="'+type+'" Target="'+path+'"/>'));
 append('[Content_Types].xml','Types',targets.map(([path,,type],i)=>'<Override PartName="/xl/'+path+'" ContentType="application/'+(i?'vnd.ms-excel.':'vnd.openxmlformats-officedocument.spreadsheetml.')+type+'+xml"/>'));
 parts['xl/metadata.xml']=Buffer.from('<metadata xmlns="'+main+'" xmlns:rd="'+rich+'"><metadataTypes count="1"><metadataType name="XLRICHVALUE" minSupportedVersion="120000"/></metadataTypes><futureMetadata name="XLRICHVALUE" count="2">'+[0,1].map(i=>'<bk><extLst><ext uri="{3E2802C4-A4D2-4D8B-9148-E3BE6C30E623}"><rd:rvb i="'+i+'"/></ext></extLst></bk>').join('')+'</futureMetadata><valueMetadata count="2"><bk><rc t="1" v="0"/></bk><bk><rc t="1" v="1"/></bk></valueMetadata></metadata>');
 parts['xl/richData/x.xml']=Buffer.from('<rvData xmlns="'+rich+'" count="2"><rv s="0"><v>12</v><v>1</v></rv><rv s="1"><v>12</v><v>Height</v></rv></rvData>');
 parts['xl/richData/s.xml']=Buffer.from('<rvStructures xmlns="'+rich+'" count="2"><s t="_error"><k n="errorType" t="i"/><k n="propagated" t="b"/></s><s t="_error"><k n="errorType" t="i"/><k n="field" t="s"/></s></rvStructures>');
 const b=open('extended.xlsx',Buffer.from(zipSync(parts)),options);
 const expected={B1:'#FIELD!',C1:'#FIELD!',D1:'#VALUE!'};
 check(b,expected);
 assert.deepEqual(cell(b,'B1').errorEncoding,{legacy:'#VALUE!',type:12,propagated:true,propagatedPresent:true});
 assert.equal(cell(b,'C1').errorEncoding.propagated,false);
 assert.equal(cell(b,'C1').errorEncoding.propagatedPresent,false);
 assert.equal(cell(b,'D1').errorEncoding,undefined);
 b.apply(set('A1',0));
 const verify=s=>{check(s,{...expected,B1:'#VALUE!'});assert.equal(cell(s,'B1').valueMetadataIndex,undefined);};
 verify(b);
 for(const mode of ['incremental','full']){
  const t=open('updated.xlsx',bytes(b,mode),options);
  verify(t);recalc(t);verify(t);t.close();
 }
 assert.ok(b.undo());check(b,expected);b.close();
 parts['xl/richData/x.xml']=Buffer.from(Buffer.from(parts['xl/richData/x.xml']).toString().replaceAll('<v>12</v>','<v>13</v>'));
 const calc=open('calc.xlsx',Buffer.from(zipSync(parts)),options);
 check(calc,{B1:'#CALC!',C1:'#CALC!',D1:'#VALUE!'});
 assert.deepEqual(cell(calc,'B1').errorEncoding,{legacy:'#VALUE!',type:13,propagated:true,propagatedPresent:true});
 calc.close();
 parts['xl/richData/x.xml']=Buffer.from(Buffer.from(parts['xl/richData/x.xml']).toString().replaceAll('<v>13</v>','<v>404</v>'));
 const negative=open('unknown.xlsx',Buffer.from(zipSync(parts)),options);
 check(negative,{B1:'#VALUE!',C1:'#VALUE!',D1:'#VALUE!'});negative.close();
 console.log('Rich errors, untouched #VALUE!, binding removal, undo and full roundtrip OK');
}
{
 const api=await import(pathToFileURL(join(toolsPath,'document/dist/opc/opc/package.js')));
 const name='xl/media/test.bin';
 const data=Buffer.alloc(16*1024*1024+1,67);
 const seed=blank('source.xlsx',options);
 const src=Buffer.from(zipSync({...unzipSync(bytes(seed)),[name]:data},{level:0}));
 seed.close();
 const lazy=buf=>api.readOoxmlArchive(buf,{},undefined,undefined,path=>path===name);
 const original=lazy(src);
 const copy=api.cloneOoxmlResources(original);
 assert.ok(api.sharesDeferredOoxmlResource(copy,original,name));
 const out=api.writeOoxmlArchive(copy,{adaptive:true});
 assert.equal(api.ooxmlResourceStatus(original,name).state,'unloaded');
 assert.ok(data.equals(unzipSync(out)[name]));
 copy.set(name,Buffer.from('changed'));
 assert.equal(api.unchangedOoxmlResource(original,copy,name),undefined);
 const bad=Buffer.from(src);bad[bad.length>>1]^=1;
 const corrupt=lazy(bad);
 assert.throws(()=>api.writeOoxmlArchive(corrupt,{adaptive:true}),{code:'XLSX_RESOURCE_FAILED'});
 assert.equal(api.ooxmlResourceStatus(corrupt,name).state,'failed');
 assert.equal(api.ooxmlResourceStatus(original,name).state,'unloaded');
 assert.ok(data.equals(original.get(name)));
 assert.equal(api.ooxmlResourceStatus(original,name).state,'loaded');
 console.log('K3-033 deferred STORE, alias isolation, CRC refusal and subsequent access OK');
}
