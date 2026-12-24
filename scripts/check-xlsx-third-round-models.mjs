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

{
 const {evaluateFinanceFunction}=await import(pathToFileURL(join(toolsPath,'growth.document.xlsx/dist/engine/xlsxRuntime/spreadsheet/formulaFinance.js')));
 const {evaluateSecurityFunction}=await import(pathToFileURL(join(toolsPath,'growth.document.xlsx/dist/engine/xlsxRuntime/spreadsheet/securityPricing.js')));
 const {forecastSeries}=await import(pathToFileURL(join(toolsPath,'growth.document.xlsx/dist/engine/xlsxRuntime/spreadsheet/formulaForecast.js')));
 const rates=[],bills=[],trials=[];
 for(const [parameters,root] of [
  [[2,-230,100,362,0,.09],.1],[[2,-230,100,362,0,.21],.2],[[2,-230,100,400,0,.5],'#NUM!'],
  [[1,-1000.0001,1000],1e-7],[[1,-999.9999,1000],-1e-7],[[12,-100,1200,0,0,-1],'#NUM!'],
  [[12,-100,1200,0,1,-.01],0],[[12,-100,1100],.0136470306776937],[[12,-100,1100,50,1,.05],null],
 ]){
  let trace;
  const answer=evaluateFinanceFunction('RATE',parameters,value=>trace=value);
  if(typeof root==='string'){assert.equal(answer,root);rates.push({parameters,answer,trace});continue;}
  assert.ok(Number.isFinite(answer));
  if(root!==null)assert.ok(Math.abs(answer-root)<1e-12);
  const [n,p,pv,fv=0,due=0]=parameters;
  let balance=pv;
  for(let i=0;i<n;i++)balance=(balance+(due?p:0))*(1+answer)+(due?0:p);
  const residual=balance+fv;
  assert.ok(Math.abs(residual)<1e-9);
  rates.push({parameters,answer,trace,residual});
 }
 for(const dateSystem of ['1900','1904']){
  const serial=(m,d)=>Date.UTC(2024,m-1,d)/86400000+(dateSystem==='1900'?25569:24107);
  const start=serial(2,1);
  const test=(name,args,expected)=>{
    const actual=evaluateSecurityFunction(name,args,dateSystem);
    assert.ok(consistent(actual,expected),JSON.stringify({dateSystem,name,args,expected,actual}));
    bills.push({dateSystem,name,args,expected,actual});
  };
  for(const days of [-1,0,1,28,29,180,181,182,183,365,366,367]){
    const end=start+days;
    for(const discount of [.05,.12]){
      const denom=360-discount*days;
      test('TBILLEQ',[start+.1,end+.4,discount],days<0||days>366?'#NUM!':365*discount/denom);
      test('TBILLPRICE',[start,end,discount],days<=0||days>366?'#NUM!':100*(1-discount*days/360));
    }
    test('TBILLYIELD',[start,end,95],days<=0||days>366?'#NUM!':5/95*360/days);
  }
  for(const basis of [0,1,2,3,4]){
    const days=[30,29,29,29,30][basis],year=[360,366,360,365,360][basis];
    test('RECEIVED',[start,serial(3,1),100,.03,basis],100/(1-.03*days/year));
    test('INTRATE',[start,serial(3,1),100,102,basis],.02*year/days);
    test('PRICEDISC',[start,serial(3,1),.03,100,basis],100*(1-.03*days/year));
    test('YIELDDISC',[start,serial(3,1),98,100,basis],2/98*year/days);
    const args=[start,serial(3,1),serial(1,1),.04,100,basis];
    const issueToStart=basis===0||basis===4?30:31;
    test('YIELDMAT',args,((1+.04*(issueToStart+days)/year)/(1+.04*issueToStart/year)-1)*year/days);
  }
 }
 for(const name of ['linear','noisy','outlier','constant']){
   const data=Array.from({length:32},(_,i)=>name==='constant'?8:4+2*i+(name==='noisy'?Math.sin(i+.1):name==='outlier'&&i===15?25:0));
   for(let n=16;n<=30;n+=2){
     const times=data.slice(0,n).map((_,i)=>i+1),values=data.slice(0,n),target=n+1;
     const opts={values,times,period:0,fill:1,aggregation:1,target,cache:{}};
     const y=forecastSeries(opts),width=forecastSeries({...opts,level:.95});
     const stat=Array.from({length:8},(_,i)=>forecastSeries({...opts,metric:i+1}));
     const [alpha,beta]=stat;
     // Independent Holt recurrence using the fitted parameters.
     let l=values[0],t=values[1]-l;
     const residual=[];
     for(const v of values.slice(1)){
       const pred=l+t,next=alpha*v+(1-alpha)*pred;
       t=beta*(next-l)+(1-beta)*t;l=next;residual.push(v-pred);
     }
     assert.ok(Math.abs(l+t-y)<1e-10);
     const mse=residual.reduce((s,e)=>s+e*e,0)/residual.length;
     assert.ok(Math.abs(Math.sqrt(mse)-stat[6])<1e-10);
     assert.ok(Math.abs(1.959963984540054*Math.sqrt(mse)-width)<1e-8);
     trials.push({name,n,actual:data[n],y,width,stat,independent:l+t,error:y-data[n],covered:Math.abs(y-data[n])<=width+1e-12});
   }
 }
 write('models.json',{rates,bills,trials});
 console.log('RATE cash-flow residuals',rates.length,'securities',bills.length,'ETS holdouts',trials.length);
}

// C-079/080. Follow the same cases through edit, calculation trace and both compilers.
// The expected bill prices are derived independently of the runtime pricing function.
{
 const {rates,trials}=JSON.parse(readFileSync(join(output,'models.json'),'utf8'));
 assert.deepEqual(rates.filter(r=>typeof r.answer==='string').map(r=>[r.trace.method,r.trace.status]),
  [['no-bracket','not-converged'],['invalid-guess','not-converged']]);
 assert.ok(rates.filter(r=>typeof r.answer==='number').every(r=>r.trace.status==='converged'));
 assert.equal(trials.length,32);
 const counts={};
 for(const family of ['linear','constant','outlier','noisy']){
  const group=trials.filter(t=>t.name===family);
  assert.equal(group.length,8);
  for(const item of group){
   const actual=family==='constant'?8:4+2*item.n+(family==='noisy'?Math.sin(item.n+.1):0);
   assert.equal(item.actual,actual);
   assert.ok(item.width>=0 && Number.isFinite(item.width));
   assert.equal(item.covered,item.independent-item.width<=actual+1e-12 && item.independent+item.width>=actual-1e-12);
   if(family==='constant'||family==='linear')assert.ok(item.covered);
  }
  counts[family]=group.filter(t=>t.covered).length;
 }
 console.log('ETS holdouts covered by family',counts);
 const s=blank('trace.xlsx',options);
 const cases=[
  ['RATE(A1,-200,8000)',null],['RATE(A1,-200,8000,0,0.9)',null],
  ['RATE(A1,-200,8000,0,1.8,0.1)',null],['RATE(2,,100,A2)',null],
  ['RATE(2,,100)','#VALUE!'],['RATE(2,-230,100,400,0,0.5)','#NUM!'],
  ['RATE(12,-100,1200,0,2)','#NUM!'],['RATE(12,-100,1200,0,0,-1)','#NUM!'],
  ['TBILLEQ(A3+0.1,A4+0.9,A5)',null],['TBILLPRICE(A3+0.1,A4+0.9,A5)',null],['TBILLYIELD(A3+0.1,A4+0.9,A6)',null],
  ['TBILLEQ(A3,A3,0.05)',365*.05/360],['TBILLPRICE(A3,A3,0.05)','#NUM!'],['TBILLYIELD(A3,A3,98.45)','#NUM!'],
  ...['TBILLEQ','TBILLPRICE','TBILLYIELD'].flatMap(fn=>
   ['A3,A4,0','A3,A4,-1','-1,A4,0.05','A3,4000000,1','A3,A3+367,1','A4,A3,1']
    .map(params=>[fn+'('+params+')','#NUM!'])),
 ];
 const params=(n,end,days,discount,price)=>[n,end,45000,45000+days,discount,price];
 const inputs=values=>values.map((v,i)=>set('A'+(i+1),v));
 function verify(doc,values,phase){
  const [n,end,start,due,discount,price]=values;
  const days=due-start;
  const answers=new Map([[3,Math.sqrt(-end/100)-1],[8,365*discount/(360-discount*days)],
   [9,100*(1-discount*days/360)],[10,(100-price)/price*360/days]]);
  const actual=[];
  for(const [index,[source,expected]] of cases.entries()){
   const address='B'+(index+1),c=cell(doc,address);
   assert.equal(c.formulaForms.stored,source);
   assert.equal(c.calculationIssue,undefined);
   assert.equal(c.valueKind,typeof expected==='string'?'error':'number',source);
   actual.push(c.value);
   if(index<3){
    const advance=index===2;
    let balance=8000;
    for(let i=0;i<n;i++)balance=(balance-(advance?200:0))*(1+c.value)-(advance?0:200);
    assert.ok(Math.abs(balance)<1e-8,source+' balance '+balance);
   }else if(typeof expected==='string')assert.equal(c.value,expected,source);
   else assert.ok(Math.abs(c.value-(answers.get(index)??expected))<1e-10,source);
   if(phase!=='edited')assert.equal(c.resultSource,'part-cache',source);
   if(phase!=='reopened' && (index<4 || index>=8 && index<=10)){
    const report=read(doc,{scope:'calculation',sheetId:sid,cell:address});
    assert.equal(report.execution,'evaluated',source);
    assert.equal(report.source,phase==='edited'?'calculated':'part-cache',source);
    if(index<4)assert.equal(report.solver.status,'converged',source);
   }
  }
  assert.equal(actual[0],actual[1]);
  return actual;
 }
 let prior;
 for(const values of [params(48,-121,62,.09,98.45),params(60,-144,180,.075,95)]){
  run(s,...inputs(values),...(prior?[]:cases.map(([text],i)=>formula('B'+(i+1),text))));
  const expected=verify(s,values,'edited');
  if(prior)for(const i of [0,1,2,3,8,9,10])assert.notEqual(expected[i],prior[i]);
  prior=expected;
  for(const mode of ['incremental','full']){
   const copy=open('trace.xlsx',bytes(s,mode),options);
   assert.deepEqual(verify(copy,values,'reopened'),expected);
   copy.apply({kind:'workbook.recalculate'});
   assert.deepEqual(verify(copy,values,'recalculated'),expected);
   copy.close();
  }
 }
 s.close();
 console.log('C-079/C-080 RATE and Treasury bill cell types, cache, trace, changed inputs and both save modes OK');
}
