import { documentCheck } from '../document-check.mjs';
import assert from 'node:assert/strict';
import {test,after} from 'node:test';
import {writeFileSync} from 'node:fs';
import {unzipSync,zipSync,strFromU8,strToU8} from 'fflate';
import {blank,open,sheet,set,formula,batch,range,read,recalc,round,sha} from '../xlsx-function-roundtrip.mjs';

const checkFiles = documentCheck('xlsx', 'calendar-functions');
// ECMA-376 P1 §18.17.7 dates/times and MS-XLSX §2.2.3 DAYS / ISOWEEKNUM.
// All fixtures are generated in memory. Does not change the machine's clock or zone.

const file='calendar.xlsx',part='xl/worksheets/sheet1.xml';
const options={preview:false,clock:{now:()=>new Date(2024,1,29,13,14,15,125)},formulaEnvironment:{locale:'zh-CN'}};
const project=(s,scope,cell)=>s.readWorkbookView({view:'xlsx-agent-ast',selector:{scope,sheetId:sheet,cell}}).xlsx;
const spell=f=>f.replace(/\b(DAYS|ISOWEEKNUM)\(/gu,'_xlfn.$1(');
const output=checkFiles.output + '/report.json';
const report={locale:'zh-CN',wallTime:'2024-02-29T13:14:15.125',cases:[],copies:[],clocks:[]};
const num='#NUM!',bad='#VALUE!';
const fraction=(h,m,s)=>(3600*h+60*m+s)/86400;
const midday=fraction(13,14,15.125);
// Independent calendar oracle. setUTCFullYear does not reinterpret years 1–99 as 1901–1999.
function ordinal(y,m,d){
  const time=new Date(0);
  time.setUTCFullYear(y,m-1,d);
  return time.valueOf()/86400000;
}
function serial(system,strict){
  return (y,m,d)=>{
    const n=ordinal(y,m,d);
    if(system==='1904')return n-ordinal(1904,1,1);
    return n-ordinal(1899,12,30)-Number(!strict&&n<ordinal(1900,3,1));
  };
}
const weekendCodes=[[1,'0000011'],[2,'1000001'],[3,'1100000'],[4,'0110000'],[5,'0011000'],[6,'0001100'],[7,'0000110'],
  [11,'0000001'],[12,'1000000'],[13,'0100000'],[14,'0010000'],[15,'0001000'],[16,'0000100'],[17,'0000010']];
function rows(system,strict){
  const d=serial(system,strict),old=system==='1900'&&!strict;
  const min=old?0:d(1,1,1),max=d(9999,12,31);
  const leap=d(2024,2,29),monday=d(2024,1,1);
  // Count individual days of January 2024, which starts on a Monday.
  const masks=fn=>weekendCodes.flatMap(([code,bits])=>{
    const days=Array.from({length:31},(_,i)=>i).filter(i=>bits[i%7]==='0');
    const end=fn==='WORKDAY.INTL'?'10':'DATE(2024,1,31)';
    const expected=fn==='WORKDAY.INTL'?monday+days.filter(i=>i!==0)[9]:days.length;
    return [code,'"'+bits+'"'].map(weekend=>[fn+'(DATE(2024,1,1),'+end+','+weekend+')',expected]);
  });
  return [
    ['DATE','DATE(A1,3,0)',2024,leap,2023,d(2023,2,28),
      ['DATE(4,1,1)',d(1904,1,1)],['DATE(99,1,1)',d(1999,1,1)],
      ['DATE(100,1,1)',d(strict&&system==='1900'?100:2000,1,1)],
      ['DATE(1899,1,1)',d(strict&&system==='1900'?1899:3799,1,1)],
      ['DATE(1900,2,29)',old?60:d(1900,3,1)],['DATE(2007,12,32)',d(2008,1,1)],
      ['DATE(2025.8,0.9,1.9)',d(2024,12,1)],['DATE(9999,13,0)',max],
      ['DATE(9999,12,32)',num],['DATE(-1,1,1)',num],['DATE(10000,1,1)',num],['DATE(2024,1)',bad]],
    ['DATEDIF','DATEDIF(DATE(2001,6,1),A1,"D")',d(2002,8,15),440,d(2002,6,1),365,
      ...[['y',1],['M',14],['YM',2],['MD',14],['YD',75]].map(([u,v])=>['DATEDIF(DATE(2001,6,1),DATE(2002,8,15),"'+u+'")',v]),
      ['DATEDIF(DATE(2020,2,29),DATE(2024,2,28),"Y")',3],
      ['DATEDIF(DATE(2024,1,31),DATE(2024,2,29),"M")',0],
      ['DATEDIF(2,2,"D")',num],['DATEDIF(2,1,"D")',num],['DATEDIF(2,4,"W")',num],
      ['DATEDIF(1,4)',bad],['DATEDIF(1,'+(max+1)+',"D")',num]],
    ['DATEVALUE','DATEVALUE(A1)','2024-02-29 23:45',leap,'1-Feb',d(2024,2,1),
      ['DATEVALUE("09:00")',0],['DATEVALUE("31-Dec-29")',d(2029,12,31)],['DATEVALUE("31-Dec-30")',d(1930,12,31)],
      ['DATEVALUE("Feb 1, 2024")',d(2024,2,1)],['DATEVALUE("2023-02-29")',bad],['DATEVALUE("2024-13-01")',bad],
      ['DATEVALUE("1900-02-29")',old?60:bad],['DATEVALUE(2)',bad],['DATEVALUE()',bad]],
    ['DAY','DAY(A1)',leap,29,leap+1,1,
      ['DAY(60)',old?29:system==='1904'?1:28],['DAY(0)',old?0:system==='1904'?1:30],
      ['DAY("2006/1/2 10:45 AM")',2],['DAY(DATE(2100,3,0))',28],['DAY('+(max+1)+')',num],['DAY("bad")',bad],['DAY(1,2)',bad]],
    ['DAYS','DAYS(A1,DATE(2024,2,28))',leap+1,2,leap-2,-1,
      ['DAYS(4.75,1.25)',3.5],['DAYS("2024-03-01 19:30","2024-02-29 01:10")',1],
      ['DAYS(DATE(1900,3,1),DATE(1900,2,28))',old?2:1],['DAYS(1,1)',0],
      ['DAYS('+(max+1)+',1)',num],['DAYS("bad",1)',bad],['DAYS(1)',bad]],
    ['DAYS360','DAYS360(A1,DATE(2005,5,31))',d(2002,2,3),1198,d(2002,2,4),1197,
      ['DAYS360(DATE(2005,5,31),DATE(2002,2,3))',-1197],['DAYS360(DATE(2002,2,3),DATE(2005,5,31),FALSE)',1198],
      ['DAYS360(DATE(2002,2,3),DATE(2005,5,31),TRUE)',1197],
      ['DAYS360(DATE(2024,1,31),DATE(2024,3,31))',60],['DAYS360(DATE(2024,2,29),DATE(2024,3,31))',32],
      ['DAYS360(1,1)',0],['DAYS360(1,2,"bad")',bad],['DAYS360(1,'+(max+1)+')',num],['DAYS360(1)',bad]],
    ['EDATE','EDATE(DATE(2024,1,31),A1)',1,leap,-1,d(2023,12,31),
      ['EDATE(DATE(2024,2,29),12)',d(2025,2,28)],['EDATE(DATE(2024,3,31),-1.9)',leap],
      ['EDATE(DATE(2024,2,14)+0.5,0)',d(2024,2,14)],['EDATE(DATE(9999,12,1),1)',num],
      ['EDATE("bad",1)',bad],['EDATE(1,"bad")',bad],['EDATE(1)',bad]],
    ['EOMONTH','EOMONTH(DATE(2024,2,12),A1)',0,leap,-1,d(2024,1,31),
      ['EOMONTH(DATE(2100,1,1),1.8)',d(2100,2,28)],['EOMONTH(DATE(1900,2,1),0)',old?60:d(1900,2,28)],
      ['EOMONTH(DATE(9999,12,1),0)',max],['EOMONTH(DATE(9999,12,1),1)',num],['EOMONTH(1,"bad")',bad],['EOMONTH(1)',bad]],
    ...[['HOUR',13,23,22,0],['MINUTE',14,59,53,30],['SECOND',15,59,12,0]].map(([name,a,b,pm,fractional])=>[
      name,name+'(A1)',leap+midday,a,fraction(23,59,59),b,
      [name+'("10:53:12 pm")',pm],[name+'(0)',0],[name+'(0.02083333333333333)',fractional],
      [name+'('+(min-1)+')',num],[name+'("24:00")',bad],[name+'(1,1)',bad]]),
    ['ISOWEEKNUM','ISOWEEKNUM(A1)',d(2021,1,1),53,d(2021,1,4),1,
      ['ISOWEEKNUM(DATE(2018,12,31))',1],['ISOWEEKNUM(DATE(2006,1,1))',52],['ISOWEEKNUM("no")',bad],
      ['ISOWEEKNUM('+(max+1)+')',num],['ISOWEEKNUM(1,2)',bad]],
    ['MONTH','MONTH(A1)',leap,2,leap+1,3,
      ['MONTH(DATE(2025,0,1))',12],['MONTH("2006/1/2 10:45 AM")',1],['MONTH('+(min-1)+')',num],['MONTH("bad")',bad],['MONTH()',bad]],
    ['NETWORKDAYS','NETWORKDAYS(DATE(2024,1,1),A1,B1:B5)',monday+6,4,monday+7,5,
      ['NETWORKDAYS(DATE(2024,1,7),DATE(2024,1,1))',-5],['NETWORKDAYS(DATE(2024,1,1)+0.9,DATE(2024,1,1))',1],
      ['NETWORKDAYS(DATE(2024,1,6),DATE(2024,1,6))',0],['NETWORKDAYS(DATE(2024,1,1),DATE(2024,1,7),{"2024/1/2","2024/1/2","2024/1/6"})',4],
      ['NETWORKDAYS(1,'+(max+1)+')',num],['NETWORKDAYS("bad",2)',bad],['NETWORKDAYS(2)',bad]],
    ['NETWORKDAYS.INTL','NETWORKDAYS.INTL(DATE(2006,1,1),A1)',d(2006,1,31),22,d(2006,2,1),23,
      ['NETWORKDAYS.INTL(DATE(2006,1,31),DATE(2006,1,1))',-22],
      ...[7,'"0000110"'].map(code=>['NETWORKDAYS.INTL(DATE(2006,1,1),DATE(2006,2,1),'+code+',{"2006/1/2","2006/1/16"})',22]),
      ['NETWORKDAYS.INTL(DATE(2024,1,1),DATE(2024,1,7),,B1:B5)',4],
      ['NETWORKDAYS.INTL(1,7,"1111111")',0],['NETWORKDAYS.INTL(1,7,"0000000")',7],
      ['NETWORKDAYS.INTL(1,7,0)',num],['NETWORKDAYS.INTL(1,7,"000000x")',bad],['NETWORKDAYS.INTL(1)',bad],
      ...masks('NETWORKDAYS.INTL')],
    ['NOW','NOW()+A1',0,leap+midday,1,leap+1+midday,['NOW()',leap+midday],['NOW(1)',bad]],
    ['TIME','TIME(A1,0,0)',12,.5,27,.125,
      ['TIME(0,750,0)',fraction(12,30,0)],['TIME(0,0,2000)',fraction(0,33,20)],['TIME(24,0,0)',0],
      ['TIME(23.9,59.5,59.9)',fraction(23,59,59)],['TIME(32767,32767,32767)',(32767*3661%86400)/86400],
      ['TIME(32768,0,0)',num],['TIME(0,32768,0)',num],['TIME(0,0,32768)',num],
      ['TIME(-1,60,0)',num],['TIME(1,-1,0)',num],['TIME(1,0,-1)',num],['TIME("bad",1,1)',bad],['TIME(1,2)',bad]],
    ['TIMEVALUE','TIMEVALUE(A1)','22:02',fraction(22,2,0),'2024-02-29 12:00:00 AM',0,
      ['TIMEVALUE("12:00 PM")',.5],['TIMEVALUE("10:02:34 ")',fraction(10,2,34)],
      ['TIMEVALUE("9999-12-31 23:59:59.123456")',fraction(23,59,59.123456)],
      ['TIMEVALUE("25:02")',bad],['TIMEVALUE("10:60")',bad],['TIMEVALUE("bad")',bad],['TIMEVALUE()',bad]],
    ['TODAY','TODAY()+A1',0,leap,1,leap+1,['TODAY()',leap],['TODAY(1)',bad]],
    ['WEEKDAY','WEEKDAY(A1)',monday,2,monday+6,1,
      ['WEEKDAY(DATE(2024,1,1),2)',1],['WEEKDAY(DATE(2024,1,1),3)',0],
      ...[1,7,6,5,4,3,2].map((v,i)=>['WEEKDAY(DATE(2024,1,1),'+(i+11)+')',v]),
      ['WEEKDAY(DATE(2024,1,1),21)',num],['WEEKDAY('+(min-1)+')',num],['WEEKDAY(1,"bad")',bad],['WEEKDAY()',bad]],
    ['WEEKNUM','WEEKNUM(DATE(2006,1,1),A1)',1,1,21,52,
      ['WEEKNUM(DATE(2006,2,1))',5],['WEEKNUM(DATE(2006,2,1),2)',6],['WEEKNUM(DATE(2021,1,1),21)',53],
      ...[1,2,2,2,2,2,2].map((v,i)=>['WEEKNUM(DATE(2024,1,7),'+(i+11)+')',v]),
      ['WEEKNUM(1,3)',num],['WEEKNUM('+(max+1)+')',num],['WEEKNUM("bad")',bad],['WEEKNUM()',bad]],
    ['WORKDAY','WORKDAY(DATE(2024,1,1),A1,B1:B5)',1,monday+2,-1,d(2023,12,29),
      ['WORKDAY(DATE(2006,1,1),0)',d(2006,1,1)],['WORKDAY(DATE(2006,1,1),-10)',d(2005,12,19)],
      ['WORKDAY(DATE(2024,1,5),1.8)',monday+7],['WORKDAY(DATE(2024,1,5),1,{"2024/1/6","2024/1/8"})',monday+8],
      ['WORKDAY('+max+',1)',num],['WORKDAY(1,"bad")',bad],['WORKDAY(1)',bad]],
    ['WORKDAY.INTL','WORKDAY.INTL(DATE(2006,1,1),A1,7)',0,d(2006,1,1),10,d(2006,1,15),
      ['WORKDAY.INTL(DATE(2006,1,1),-10)',d(2005,12,19)],
      ['WORKDAY.INTL(DATE(2006,1,1),20,"0000011",{"2006/1/2","2006/1/16"})',d(2006,1,31)],
      ['WORKDAY.INTL(DATE(2024,1,1),1,,B1:B5)',monday+2],['WORKDAY.INTL(1,1,"1111111")',bad],
      ['WORKDAY.INTL(1,1,"0001")',bad],['WORKDAY.INTL(1,1,0)',num],['WORKDAY.INTL('+max+',1)',num],
      ['WORKDAY.INTL(1,1,1,{'+(max+1)+'})',num],['WORKDAY.INTL(1)',bad],...masks('WORKDAY.INTL')],
    ['YEAR','YEAR(A1)',monday-1,2023,monday,2024,
      ['YEAR("2006/1/2 10:45 AM")',2006],['YEAR('+min+')',old?1900:1],['YEAR('+max+')',9999],
      ['YEAR('+(min-1)+')',num],['YEAR("bad")',bad],['YEAR()',bad]],
    ['YEARFRAC','YEARFRAC(DATE(2024,1,1),A1,1)',d(2024,7,1),182/366,d(2024,3,1),60/366,
      ['YEARFRAC(DATE(2006,3,26),DATE(2006,1,1))',85/360],
      ...[.5,181/365,181/360,181/365,.5].map((v,i)=>['YEARFRAC(DATE(2006,1,1),DATE(2006,7,1),'+i+')',v]),
      ['YEARFRAC(DATE(2004,3,1),DATE(2006,3,1),1)',730/(365+1/3)],
      ['YEARFRAC(DATE(2024,2,29),DATE(2024,3,31),0)',31/360],
      ['YEARFRAC(DATE(2024,2,29),DATE(2024,3,31),4)',30/360],
      ['YEARFRAC(1,1)',0],['YEARFRAC(1,5,5)',num],['YEARFRAC(1,5,-1)',num],['YEARFRAC(1,5,"bad")',bad],['YEARFRAC(1)',bad]],
  ];
}

function create(system,strict) {
  const s=blank(file,options);
  if(strict)s.apply({kind:'document.setConformance',conformance:'strict'});
  if(system==='1904')s.apply({kind:'workbook.setProperties',dateSystem:system,commandVersion:1,argumentProfile:'dateSystem=1904'});
  return s;
}
function checkPrecedent(s){
  const precedents=project(s,'precedents','D1').items;
  assert.ok(precedents.some(p=>p.sheetId===sheet&&p.left===1&&p.top===1&&p.right===1&&p.bottom===1));
  assert.ok(project(s,'dependents','A1').items.some(p=>p.sheetId===sheet&&p.cell==='D1'&&p.direct));
}
for(const strict of [false,true])for(const system of ['1900','1904']){
  const label=(strict?'Strict':'Transitional')+' '+system;
  const cases=rows(system,strict);
  assert.equal(new Set(cases.map(([name])=>name)).size,25);
  for(const [name,expr,initial,first,edited,second,...edges] of cases)test(label+' '+name,()=>{
    const s=create(system,strict);
    const start=serial(system,strict)(2024,1,1);
    const input=[expr,...edges.map(([f])=>f)];
    const formulas=input.map((f,i)=>['D'+(i+1),spell(f)]);
    const record={name,system,strict,formulas,edges:edges.map(([,v])=>v),states:[]};
    try{
      batch(s,set('A1',initial),range('B1',[[start+1],[start+1],[start+5],[null],[start+12]]),
        ...input.map((f,i)=>formula('D'+(i+1),f)));
      checkPrecedent(s);
      for(const [index,[a,expected]] of [[initial,first],[edited,second],[initial,first]].entries()){
        if(index)s.apply(set('A1',a));
        const checks=formulas.map(([address,text],i)=>[address,text,i?edges[i-1][1]:expected]);
        const {values,outputs}=round(s,file,options,checks,t=>{
          assert.equal(t.ast().workbook.properties.dateSystem,system);
          assert.equal(t.ast().workbook.conformance,strict?'strict':'transitional');
          for(const [cell,text,target] of checks){
            const result=read(t,cell);
            if(t!==s)assert.equal(result.resultSource,'part-cache',cell+' '+text);
            if(typeof target==='number'){
              if(Number.isInteger(target))assert.equal(result.value,target,text);
              else assert.ok(Math.abs(result.value-target)<=4*Number.EPSILON*Math.max(1,Math.abs(target)),text);
            }
          }
        });
        record.states.push({a,expected,values,outputs});
      }
      report.cases.push(record);
    }finally{s.close()}
  });
}

// A later clock must not change an imported file's values during an agent read.
// Explicit calculation refreshes both volatile functions and an omitted year.
for(const strict of [false,true])for(const system of ['1900','1904'])test('cached wall time and recalculation '+system+' strict='+strict,()=>{
  const s=create(system,strict),d=serial(system,strict);
  const expressions=['NOW()','TODAY()','DATEVALUE("1-Feb")','NOW()+A1','TODAY()+A1'];
  const initial=d(2024,2,29);
  const tomorrow=d(2025,1,1);
  const expected=[initial+midday,initial,d(2024,2,1),initial+midday+1,initial+1];
  const later=[tomorrow+.25,tomorrow,d(2025,2,1),tomorrow+1.25,tomorrow+1];
  const addresses=expressions.map((_,i)=>'D'+(i+1));
  const values=t=>addresses.map(address=>read(t,address).value);
  const updated={...options,clock:{now:()=>new Date(2025,0,1,6)}};
  try{
    batch(s,set('A1',1),...expressions.map((f,i)=>formula(addresses[i],f)));
    recalc(s);
    for(const mode of ['incremental','full']){
      const {bytes}=s.compile({mode});
      const t=open(file,bytes,updated);
      try{
        const cached=values(t);
        assert.deepEqual(cached,expected);
        assert.deepEqual(values(t),expected);
        for(const address of addresses)assert.equal(read(t,address).resultSource,'part-cache');
        recalc(t);
        assert.deepEqual(values(t),later);
        t.apply({kind:'workbook.setCalculation',mode:'manual'});
        t.apply(set('A1',4));
        assert.deepEqual(values(t),later);
        recalc(t);
        const after=values(t);
        assert.deepEqual(after,[...later.slice(0,3),tomorrow+4.25,tomorrow+4]);
        const next=t.compile({mode});
        const final=open(file,next.bytes,updated);
        try{
          assert.deepEqual(values(final),after);
          report.clocks.push({system,strict,mode,expressions,cached,afterClockChange:later,afterManualRecalc:after,sha256:sha(next.bytes)});
        }finally{final.close()}
      }finally{t.close()}
    }
  }finally{s.close()}
});

// Do not respell already authored formulas while editing a precedent or compiling a compatibility copy.
for(const legacy of [false,true])test('calendar extension spellings legacy='+legacy,()=>{
  const formulas=['DAYS(A1,1)','ISOWEEKNUM(A1)','NETWORKDAYS.INTL(A1,A1)','WORKDAY.INTL(A1,1)'];
  const s=blank(file,options);
  let bytes;
  try{
    batch(s,set('A1',45292),...formulas.map((f,i)=>formula('D'+(i+1),f)),formula('E1','"DAYS(1,2)"'));
    recalc(s);
    bytes=s.compile({mode:'full'}).bytes;
    if(legacy){
      const parts=unzipSync(bytes);
      parts[part]=strToU8(strFromU8(parts[part]).replaceAll('_xlfn.','')
        .replaceAll('NETWORKDAYS.INTL(','_xlfn.NETWORKDAYS.INTL(').replaceAll('WORKDAY.INTL(','_xlfn.WORKDAY.INTL('));
      bytes=zipSync(parts,{mtime:new Date(2026,11,16)});
    }
  }finally{s.close()}
  const t=open(file,bytes,options);
  try{
    const texts=formulas.map((f,i)=>legacy?(i<2?f:'_xlfn.'+f):spell(f));
    const check=(a,w)=>texts.map((text,i)=>['D'+(i+1),text,[a-1,w,1,a+1][i]]);
    const original=round(t,file,options,check(45292,1));
    t.apply(set('A1',45299));
    const edited=round(t,file,options,check(45299,2));
    const compatibility=[];
    for(const mode of ['incremental','full']){
      const exported=t.compile({mode,target:'compatible-copy',acceptFormulaTextChange:true});
      const copy=open(file,exported.bytes,options);
      try{
        recalc(copy);
        const values=check(45299,2).map(([cell,,expected])=>{
          const c=read(copy,cell);
          assert.equal(c.value,expected);
          return {text:c.formula.text,value:c.value};
        });
        assert.equal(read(copy,'E1').formula.text,'"DAYS(1,2)"');
        compatibility.push({mode,values,sha256:sha(exported.bytes)});
      }finally{copy.close()}
    }
    const after=round(t,file,options,check(45299,2));
    assert.deepEqual(after.values,edited.values);
    report.copies.push({legacy,source:sha(bytes),original,edited,compatibility});
  }finally{t.close()}
});
after(()=>{if(output)writeFileSync(output,JSON.stringify(report,null,2)+'\n')});
