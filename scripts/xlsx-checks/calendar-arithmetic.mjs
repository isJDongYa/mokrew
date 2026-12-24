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
// Reproducible civil-date, storage, cancellation and residual checks. Each TZ
// lives only in a new test process. No system clock or zone changes are needed.
import {test} from 'node:test';
import assert from 'node:assert/strict';
import {spawnSync} from 'node:child_process';
import {fileURLToPath} from 'node:url';
import {unzipSync,zipSync,strFromU8,strToU8} from 'fflate';
import {createXlsxDocumentSession as open,createEmptyXlsxDocumentSession as blank}
  from '../xlsx-session.mjs';
import { installed } from '../document-check.mjs';
const {parseXlsxNumberLiteral,serializeXlsxNumberLiteral} = await installed('document/dist/xlsx/formula-language.js');
const id='workbook:sheet:1',sheet='xl/worksheets/sheet1.xml';
const get=(s,cell)=>s.readWorkbookView({view:'xlsx-agent-ast',selector:{scope:'cell',sheetId:id,cell}}).xlsx.cell;
const v=(s,cell)=>get(s,cell).value;
const put=(cell,value)=>({kind:'sheet.setCell',sheet:id,cell,value});
const formula=(cell,text)=>({...put(cell,null),formula:{kind:'normal',text}});
const typed=(cell,content)=>({kind:'sheet.setTypedCell',sheetId:id,cell,content});
const style=(range,numberFormat)=>({kind:'sheet.setRangeStyle',sheetId:id,range,style:{numberFormat}});
const date=iso=>({kind:'date',iso});
const change=dateSystem=>({kind:'workbook.setProperties',dateSystem,commandVersion:1,argumentProfile:'dateSystem='+dateSystem});
const batch=(book,...commands)=>book.apply({kind:'document.batch',commands});
const recalc=book=>book.apply({kind:'workbook.recalculate'});
const near=(a,b,eps,caption)=>assert.ok(typeof a==='number'&&Math.abs(a-b)<=eps,caption+' '+a+' expected '+b);
const options={preview:true,clock:{now:()=>new Date('2024-03-10T07:59:59.125Z')}};
function round(book,check){
  check(book);
  for(const mode of ['incremental','full']){
    const compiled=book.compile({mode});
    assert.deepEqual(compiled.report.unplanned,[]);
    const copy=open('reopened.xlsx',compiled.bytes,options);
    try{
      check(copy,compiled.bytes);
      recalc(copy);
      check(copy);
      assert.equal(copy.ast().workbook.sheets.length,book.ast().workbook.sheets.length);
    }finally{copy.close()}
  }
}
function make(strict=false,system='1900'){
  const b=blank('civil.xlsx',options);
  if(strict)b.apply({kind:'document.setConformance',conformance:'strict'});
  if(system==='1904')b.apply(change(system));
  return b;
}

// Independent oracle: ECMAScript UTC calendar (including setUTCFullYear
// rather than Date.UTC, which substitutes 19xx for years below 100).
function ordinal(y,m,d) {
  const civil=new Date(0);
  civil.setUTCFullYear(y,m-1,d);
  return civil.valueOf()/86400000;
}
function day(y,m,d,system,strict){
  const point=ordinal(y,m,d);
  if(system==='1904')return point-ordinal(1904,1,1);
  return point-ordinal(1899,12,30)-Number(!strict&&point<ordinal(1900,3,1));
}
const zones={UTC:[10,7,0], 'Asia/Shanghai':[10,15,-480],
  'America/Los_Angeles':[9,23,480], 'Asia/Kathmandu':[10,13,-345]};
function zoneCheck(zone,strict,system){
  const b=make(strict,system);
  try{
    const [localDay,hour,offset]=zones[zone];
    const minute=zone==='Asia/Kathmandu'?44:59;
    assert.equal(options.clock.now().getTimezoneOffset(),offset);
    const d=(y,m,x)=>day(y,m,x,system,strict);
    const expected=[
      ['DATE(1900,2,28)',d(1900,2,28)],['DATE(1900,3,1)',d(1900,3,1)],
      ['DAYS(DATE(1900,3,1),DATE(1900,2,28))',d(1900,3,1)-d(1900,2,28)],
      ['DATE(1904,1,1)',d(1904,1,1)],['DATE(1904,3,0)',d(1904,2,29)],
      ['DAY(DATE(2000,3,0))',29],['DAY(DATE(2100,3,0))',28],
      ['DATE(2024,2,29)',d(2024,2,29)],['DATE(2024,3,10)-DATE(2024,3,9)',1],
      ['DATE(2024,11,4)-DATE(2024,11,3)',1],['DAYS(DATE(2024,2,28),DATE(2024,3,1))',-2],
      ['DATEDIF(DATE(2024,2,28),DATE(2024,3,1),"d")',2],
      ['DATEDIF(DATE(2024,3,1),DATE(2024,2,28),"d")','#NUM!'],
      ['TIME(24,0,0)',0],['TIME(0,0,-1)','#NUM!'],['TIME(23,59,59)',86399/86400],
      ['NOW()',d(2024,3,localDay)+(hour*3600+minute*60+59.125)/86400],
      ['TODAY()',d(2024,3,localDay)],['A1+0',d(2024,3,10)],
      ['A2+0',d(2024,3,9)+23/24],['A3+0',d(2024,3,10)+0.5],
      ['A4*24',-30.5],['HOUR(A5)',0],['DAY(A5)',1],
      ['DAY(60)',system==='1904'?1:strict?28:29],
      ['DATE(9999,12,31)',d(9999,12,31)],['DATE(9999,12,32)','#NUM!'],
    ];
    if(strict || system==='1904') {
      const start=d(1,1,1);
      expected.push(['A6+0',start],['YEAR(A6)',1],['YEAR(A6-1)','#NUM!'],
        ['HOUR(-1.25)',18],['DAY(-1.25)',system==='1904'?30:28],
        ['TIMEVALUE("1898-01-02 18:00")',0.75]);
    }
    batch(b,style('A4','[h]:mm:ss'),style('A5','yyyy-mm-dd hh:mm:ss.000'),
      style('C1','yyyy-mm-dd'),put('C1',60),
      typed('A1',date('2024-03-10T00:00:00')),typed('A2',date('2024-03-10T01:00:00+02:00')),
      typed('A3',date('2024-03-10T12:00:00Z')),
      typed('A4',{kind:'duration',value:{negative:true,days:1,hours:6,minutes:30}}),
      typed('A5',date('2024-03-01T00:00:00')),
      ...(strict||system==='1904'?[style('A6','yyyy-mm-dd dddd'),typed('A6',date('0001-01-01'))]:[]),
      ...expected.map(([text],i)=>formula('B'+(i+1),text)));
    round(b,(book,bytes)=>{
      assert.equal(book.ast().workbook.properties.dateSystem,system);
      if (strict||system==='1904')assert.equal(get(book,'A6').formattedValue,'0001-01-01 Monday');
      const day60=system==='1904'?'1904-03-01':strict?'1900-02-28':'1900-02-29';
      assert.equal(get(book,'C1').formattedValue,day60);
      const grid=book.ast().preview.workbook.sheets[0].rows.flatMap(r=>r.cells);
      assert.equal(grid.find(c=>c.ref==='C1').value,day60);
      assert.equal(get(book,'A4').formattedValue,'-30:30:00');
      assert.equal(get(book,'A5').formattedValue,'2024-03-01 00:00:00.000');
      for(const [i,[text,want]] of expected.entries()){
        const actual=v(book,'B'+(i+1));
        if (typeof want==='number') near(actual,want,1e-11,zone+' '+strict+' '+system+' '+text);
        else assert.equal(actual,want,text);
      }
      if(bytes){
        const xml=strFromU8(unzipSync(bytes)[sheet]);
        assert.equal(xml.includes(' t="d"'),strict);
        assert.ok(!xml.includes('Infinity')&&!xml.includes('NaN'));
      }
    });
    return {strict,system,formulas:expected.length,today:v(b,'B18'),now:v(b,'B17'),elapsed:get(b,'A4').formattedValue};
  }finally{b.close()}
}
if(process.argv[2]==='--zone'){
  const observations=[];
  for(const strict of [false,true])for(const system of ['1900','1904'])observations.push(zoneCheck(process.env.TZ,strict,system));
  console.log(JSON.stringify(observations));
  process.exit(0);
}

for(const zone of Object.keys(zones))test('C-064 two profiles × two date systems in '+zone,t=>{
  const env={...process.env,TZ:zone};
  delete env.NODE_TEST_CONTEXT;
  const run=spawnSync(process.execPath,[fileURLToPath(import.meta.url),'--zone'],{env,encoding:'utf8'});
  assert.equal(run.status,0,run.stderr);
  assert.equal(JSON.parse(run.stdout).length,4);
  t.diagnostic(zone+' '+run.stdout.trim());
});

test('C-064 date system changes invalidate caches, support undo, manual mode and strict conversion',()=>{
  const b=make();
  try{
    batch(b,formula('A1','DATE(2024,2,29)'),formula('A2','DATE(1900,2,28)'),formula('A3','DAY(60)'),formula('A4','A1+1'));
    const check=(book,system,strict)=>{
      assert.equal(book.ast().workbook.properties.dateSystem,system);
      const leap=day(2024,2,29,system,strict);
      assert.deepEqual(['A1','A2','A3','A4'].map(cell=>v(book,cell)),[leap,day(1900,2,28,system,strict),
        system==='1904'?1:strict?28:29,leap+1]);
    };
    check(b,'1900',false);
    b.apply(change('1904'));round(b,book=>check(book,'1904',false));
    assert.ok(b.undo());check(b,'1900',false);
    assert.ok(b.redo());check(b,'1904',false);
    b.apply(change('1900'));check(b,'1900',false);
    b.apply({kind:'document.setConformance',conformance:'strict'});
    round(b,book=>check(book,'1900',true));
    const before=b.state();
    for(const iso of ['0000-12-31','10000-01-01','1900-02-29','2024-03-10T24:00:00','2024-03-10T23:59:60']){
      assert.throws(()=>b.apply(typed('C1',date(iso))),/ISO 8601/u);
      assert.deepEqual(b.state(),before);
    }
    for(const patch of [{dateSystem:'2000'},{dateSystem:1904},{argumentProfile:'dateSystem=1900'}]){
      assert.throws(()=>b.apply({...change('1904'),...patch}),{code:'XLSX_INVALID_ARGUMENT'});
      assert.deepEqual(b.state(),before);
    }
    b.apply({kind:'workbook.setCalculation',mode:'manual'});
    b.apply(change('1904'));
    assert.equal(v(b,'A1'),45351);
    recalc(b);
    check(b,'1904',true);
  }finally{b.close()}
});

test('C-064 independent exact midpoint decimal construction across exponents and subnormals',t=>{
  let cases=0;
  // Construct each midpoint as (2m+1)*2^(p-1). Multiplication by 5^n
  // gives a terminating decimal expression even for the subnormal boundary.
  for(const p of [-1074,-1022,-257,-54,-52,-1,0,1,31,112,971]){
    const mantissas=[2n**52n,2n**52n+1n,2n**52n+5n,2n**53n-2n];
    if(p===-1074)mantissas.push(0n,1n,2n**52n-1n);
    if(p!==971)mantissas.push(2n**53n-1n);
    for(const m of mantissas){
      const places=Math.max(0,1-p);
      const integer=(2n*m+1n)*5n**BigInt(places)*2n**BigInt(Math.max(0,p-1));
      for(const sign of [1,-1])for(const delta of [-1n,0n,1n]){
        const source=(sign<0?'-':'')+(10n*integer+delta)+'e-'+(places+1);
        const expected=sign*Number(m+BigInt(delta>0n))*2**p;
        assert.equal(parseXlsxNumberLiteral(source),expected,'mantissa '+m+' exponent '+p+' offset '+delta);
        cases++;
      }
    }
  }
  for(const spelling of ['0x10','0b11','0o12','NaN','1e','-','+','.','']) assert.ok(Number.isNaN(parseXlsxNumberLiteral(spelling)));
  for(const value of [Number.MAX_VALUE,Number.MAX_SAFE_INTEGER,1e23,2**53+4,1.2345678901234568e18,Number.MIN_VALUE])
    assert.equal(parseXlsxNumberLiteral(serializeXlsxNumberLiteral(value)),value);
  t.diagnostic('exact rational neighbors '+cases);
});

test('C-064 formula and cell lexicals, out-of-range literals, cancellation and finite caches',()=>{
  const seed=make();
  const vectors=[
    ['4503599627370497.5',4503599627370497],['-4503599627370497.5',-4503599627370497],
    ['9007199254740991',9007199254740991],['9007199254740993',9007199254740992],
    ['9007199254740995',9007199254740994],['-9007199254740995',-9007199254740994],
    ['9007199254740995.1',9007199254740996],['5E-324',Number.MIN_VALUE],
    ['1.7976931348623157E308',Number.MAX_VALUE],['1.7976931348623158E308','#NUM!'],['1E309','#NUM!'],
  ];
  let input;
  try{
    batch(seed,...vectors.map((_,i)=>put('A'+(i+1),9001+i)));
    const parts=unzipSync(seed.save());
    let xml=strFromU8(parts[sheet]);
    for(const [i,[text]] of vectors.entries())xml=xml.replace('<v>'+(9001+i)+'</v>','<v>'+text+'</v>');
    parts[sheet]=strToU8(xml);
    input=Buffer.from(zipSync(parts));
  }finally{seed.close()}
  const b=open('lexical.xlsx',input,options);
  try{
    assert.deepEqual(b.save(),input);
    const extra=[['SUM(1E16,1,-1E16)',1],['1E16+1-1E16',0],['1-1E-16',1-2**-53],
      ['0.3-0.2-0.1',-(2**-55)],['(1+2^-52)-1',2**-52],['ROUND(0.3-0.2-0.1,12)',0]];
    batch(b,...vectors.flatMap(([text],i)=>[formula('B'+(i+1),text),formula('C'+(i+1),'A'+(i+1)+'+0')]),
      ...extra.map(([text],i)=>formula('D'+(i+1),text)));
    round(b,(book,bytes)=>{
      for(const [i,[text,want]] of vectors.entries())for(const c of ['A','B','C'])
        assert.equal(v(book,c+(i+1)),want,c+' '+text);
      for(const [i,[text,want]] of extra.entries())assert.equal(v(book,'D'+(i+1)),want,text);
      if(bytes){
        const xml=strFromU8(unzipSync(bytes)[sheet]);
        assert.doesNotMatch(xml,/<v>[-+]?(Infinity|NaN)<\/v>/u);
        assert.ok(xml.includes('<f>1E309</f><v>#NUM!</v>'));
        assert.ok(xml.includes('<f>4503599627370497.5</f><v>4503599627370497</v>'));
      }
    });
  }finally{b.close()}
});

test('C-064 RATE, IRR and XIRR checked by cash flow substitution in both calendars',t=>{
  for(const system of ['1900','1904']){
    const b=make(false,system);
    try{
      const amounts=[-1200,350,500,625];
      const dates=[[2019,2,1],[2019,8,1],[2020,3,1],[2021,5,1]];
      batch(b,...amounts.map((n,i)=>put('A'+(i+1),n)),
        ...dates.map((d,i)=>formula('B'+(i+1),'DATE('+d.join(',')+')')),
        formula('C1','RATE(12,-100,1100)'),formula('C2','IRR(A1:A4)'),formula('C3','XIRR(A1:A4,B1:B4)'),
        formula('C4','RATE(12,-100,1200)'),formula('C5','RATE(2,1,1)'),formula('C6','IRR({1;2;3})'));
      const residual=(r,flow,years)=>{
        assert.ok(Number.isFinite(r) && r>-1,'invalid rate '+r);
        const discounted=flow.map((x,i)=>x/(1+r)**years[i]);
        return Math.abs(discounted.reduce((s,x)=>s+x,0))/discounted.reduce((s,x)=>s+Math.abs(x),0);
      };
      let errors;
      round(b,book=>{
        const actual=['C1','C2','C3'].map(cell=>v(book,cell));
        errors=[residual(actual[0],[1100,...Array(12).fill(-100)],Array.from({length:13},(_,i)=>i)),
          residual(actual[1],amounts,[0,1,2,3]),
          residual(actual[2],amounts,dates.map(d=>(ordinal(...d)-ordinal(...dates[0]))/365))];
        for(const err of errors) assert.ok(err<1e-10,'relative cash-flow residual '+err);
        assert.deepEqual(['C4','C5','C6'].map(cell=>v(book,cell)),[0,'#NUM!','#NUM!']);
      });
      t.diagnostic('relative residual '+system+' '+JSON.stringify(errors));
    }finally{b.close()}
  }
});
