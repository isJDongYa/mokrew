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
import { installed } from './document-check.mjs';
import assert from 'node:assert/strict';
import {readFileSync,writeFileSync} from 'node:fs';
import {test} from 'node:test';
import {unzipSync,zipSync} from 'fflate';
const { createXlsxDocumentSession: open,createEmptyXlsxDocumentSession: blank } = await installed('growth.document.xlsx/dist/engine/xlsxRuntime/session.js');
const { xlsxFunctionInventory } = await installed('growth.document.xlsx/dist/engine/xlsxRuntime/spreadsheet/functionInventory.js');
const { functions } = await installed('growth.document.xlsx/dist/ui/sheet-function-catalog.js');
const { parseOoxmlXml,findOoxmlElements,firstOoxmlElement,getOoxmlAttribute } = await installed('document/dist/opc/ooxml/xmlAst.js');
import {xlsxFutureFunctionCases} from './xlsx-future-function-cases.mjs';

const sheet='workbook:sheet:1', second='workbook:sheet:2';
const name='formula-check.xlsx';
const options={preview:false,formulaEnvironment:{locale:'zh-CN',documentPath:name}};
const set=(cell,value,sheetId=sheet)=>({kind:'sheet.setCell',sheet:sheetId,cell,value});
const formula=(cell,text,shape={},sheetId=sheet)=>({...set(cell,null,sheetId),formula:{kind:'normal',text,...shape}});
// A typed cell provides a storage mode. A fresh grid entry supplies
// text and lets the editor infer whether evaluation needs an array.
const storedScalar=(cell,text)=>({kind:'sheet.setTypedCell',sheetId:sheet,cell,content:{kind:'blank'},formula:{kind:'normal',text}});
const batch=(s,...commands)=>s.apply({kind:'document.batch',commands});
const read=(s,cell,sheetId=sheet)=>s.readWorkbookView({view:'xlsx-agent-ast',selector:{scope:'cell',sheetId,cell}}).xlsx.cell;
const values=(s,refs,sheetId=sheet)=>refs.split(' ').map(addr=>read(s,addr,sheetId)?.value??null);
const recalc=s=>s.apply({kind:'workbook.recalculate'});
function roundTrip(s,verify) {
  verify(s);
  for (const mode of ['incremental','full']) {
    const bytes=s.compile({mode}).bytes;
    const reopened=open(name,bytes,options);
    try {
      verify(reopened,bytes);
      recalc(reopened);
      verify(reopened);
    } finally {reopened.close();}
  }
}
function savedFormulas(bytes) {
  const ns='http://schemas.openxmlformats.org/spreadsheetml/2006/main';
  const xml=parseOoxmlXml(Buffer.from(unzipSync(bytes)['xl/worksheets/sheet1.xml']).toString());
  return new Map(findOoxmlElements(xml,ns,'c').map(c=>[getOoxmlAttribute(c,'','r'),
    firstOoxmlElement(c,ns,'f')?.children.map(n=>n.value).join('')]));
}

// ECMA-376 Part 1 §18.17.7.1–356, in clause order. Only spelling is tested
// here. Deliberately isolate the calls from argument and provider evaluation.
const standardNames=`
ABS ACCRINT ACCRINTM ACOS ACOSH ADDRESS AMORDEGRC AMORLINC AND AREAS ASC ASIN ASINH ATAN ATAN2 ATANH
AVEDEV AVERAGE AVERAGEA AVERAGEIF AVERAGEIFS BAHTTEXT BESSELI BESSELJ BESSELK BESSELY BETADIST BETAINV
BIN2DEC BIN2HEX BIN2OCT BINOMDIST CEILING CELL CHAR CHIDIST CHIINV CHITEST CHOOSE CLEAN CODE COLUMN
COLUMNS COMBIN COMPLEX CONCATENATE CONFIDENCE CONVERT CORREL COS COSH COUNT COUNTA COUNTBLANK COUNTIF
COUNTIFS COUPDAYBS COUPDAYS COUPDAYSNC COUPNCD COUPNUM COUPPCD COVAR CRITBINOM CUBEKPIMEMBER CUBEMEMBER
CUBEMEMBERPROPERTY CUBERANKEDMEMBER CUBESET CUBESETCOUNT CUBEVALUE CUMIPMT CUMPRINC DATE DATEDIF
DATEVALUE DAVERAGE DAY DAYS360 DB DCOUNT DCOUNTA DDB DEC2BIN DEC2HEX DEC2OCT DEGREES DELTA DEVSQ DGET
DISC DMAX DMIN DOLLAR DOLLARDE DOLLARFR DPRODUCT DSTDEV DSTDEVP DSUM DURATION DVAR DVARP ECMA.CEILING
EDATE EFFECT EOMONTH ERF ERFC ERROR.TYPE EVEN EXACT EXP EXPONDIST FACT FACTDOUBLE FALSE FDIST FIND FINDB
FINV FISHER FISHERINV FIXED FLOOR FORECAST FREQUENCY FTEST FV FVSCHEDULE GAMMADIST GAMMAINV GAMMALN GCD
GEOMEAN GESTEP GETPIVOTDATA GROWTH HARMEAN HEX2BIN HEX2DEC HEX2OCT HLOOKUP HOUR HYPERLINK HYPGEOMDIST IF
IFERROR IMABS IMAGINARY IMARGUMENT IMCONJUGATE IMCOS IMDIV IMEXP IMLN IMLOG10 IMLOG2 IMPOWER IMPRODUCT
IMREAL IMSIN IMSQRT IMSUB IMSUM INDEX INDIRECT INFO INT INTERCEPT INTRATE IPMT IRR ISBLANK ISERR ISERROR
ISEVEN ISLOGICAL ISNA ISNONTEXT ISNUMBER ISO.CEILING ISODD ISPMT ISREF ISTEXT JIS KURT LARGE LCM LEFT
LEFTB LEN LENB LINEST LN LOG LOG10 LOGEST LOGINV LOGNORMDIST LOOKUP LOWER MATCH MAX MAXA MDETERM
MDURATION MEDIAN MID MIDB MIN MINA MINUTE MINVERSE MIRR MMULT MOD MODE MONTH MROUND MULTINOMIAL N NA
NEGBINOMDIST NETWORKDAYS NETWORKDAYS.INTL NOMINAL NORMDIST NORMINV NORMSDIST NORMSINV NOT NOW NPER NPV
OCT2BIN OCT2DEC OCT2HEX ODD ODDFPRICE ODDFYIELD ODDLPRICE ODDLYIELD OFFSET OR PEARSON PERCENTILE
PERCENTRANK PERMUT PHONETIC PI PMT POISSON POWER PPMT PRICE PRICEDISC PRICEMAT PROB PRODUCT PROPER PV
QUARTILE QUOTIENT RADIANS RAND RANDBETWEEN RANK RATE RECEIVED REPLACE REPLACEB REPT RIGHT RIGHTB ROMAN
ROUND ROUNDDOWN ROUNDUP ROW ROWS RSQ RTD SEARCH SEARCHB SECOND SERIESSUM SIGN SIN SINH SKEW SLN SLOPE
SMALL SQRT SQRTPI STANDARDIZE STDEV STDEVA STDEVP STDEVPA STEYX SUBSTITUTE SUBTOTAL SUM SUMIF SUMIFS
SUMPRODUCT SUMSQ SUMX2MY2 SUMX2PY2 SUMXMY2 SYD T TAN TANH TBILLEQ TBILLPRICE TBILLYIELD TDIST TEXT TIME
TIMEVALUE TINV TODAY TRANSPOSE TREND TRIM TRIMMEAN TRUE TRUNC TTEST TYPE UPPER USDOLLAR VALUE VAR VARA
VARP VARPA VDB VLOOKUP WEEKDAY WEEKNUM WEIBULL WORKDAY WORKDAY.INTL XIRR XNPV YEAR YEARFRAC YIELD
YIELDDISC YIELDMAT ZTEST
`.trim().split(/\s+/u);

test('S-00 locally evaluated standard calls reject too few or too many argument slots',()=>{
  const local=new Map(xlsxFunctionInventory.filter(item=>item.support==='recalculate').map(item=>[item.name,item]));
  const external=standardNames.filter(id=>!local.has(id));
  assert.deepEqual(external,['CUBEKPIMEMBER','CUBEMEMBER','CUBEMEMBERPROPERTY','CUBERANKEDMEMBER','CUBESET','CUBESETCOUNT','CUBEVALUE','RTD']);
  const cases=[];
  for(const id of standardNames){
    const item=local.get(id);
    if(!item)continue;
    const min=item.minimumArguments??1,max=item.maximumArguments;
    for(const count of [min-1,max+1]){
      if(count<0)continue;
      const cell='B'+(cases.length+1);
      cases.push({id,min,max,count,cell,expression:id+'('+Array(count).fill('1').join(',')+')'});
    }
  }
  const s=blank(name,options);
  try{
    batch(s,...cases.map(({cell,expression})=>formula(cell,expression)));recalc(s);
    const before=cases.map(({cell})=>read(s,cell).formula.text);
    roundTrip(s,u=>{
      for(const [i,row] of cases.entries()){
        const value=read(u,row.cell);
        assert.equal(value.value,'#VALUE!',row.expression);
        assert.equal(value.formula.text,before[i]);
      }
    });
    if(process.env.MOKREW_XLSX_ARITY_EVIDENCE)writeFileSync(process.env.MOKREW_XLSX_ARITY_EVIDENCE,JSON.stringify({
      external,probes:cases.map(row=>({...row,observed:read(s,row.cell).value})),
    },null,2)+'\n');
  }finally{s.close()}
});

test('S-00 reference-valued calls propagate calculated errors and keep unavailable caches distinct',()=>{
  const cases=[
    'INDIRECT(#NAME?)','INDIRECT("A1",#NAME?)','INDIRECT(B1)','ROW(INDIRECT(#NAME?))',
    'INDIRECT(IF(TRUE,#NAME?,"A1"))','INDEX(A1:A2,#NAME?)','OFFSET(A1,#NAME?,0)',
    'COLUMN(OFFSET(A1,0,#NAME?))','ROW(CHOOSE(#NAME?,A1,A2))','SUM(A1:INDIRECT(#NAME?))',
    'SUM(INDIRECT(#NAME?):A2)','INDEX(INDIRECT(#NAME?),1)','ROWS(INDIRECT(#NAME?))',
    'INDIRECT(IF(TRUE,#NAME?,UNKNOWNLOCAL()))','INDIRECT(C1)','C1+1','RANDBETWEEN(C1,5)',
  ];
  for(const conformance of ['strict','transitional']){
    const s=blank(name,options);
    try{
      s.apply({kind:'document.setConformance',conformance});
      batch(s,set('A1',21),set('A2',42),formula('B1','#NAME?'),set('B2',false),
        {kind:'sheet.setTypedCell',sheetId:sheet,cell:'C1',content:{kind:'error',code:'#NAME?'}},
        ...cases.map((text,i)=>formula('D'+(i+1),text)),
        formula('E1','ERROR.TYPE(INDIRECT(#NAME?))'),formula('E2','IFERROR(INDIRECT(#NAME?),17)'),
        formula('E3','INDIRECT(IF(B2,UNKNOWNLOCAL(),"A1"))'),formula('E4','SUM(INDIRECT("A1"):A2)'),
        formula('E5','INDIRECT(#DIV/0!,#NAME?)'),formula('E6','INDIRECT(IF(B2,#NAME?,"A2"))'),
        formula('F1','IF(B2,#NAME?,TRANSPOSE({21,42}))',{kind:'array',range:'F1:F2'}));
      recalc(s);
      const check=(doc,changed)=>{
        for(const [i,text] of cases.entries()){
          const c=read(doc,'D'+(i+1));
          assert.equal(c.value,'#NAME?',text);
          assert.equal(c.valueKind,'error',text);
          assert.equal(c.calculationIssue,undefined,text);
        }
        assert.deepEqual(values(doc,'E1 E2 E3 E4 E5 E6'),[5,17,21,63,'#DIV/0!',changed?'#NAME?':42]);
        assert.equal(read(doc,'E3').calculationIssue?.code,changed?'#NAME?':undefined);
        if(changed)assert.equal(read(doc,'E3').calculationIssue?.state,'cached');
        assert.equal(read(doc,'E6').calculationIssue,undefined);
        assert.deepEqual(values(doc,'F1 F2'),changed?['#NAME?','#NAME?']:[21,42]);
      };
      check(s,false);
      s.apply(set('B2',true));check(s,true);
      assert.ok(s.undo());check(s,false);
      assert.ok(s.redo());check(s,true);
      roundTrip(s,doc=>check(doc,true));
    }finally{s.close()}
  }
});

test('S-00 standard error literals through all locally calculated standard functions',()=>{
  const errors=['#NULL!','#DIV/0!','#VALUE!','#REF!','#NAME?','#NUM!','#N/A'];
  const items=xlsxFunctionInventory.filter(item=>item.support==='recalculate'&&standardNames.includes(item.name));
  assert.equal(items.length,348);
  const expected=(id,code)=>{
    // For these four functions a broken reference is distinct from a non-reference operand.
    if(['AREAS','COLUMN','OFFSET','ROW'].includes(id))return code==='#REF!'?code:'#VALUE!';
    if(['FALSE','NA','NOW','RAND','TODAY','TRUE'].includes(id))return '#VALUE!';
    if(id==='ERROR.TYPE')return errors.indexOf(code)+1;
    if(['COUNT','COUNTBLANK'].includes(id))return 0;
    if(['COUNTA','IFERROR'].includes(id))return 1;
    if(id==='TYPE')return 16;
    if(['ISERROR','ISNONTEXT'].includes(id))return true;
    if(['ISBLANK','ISLOGICAL','ISNUMBER','ISREF','ISTEXT'].includes(id))return false;
    if(id==='ISERR')return code!=='#N/A';
    if(id==='ISNA')return code==='#N/A';
    return code;
  };
  const records=[];
  for(const code of errors){
    const s=blank(name,options);
    try{
      const probes=items.map(({name:id,minimumArguments=1},j)=>{
        const text=id+'('+[code,...Array(Math.max(0,minimumArguments-1)).fill('1')].join(',')+')';
        return {id,text,cell:'D'+(j+1),expected:expected(id,code)};
      });
      batch(s,...probes.map(({cell,text})=>formula(cell,text)));recalc(s);
      const initial=probes.map(({cell})=>read(s,cell));
      roundTrip(s,doc=>{
        for(const [j,{cell,text,expected}]of probes.entries()){
          const c=read(doc,cell);
          assert.equal(c.value,expected,text);
          assert.equal(c.formula.text,initial[j].formula.text,text);
          assert.equal(c.calculationIssue,undefined,text);
          if(typeof expected==='string')assert.equal(c.valueKind,'error',text);
        }
      });
      records.push({code,probes:probes.map((q,j)=>({...q,observed:initial[j].value}))});
    }finally{s.close()}
  }
  if(process.env.MOKREW_XLSX_ERROR_EVIDENCE)writeFileSync(process.env.MOKREW_XLSX_ERROR_EVIDENCE,
    JSON.stringify(records,null,2)+'\n');
});

test('S-00 COUNTA counts nonblank values independently of argument positions',()=>{
  const s=blank(name,options);
  try{
    const many=count=>'COUNTA('+Array(count).fill('1').join(',')+')';
    batch(s,{kind:'sheet.setRange',sheet,startCell:'A1',values:Array.from({length:300},(_,i)=>[i])},
      formula('B1','COUNTA(A1:A300)'),formula('B2',many(255)),formula('B3',many(256)),
      formula('B4','COUNTA()'),formula('B5','COUNTA("",1/0,FALSE,A301)'),formula('B6','COUNTA({1,2,3,4,5})'));
    recalc(s);
    const check=(u,first)=>assert.deepEqual(values(u,'B1 B2 B3 B4 B5 B6'),[first,255,'#VALUE!','#VALUE!',3,5]);
    check(s,300);
    s.apply(set('A299',null));check(s,299);
    assert.ok(s.undo());check(s,300);assert.ok(s.redo());check(s,299);
    roundTrip(s,u=>check(u,299));
  }finally{s.close()}
});

test('S-44 authored local declarations preserve scope, source spelling and unedited stored names',async()=>{
  const {qualifyLocalParameters}=await installed('growth.document.xlsx/dist/engine/xlsxRuntime/compatibility/formulaEntry.js');
  const {editableXlsxFormula}=await installed('xlsx-shared/dist/formula-entry.js');
  for(const [entry,stored] of [
    ['LET(Rate,Rate+1,LaMbDa(Rate,Rate+Sheet1!Rate)(rAtE))',
     'LET(_xlpm.Rate,Rate+1,LaMbDa(_xlpm.Rate,_xlpm.Rate+Sheet1!Rate)(_xlpm.rAtE))'],
    ['LET(mult,LAMBDA(X,x*2),Mult(3))','LET(_xlpm.mult,LAMBDA(_xlpm.X,_xlpm.x*2),_xlpm.Mult(3))'],
    ['LET(x,Price[x],"x"&_xlpm.Other&x)','LET(_xlpm.x,Price[x],"x"&_xlpm.Other&_xlpm.x)'],
    ['LAMBDA(foo,"foo"&foo)("_xlpm.foo")','LAMBDA(_xlpm.foo,"foo"&_xlpm.foo)("_xlpm.foo")'],
    ['LAMBDA(LeT,let(x,2,x))','LAMBDA(_xlpm.LeT,_xlpm.let(x,2,x))'],
    ['LET(x,1,LAMBDA(x,x+1)(x)+X)','LET(_xlpm.x,1,LAMBDA(_xlpm.x,_xlpm.x+1)(_xlpm.x)+_xlpm.X)'],
    ['LET(x,SUM(A1:B2),x+SUM(B2:C3))','LET(_xlpm.x,SUM(A1:B2),_xlpm.x+SUM(B2:C3))'],
  ]){
    assert.equal(qualifyLocalParameters(entry),stored);
    assert.equal(qualifyLocalParameters(stored),stored);
    assert.equal(editableXlsxFormula('='+stored),'='+entry);
  }
  assert.equal(qualifyLocalParameters('_XLfn.LaMbDa(Val,vAL+1)'), '_XLfn.LaMbDa(_xlpm.Val,_xlpm.vAL+1)');
  for(const raw of ['_xludf.LET(x,2,x)','_xlfn._xlws.LET(x,2,x)','LET(x,1)','LAMBDA(A1,A1)',
                    'LAMBDA(z,Z,z)','LET(x,2,','"LAMBDA(x,x)"','LAMBDA(xlpm.x,xlpm.x)',
                    'LAMBDA(_xlop.x,_xlop.x)','_xlpm.NotBound','LAMBDA(c,c)']){
    assert.equal(qualifyLocalParameters(raw),raw);
  }
  const s=blank(name,options),text='LET(Rate,2,LAMBDA(x,x*rate)(3))';
  const stored='_xlfn.LET(_xlpm.Rate,2,_xlfn.LAMBDA(_xlpm.x,_xlpm.x*_xlpm.rate)(3))';
  const check=expected=>(b,bytes)=>{
    for(const addr of ['B1','C1']){
      assert.equal(read(b,addr).value,6);
      assert.equal(read(b,addr).formulaForms.bar,'='+text);
      assert.equal(read(b,addr).formula.text,expected);
      if(bytes) assert.equal(savedFormulas(bytes).get(addr),expected);
    }
  };
  try {
    batch(s,formula('B1',text),{kind:'sheet.setTypedCell',sheetId:sheet,cell:'C1',
      content:{kind:'blank'},formula:{kind:'normal',text}});
    roundTrip(s,check(stored));
    for(const prefix of [/_xlpm\./gu,/_xlfn\./gu,/_(?:xlfn|xlpm)\./gu]){
      const parts=unzipSync(s.serialize()),path='xl/worksheets/sheet1.xml';
      parts[path]=Buffer.from(Buffer.from(parts[path]).toString().replace(prefix,''));
      const bytes=Buffer.from(zipSync(parts)),prior=open(name,bytes,options);
      try {
        assert.deepEqual(Buffer.from(prior.serialize()),bytes);
        prior.apply(set('Z1',17));
        prior.apply(formula('B1',text));
        roundTrip(prior,check(stored.replace(prefix,'')));
      } finally {prior.close()}
    }
  } finally {s.close()}
});

test('S-44 standard names, unprefixed and qualified MS-XLSX names, scoped calls and unknowns',()=>{
  assert.equal(new Set(standardNames).size,356);
  assert.equal(xlsxFutureFunctionCases.length,159);
  const cases=standardNames.map(id=>[id,id]);
  for(const [token] of xlsxFutureFunctionCases) {
    const id=token.replace(/^_xlfn\.(?:_xlws\.)?/u,'');
    cases.push([id,token]);
    if(id!==token) cases.push([token,token]);
  }
  assert.equal(cases.length,356+314);
  const pairs=cases.map(([before,after])=>['IF(FALSE,'+before+'(B1),1)','IF(FALSE,'+after+'(B1),1)']);
  pairs.push(
    ['xUnKnOwN(A1,"LET(1)",$B$2)','xUnKnOwN(A1,"LET(1)",$B$2)'],
    ['_xlfn.vENDOR(A1)','_xlfn.vENDOR(A1)'],
    ['IF(FALSE, SORT( FILTER(A1:A3,B1:B3="a") ), "SORT(")',
     'IF(FALSE, _xlfn._xlws.SORT( _xlfn._xlws.FILTER(A1:A3,B1:B3="a") ), "SORT(")'],
    ['LET(UNICODE,LAMBDA(z,z&z),UNICODE("a")) & UNICODE("a")',
     '_xlfn.LET(_xlpm.UNICODE,_xlfn.LAMBDA(_xlpm.z,_xlpm.z&_xlpm.z),_xlpm.UNICODE("a")) & _xlfn.UNICODE("a")'],
    ['IF(FALSE,LAMBDA(UNICODE,UNICODE("a")),unichar(65))','IF(FALSE,_xlfn.LAMBDA(_xlpm.UNICODE,_xlpm.UNICODE("a")),_xlfn.unichar(65))']);
  const s=blank(name,options);
  try {
    batch(s,...pairs.map(([input],i)=>formula('D'+(i+1),input)));
    roundTrip(s,(b,bytes)=>{
      const xml=bytes && savedFormulas(bytes);
      for (const [i,[input,expected]] of pairs.entries()) {
        const addr='D'+(i+1);
        assert.equal(read(b,addr).formula.text,expected,input);
        if(xml) assert.equal(xml.get(addr),expected,input);
      }
    });
    // Simulate authored legacy spelling. Editing a different cell must not rewrite it.
    const parts=unzipSync(s.serialize());
    const path='xl/worksheets/sheet1.xml';
    parts[path]=Buffer.from(Buffer.from(parts[path]).toString().replaceAll('_xlfn.UNICODE(', 'UNICODE('));
    const legacy=zipSync(parts);
    const expected=savedFormulas(legacy);
    const reopened=open(name,legacy,options);
    try {
      reopened.apply(set('Z1',42));
      const after=savedFormulas(reopened.compile({mode:'full'}).bytes);
      for(const [addr,text] of expected) assert.equal(after.get(addr),text,addr);
    } finally {reopened.close();}
  } finally {s.close();}
});

test('C-063 blank, empty, zero, boolean, numeric text, omitted arguments and lazy branches',()=>{
  const s=blank(name,options);
  const cases=[
    ['ISBLANK(A1)',true,false],['ISBLANK(A2)',false,false],['ISNUMBER(A1)',false,true],
    ['ISNUMBER(A5)',false,false],['ISTEXT(A2)',true,true],['ISLOGICAL(A4)',true,true],
    ['COUNT(A1:A5)',1,2],['COUNTA(A1:A5)',4,5],['COUNTBLANK(A1:A5)',2,1],
    ['SUM(A1:A5)',0,7],['AVERAGE(A1:A5)',0,3.5],['PRODUCT(A1,A5)',0,7],
    ['IF(A1>0,A1,99)',99,7],['IF(A1>0,,99)',99,0],['IF(A1>0,A1)',false,7],
    ['IF(A1=0,"safe",1/A1)','safe',1/7],['IFERROR(1/A1,88)',88,1/7],
    ['IFERROR(A1+2,UNKNOWNLOCAL(A4))',2,9],['IF(FALSE,1/0,A1+1)',1,8],
    ['IFNA(IF(A1=0,NA(),A1),77)',77,7],['IFNA(1/0,7)','#DIV/0!','#DIV/0!'],
    ['SUM({1,#N/A,3},A1)','#N/A','#N/A'],['COUNT({1,#DIV/0!,3},A1)',2,3],
    ['IF(A1=0,TRUE,UNKNOWNLOCAL(A4))',true,true],
  ];
  try {
    batch(s,set('A2',''),set('A3',0),set('A4',false),set('A5','123'),
      ...cases.map(([text],i)=>formula('D'+(i+1),text)));
    for(const phase of [1,2]) {
      if(phase===2) s.apply(set('A1',7));
      roundTrip(s,b=>{
        for(const [i,row] of cases.entries()){
          const c=read(b,'D'+(i+1));
          assert.equal(c.value,row[phase],row[0]);
          const unresolved=row[0].includes('TRUE,UNKNOWNLOCAL(') && phase===2;
          // Unsupported calls preserve the last good cache only when selected.
          assert.equal(c.calculationIssue?.code,unresolved?'#NAME?':undefined,row[0]);
          if (unresolved) assert.equal(c.calculationIssue.state,'cached');
          if(typeof row[phase]==='string' && row[phase].startsWith('#')) assert.equal(c.valueKind,'error',row[0]);
        }
      });
    }
  } finally {s.close();}
});

test('JIS/ASC and aliases, regex defaults, invalid input, capture groups, occurrence and ignored case',()=>{
  const catalog={JIS:[1,1],ASC:[1,1],DBCS:[1,1],WIDECHAR:[1,1],REGEXTEST:[2,3],REGEXEXTRACT:[2,4],REGEXREPLACE:[3,5]};
  for(const [id,bounds] of Object.entries(catalog)) for(const list of [functions,xlsxFunctionInventory]) {
    const rows=list.filter(x=>x.name===id);
    assert.equal(rows.length,1,id);
    assert.deepEqual([rows[0].minimumArguments,rows[0].maximumArguments],bounds,id);
    assert.equal(rows[0].support,'recalculate',id);
  }
  const s=blank(name,options);
  const pairs=[
    ...['JIS','DBCS','WIDECHAR'].flatMap(fn=>[
      [fn+'(A1)','Ａガ　１中','Ｂパ　２中'],[fn+'("原文")','原文'],[fn+'(1/0)','#DIV/0!'],[fn+'(A1,A1)','#VALUE!']]),
    ['ASC(A2)','Aｶﾞ 1中','Bﾊﾟ 2中'],['ASC("unchanged")','unchanged'],['ASC(1/0)','#DIV/0!'],['ASC()','#VALUE!'],
    ['REGEXTEST(A3,"^ab")',true,false],['REGEXTEST(A3,"^ab",1)',true,true],
    ['REGEXTEST(A3,"[")','#VALUE!'],['REGEXTEST(A3,"x",2)','#VALUE!'],
    ['REGEXEXTRACT(A3,"[0-9]+")','12','07'],['REGEXEXTRACT(A3,"Z+")','#N/A'],
    ['REGEXEXTRACT(A3,"(")','#VALUE!'],['REGEXEXTRACT(A3,"x",3)','#VALUE!'],
    ['REGEXREPLACE(A3,"[0-9]+","x")','abx-cdx','ABx-cdx'],
    ['REGEXREPLACE(A3,"[0-9]+","x",-1)','ab12-cdx','AB07-cdx'],
    ['REGEXREPLACE(A3,"([a-z]+)([0-9]+)","$2$1",1,1)','12ab-cd34','07AB-cd89'],
    ['REGEXREPLACE(A3,"Z+","x")','ab12-cd34','AB07-cd89'],['REGEXREPLACE(A3,"(","x")','#VALUE!'],
    ['REGEXREPLACE(A3,"[0-9]+","x",-3)','ab12-cd34','AB07-cd89'],
    ['REGEXREPLACE(1/0,"a","b")','#DIV/0!'],
  ];
  try {
    batch(s,set('A1','Aｶﾞ 1中'),set('A2','Ａガ　１中'),set('A3','ab12-cd34'),
      ...pairs.map(([text],i)=>formula('D'+(i+1),text)),
      formula('F1','REGEXEXTRACT(A3,"[0-9]+",1)'),formula('F2','REGEXEXTRACT(A3,"([a-z]+)([0-9]+)",2,1)'));
    for(const updated of [false,true]){
      if(updated) batch(s,set('A1','Bﾊﾟ 2中'),set('A2','Ｂパ　２中'),set('A3','AB07-cd89'));
      roundTrip(s,b=>{
        for(const [i,[text,initial,next=initial]] of pairs.entries()) {
          const expected=updated?next:initial;
          const c=read(b,'D'+(i+1));
          assert.equal(c.value,expected,text);
          assert.equal(c.valueKind,typeof expected==='boolean'?'boolean':expected.startsWith('#')?'error':'formulaString',text);
        }
        assert.deepEqual(values(b,'F1 G1 H1 F2 G2 H2'),updated?['07','89',null,'AB','07',null]:['12','34',null,'ab','12',null]);
      });
    }
  } finally {s.close();}
});

test('C-066 spill blockers, release, shape shrink, element errors, cross-sheet consumers and replay',()=>{
  const s=blank(name,options);
  try {
    s.apply({kind:'workbook.addSheet',name:'Consumer'});
    batch(s,set('A1',3),set('A2',2),set('F2',91),
      formula('E1','SEQUENCE(A1,A2)'),formula('A1','SUM(Sheet1!E1#)',{},second),
      formula('H1','TRANSPOSE({1,#N/A;3,4})',{kind:'dynamicArray',range:'H1:I2'}));
    const check=(b,vals,total,range,blocked)=>{
      const anchor=read(b,'E1');
      assert.equal(anchor.formula.kind,'dynamicArray');
      assert.equal(anchor.formula.range,range);
      assert.deepEqual(values(b,'E1 F1 E2 F2 E3 F3'),vals);
      assert.deepEqual(values(b,'H1 I1 H2 I2'),[1,3,'#N/A',4]);
      assert.equal(read(b,'H2').valueKind,'error');
      assert.equal(read(b,'A1',second).value,total);
      const spill=b.readWorkbookView({view:'formulaAudit',sheet,cell:'E1'}).spill;
      assert.equal(spill.proposed.blocked,blocked);
      assert.equal(spill.cachedBlocked,blocked);
      assert.deepEqual(spill.proposed.blocker,blocked?{kind:'occupied-cell',cell:'F2'}:undefined);
    };
    roundTrip(s,b=>check(b,['#SPILL!',null,null,91,null,null],'#REF!','E1',true));
    s.apply(set('F2',null));
    roundTrip(s,b=>{
      check(b,[1,2,3,4,5,6],21,'E1:F3',false);
      assert.equal(read(b,'F3').formulaMembership.masterCell,'E1');
    });
    assert.throws(()=>s.apply(set('F3',42)),/spill|数组|溢出/u);
    s.apply(set('A1',1));
    roundTrip(s,b=>check(b,[1,2,null,null,null,null],3,'E1:F1',false));
    s.apply(set('A2',1));
    roundTrip(s,b=>check(b,[1,null,null,null,null,null],1,'E1',false));
    s.apply(set('F3',42));
    assert.equal(read(s,'F3').value,42);
  } finally {s.close();}
});

test('TRANSPOSE explicit array modes preserve the whole rectangle through predecessor edits',()=>{
  for(const kind of ['array','dynamicArray']){
    const s=blank(name,options);
    try {
      batch(s,{kind:'sheet.setRange',sheet,startCell:'A1',values:[[1,2],[3,4],[5,6]]},
        formula('D1','TRANSPOSE(A1:B3)',{kind,range:'D1:F2'}),
        formula('D4','TRANSPOSE({1,#N/A;3,4})',{kind,range:'D4:E5'}));
      for(const changed of [false,true]){
        if(changed) s.apply(set('B2',-9));
        roundTrip(s,b=>{
          assert.deepEqual(values(b,'D1 E1 F1 G1 D2 E2 F2 G2'),[1,3,5,null,2,changed?-9:4,6,null]);
          assert.deepEqual(values(b,'D4 E4 D5 E5'),[1,3,'#N/A',4]);
          assert.equal(read(b,'F2').formulaMembership.range,'D1:F2');
        });
      }
    } finally {s.close();}
  }
});

test('Dynamic owners preserve array context through source confirmation, growth, blockers and shrink',()=>{
  const s=blank(name,options);
  const original='TRANSPOSE(A1:B3)', wider='TrAnSpOsE(A1:C3)';
  const input={kind:'dynamicArray',range:'D1:F2'};
  const grid='D1 E1 F1 D2 E2 F2 D3 E3 F3';
  const expect=(session,text,range,tail,total)=>{
    const owner=read(session,'D1').formula;
    assert.deepEqual([owner.kind,owner.text,owner.range],['dynamicArray',text,range]);
    assert.deepEqual(values(session,grid),[1,3,5,2,4,6,...tail]);
    assert.equal(read(session,'H1').value,total);
    assert.equal(read(session,'F2').formulaMembership.masterCell,'D1');
    assert.equal(read(session,'F3').formulaMembership?.masterCell,range==='D1:F3'?'D1':undefined);
  };
  const small=b=>expect(b,original,'D1:F2',[null,null,null],21);
  const large=b=>expect(b,wider,'D1:F3',[7,8,9],45);
  try {
    batch(s,{kind:'sheet.setRange',sheet,startCell:'A1',values:[[1,2,7],[3,4,8],[5,6,9]]},
      formula('D1',original,input),formula('H1','SUM(D1#)'));
    const before=s.state();
    s.apply(formula('D1',original));
    assert.deepEqual(s.state(),before);
    roundTrip(s,small);
    s.apply(formula('D1',wider));
    roundTrip(s,large);
    assert.ok(s.undo()); small(s);
    assert.ok(s.redo()); large(s);
    assert.throws(()=>s.apply(set('F3',102)),/spill|溢出/u);
    s.apply({kind:'sheet.setTypedCell',sheetId:sheet,cell:'D1',content:{kind:'blank'},formula:{kind:'normal',text:original}});
    roundTrip(s,small);
    batch(s,set('E3',103),formula('D1',wider));
    roundTrip(s,b=>{
      assert.deepEqual(values(b,grid),['#SPILL!',null,null,null,null,null,null,103,null]);
      assert.equal(read(b,'D1').formula.range,'D1');
      assert.equal(read(b,'H1').value,'#REF!');
      assert.deepEqual(b.readWorkbookView({view:'formulaAudit',sheet,cell:'D1'}).spill.proposed.blocker,
        {kind:'occupied-cell',cell:'E3'});
    });
    s.apply(set('E3',null));
    roundTrip(s,large);
  } finally {s.close()}
});

test('A reduction over a transposed range uses array evaluation at one anchor',()=>{
  const s=blank(name,options);
  const raw='SUM(TRANSPOSE(B3:C4))';
  const rows=[
    ['P22',raw,15],['P23','sUm(tRaNsPoSe(($B$3:$C$4)))',15],['P24','SUM(TRANSPOSE(B3:B3))',1],
    ['P25','SUM(TRANSPOSE(B3:C4),10)',25],['P26','SUM(TRANSPOSE(TRANSPOSE(B3:C4)))',15],
    ['P27','SUM(IF(TRUE,TRANSPOSE(B3:C4),0))',15],['P28','AVERAGE(TRANSPOSE(B3:C4))',3.75],
    ['P29','SUMPRODUCT(TRANSPOSE(B3:C4))',15],['P30','MAX(TRANSPOSE(B3:C4))',7],
    ['P31','ROWS(TRANSPOSE(B3:C5))',2],['P32','COLUMNS(TRANSPOSE(B3:C5))',3],
    ['P33','INDEX(TRANSPOSE(B3:C4),2,1)',5],['P34','IFERROR(SUM(TRANSPOSE(B3:C4)),990)',15],
  ];
  const ordinary=[
    ['J2','TRANSPOSE(B3:C4)','#VALUE!'],['J3','SUM(TRANSPOSE({1,5;2,7}))',15],['J4','SUM(TRANSPOSE(C3))',5],
    ['J5','SUM(B3:C4)',15],['J6','SUMPRODUCT(B3:C4*2)',30],['J7','SUM(B3:C4+1)','#VALUE!'],
    ['J8','SUM(TRANSPOSE(1/0))','#DIV/0!'],['J9','SUM(TRANSPOSE(7))',7],
    ['J10','"SUM(TRANSPOSE(B3:C4))"',raw],['J11','SUM(TRANSPOSE(@B3:C4))','#VALUE!'],
    ['J12','SUM(_xludf.TRANSPOSE(B3:C4))',null],
    ['J13','ROWS(TRANSPOSE(1/0))','#DIV/0!'],['J14','ROWS(TRANSPOSE({1,#N/A}))',2],
    ['J15','INDEX(TRANSPOSE({1;#N/A}),1,1)',1],['J16','INDEX(TRANSPOSE({1;#N/A}),1,2)','#N/A'],
    ['J17','IFERROR(ROWS(TRANSPOSE(1/0)),990)',990],['J18','COUNT(TRANSPOSE(1/0))',0],
  ];
  try {
    batch(s,{kind:'sheet.setRange',sheet,startCell:'B3',values:[[1,5],[2,7],[3,8]]},
      set('Q22',913),set('Q23',914),...rows.map(([r,text])=>formula(r,text)),...ordinary.map(([r,text])=>storedScalar(r,text)),
      formula('R2',raw,{kind:'array',range:'R2'}));
    const verify=(b,bytes)=>{
      const stored=bytes&&savedFormulas(bytes);
      for (const [r,text,value]of rows) {
        const c=read(b,r);
        assert.deepEqual([c.formula.kind,c.formula.text,c.formula.range,c.value],['dynamicArray',text,r,value],r);
        assert.equal(c.formulaForms.bar,'='+text,r);
        if(stored)assert.equal(stored.get(r),text,r);
      }
      for (const [r,text,value]of ordinary) {
        const c=read(b,r);
        assert.deepEqual([c.formula.kind,c.value],['normal',value],text);
      }
      assert.deepEqual([read(b,'R2').formula.kind,read(b,'R2').value],['array',15]);
      assert.deepEqual(values(b,'Q22 Q23 Q24 K2 K3'),[913,914,null,null,null]);
    };
    roundTrip(s,verify);
    const state=s.state();s.apply(formula('P22',raw));assert.deepEqual(s.state(),state);
    s.apply(set('B3',11));
    assert.deepEqual(values(s,'P22 P23 R2 Q22 Q23'),[25,25,25,913,914]);
    assert.ok(s.undo());verify(s);assert.ok(s.redo());
    roundTrip(s,b=>assert.deepEqual(values(b,'P22 P23 R2 Q22 Q23'),[25,25,25,913,914]));
  } finally {s.close()}
});

test('Fresh matrix entry spills. A stored normal root intersects without taking its neighbours',()=>{
  const s=blank(name,options),raw='TRANSPOSE(B3:C5)';
  try {
    batch(s,{kind:'sheet.setRange',sheet,startCell:'B3',values:[[1,5],[2,7],[3,8]]},
      formula('R2',raw),formula('P47','SUM(B3:C4+0)'),formula('P48','SUM(B3:B5+1)'),
      storedScalar('G2',raw),storedScalar('H4','tRaNsPoSe(($B$3:$B$5))'),
      storedScalar('B12','TRANSPOSE(B3:C3)'),storedScalar('G4','SUM(B3:C4+0)'),
      formula('G5','FORMULATEXT(G2)'),formula('J2','SUM(@B3:C4+0)'),
      formula('J3','SUMPRODUCT(B3:C4*2)'),formula('J4','SUM(B3:C4)'),
      set('H2',94),set('Q22',913),set('Q23',914),set('Q47',915));
    const verify=(b,bytes)=>{
      assert.deepEqual(values(b,'R2 S2 T2 R3 S3 T3'),[1,2,3,5,7,8]);
      assert.equal(read(b,'R2').formula.range,'R2:T3');
      assert.equal(read(b,'T3').formulaMembership.masterCell,'R2');
      assert.deepEqual(values(b,'P47 P48 G2 H4 B12 G4'),[15,9,'#VALUE!',2,1,'#VALUE!']);
      for(const r of ['P47','P48'])assert.deepEqual([read(b,r).formula.kind,read(b,r).formula.range],['dynamicArray',r]);
      assert.equal(read(b,'G2').formula.kind,'normal');
      assert.equal(read(b,'G2').formulaForms.bar,'=@TRANSPOSE(@B3:C5)');
      assert.equal(read(b,'G5').value,'=@TRANSPOSE(@B3:C5)');
      assert.equal(read(b,'H4').formulaForms.bar,'=@tRaNsPoSe((@$B$3:$B$5))');
      assert.deepEqual(values(b,'H2 Q22 Q23 Q47'),[94,913,914,915]);
      assert.deepEqual(values(b,'J2 J3 J4'),['#VALUE!',30,15]);
      for(const r of ['J2','J3','J4'])assert.equal(read(b,r).formula.kind,'normal');
      if(bytes)assert.equal(savedFormulas(bytes).get('G2'),raw);
    };
    roundTrip(s,verify);
    const state=s.state();
    for(const input of [raw,'@TRANSPOSE(@B3:C5)']){
      s.apply(formula('G2',input));assert.deepEqual(s.state(),state);verify(s);
    }
    s.apply(set('B3',11));
    assert.deepEqual(values(s,'P47 P48 R2 G2 H4 B12 H2'),[25,19,11,'#VALUE!',2,11,94]);
    assert.ok(s.undo());verify(s);assert.ok(s.redo());
    s.apply(formula('G2','TRANSPOSE(B3:C4)'));
    roundTrip(s,b=>{
      assert.deepEqual(values(b,'G2 H2 G3 H3'),['#SPILL!',94,null,null]);
      assert.equal(read(b,'G2').formula.kind,'dynamicArray');
    });
    s.apply(set('H2',null));
    roundTrip(s,b=>assert.deepEqual(values(b,'G2 H2 G3 H3'),[11,2,5,7]));
  }finally{s.close()}
});

test('Fixed evaluation lifts arithmetic inside reductions independently of the declared output width',()=>{
  const s=blank(name,options);
  const rows=[
    ['P31','SUM(TRANSPOSE(B3:C4+0))',15,25],['P45','SUM(TRANSPOSE(B3:C4)*1)',15,25],
    ['P46','SUM(TRANSPOSE(B3:C4)+1)',19,29],['P47','SUM(B3:C4+0)',15,25],
    ['P48','SUM(-B3:C4)',-15,-25],['P49','SUM(B3:C4%)*100',15,25],
  ];
  try {
    batch(s,{kind:'sheet.setRange',sheet,startCell:'B3',values:[[1,5],[2,7]]},
      ...rows.map(([cell,expr])=>formula(cell,expr,{kind:'array',range:cell})),
      formula('J1','-(B3:C4+1)',{kind:'array',range:'J1:K2'}),
      formula('J3','B3:C4%',{kind:'dynamicArray',range:'J3'}),set('Q47',915));
    const verify=(b,edited)=>{
      for(const [r,text,base,next]of rows){
        assert.equal(read(b,r).formula.kind,'array');
        assert.equal(read(b,r).formula.text,text);
        assert.ok(Math.abs(read(b,r).value-(edited?next:base))<1e-10,r);
      }
      assert.deepEqual(values(b,'J1 K1 J2 K2 Q47'),[edited?-12:-2,-6,-3,-8,915]);
      assert.deepEqual(values(b,'J3 K3 J4 K4'),[edited?0.11:0.01,0.05,0.02,0.07]);
      assert.equal(read(b,'K2').formulaMembership.masterCell,'J1');
    };
    roundTrip(s,b=>verify(b,false));s.apply(set('B3',11));verify(s,true);
    assert.ok(s.undo());verify(s,false);assert.ok(s.redo());roundTrip(s,b=>verify(b,true));
  }finally{s.close()}
});

test('Stored scalar TRANSPOSE inputs intersect inside reductions and survive reconfirmation',()=>{
  const s=blank(name,options);
  const raw='SUM(TRANSPOSE(B3:C4))';
  const rows=[
    ['P22',raw,'=SUM(TRANSPOSE(@B3:C4))','#VALUE!'],
    ['M4','SUM(TRANSPOSE(B3:B4))','=SUM(TRANSPOSE(@B3:B4))',2],
    ['B22','SUM(TRANSPOSE(B3:C3))','=SUM(TRANSPOSE(@B3:C3))',1],
    ['P23','SUM(TRANSPOSE(B3:B3))','=SUM(TRANSPOSE(@B3:B3))',1],
    ['P24','SUM(TRANSPOSE((B3:C4)))','=SUM(TRANSPOSE((@B3:C4)))','#VALUE!'],
    ['P25','IFERROR(SUM(TRANSPOSE(B3:C4)),990)','=IFERROR(SUM(TRANSPOSE(@B3:C4)),990)',990],
    ['P26','COUNT(TRANSPOSE(B3:C4))','=COUNT(TRANSPOSE(@B3:C4))',0],
    ['P27','SUMPRODUCT(B3:C4*TRANSPOSE(B3:C4))','=SUMPRODUCT(B3:C4*TRANSPOSE(@B3:C4))','#VALUE!'],
    ['P28','ROWS(TRANSPOSE(B3:C5))','=ROWS(TRANSPOSE(@B3:C5))','#VALUE!'],
    ['P29','COLUMNS(TRANSPOSE(B3:C5))','=COLUMNS(TRANSPOSE(@B3:C5))','#VALUE!'],
    ['P30','INDEX(TRANSPOSE(B3:C5),2,1)','=INDEX(TRANSPOSE(@B3:C5),2,1)','#VALUE!'],
  ];
  try {
    batch(s,{kind:'sheet.setRange',sheet,startCell:'B3',values:[[1,5],[2,7],[3,8]]},
      ...rows.map(([cell,text])=>storedScalar(cell,text)),
      {...formula('B23','SUM(TRANSPOSE(B3:C3))'),value:1},set('Q22',913),formula('Q23','FORMULATEXT(P22)'));
    const verify=(b,bytes)=>{
      const stored=bytes&&savedFormulas(bytes);
      for(const [r,text,bar,value] of rows){
        const c=read(b,r);
        assert.deepEqual([c.formula.kind,c.formula.text,c.formulaForms.bar,c.value],['normal',text,bar,value],r);
        if(stored)assert.equal(stored.get(r),text,r);
      }
      assert.equal(read(b,'B23').formula.kind,'normal');
      assert.deepEqual(values(b,'Q22 Q23 B23'),[913,rows[0][2],1]);
    };
    roundTrip(s,verify);
    for(const input of [raw,rows[0][2].slice(1)]){
      s.apply(formula('P22',input));verify(s);
    }
    s.apply(formula('P22','SUM(TRANSPOSE(B3:C5))'));
    assert.deepEqual([read(s,'P22').formula.kind,...values(s,'P22 Q22')],['dynamicArray',26,913]);
    assert.ok(s.undo());verify(s);assert.ok(s.redo());
    roundTrip(s,b=>assert.deepEqual(values(b,'P22 Q22'),[26,913]));
  } finally {s.close()}
});

test('Array expressions retain dynamic context without converting scalar calls, opaque names or fixed groups',()=>{
  const s=blank(name,options);
  const dynamic={kind:'dynamicArray',range:'D1:E2'};
  try {
    batch(s,{kind:'sheet.setRange',sheet,startCell:'A1',values:[[1,2],[3,4],[5,6]]},
      formula('D1','TRANSPOSE(A1:B2)',dynamic),storedScalar('H1','TRANSPOSE(A1:B2)'),set('I1',93),
      formula('D6','TRANSPOSE(A1:B2)',{kind:'array',range:'D6:E7'}));
    for(const [text,range,valuesAfter]of [
      ['A1:B3','D1:E3',[1,2,3,4,5,6]],
      ['{1,2;3,4}','D1:E2',[1,2,3,4,null,null]],
      ['SEQUENCE(2,2)+1','D1:E2',[2,3,4,5,null,null]],
      ['A1:B2*2','D1:E2',[2,4,6,8,null,null]],
      ['IF(TRUE,TRANSPOSE(A1:B2),1)','D1:E2',[1,3,2,4,null,null]],
      ['LET(x,A1:B2,TRANSPOSE(x))','D1:E2',[1,3,2,4,null,null]],
    ]){
      s.apply(formula('D1',text));
      assert.equal(read(s,'D1').formula.range,range,text);
      assert.deepEqual(values(s,'D1 E1 D2 E2 D3 E3'),valuesAfter,text);
    }
    batch(s,formula('D1','TRANSPOSE(A1:B2)',dynamic),formula('D1','SUM(TRANSPOSE(A1:B3))'));
    assert.deepEqual([read(s,'D1').formula.kind,read(s,'D1').formula.range],['dynamicArray','D1']);
    assert.deepEqual(values(s,'D1 E1 D2 E2'),[21,null,null,null]);
    for(const [text,result]of [
      ['@TRANSPOSE(A1:B2)',1],['LET(TRANSPOSE,LAMBDA(x,2),TRANSPOSE(A1:B2))',2],
      ['_xludf.TRANSPOSE(A1:B2)',null],['_xlfn.TRANSPOSE(A1:B2)',1],['A1',1],['1+4',5],
    ]){
      batch(s,formula('D1','TRANSPOSE(A1:B2)',dynamic),formula('D1',text));
      assert.equal(read(s,'D1').formula.kind,'normal',text);
      assert.deepEqual(values(s,'D1 E1 D2 E2'),[result,null,null,null],text);
    }
    s.apply(storedScalar('H1','TRANSPOSE(A1:B3)'));
    assert.throws(()=>s.apply(formula('D6','TRANSPOSE(A1:B3)')),/D6:E7/u);
    roundTrip(s,b=>{
      assert.equal(read(b,'D6').formula.kind,'array');
      assert.equal(read(b,'H1').formula.kind,'normal');
      assert.deepEqual(values(b,'D6 E6 D7 E7 H1 I1'),[1,3,2,4,'#VALUE!',93]);
    });
    s.apply(formula('D1','TRANSPOSE(A1:B2)',dynamic));
    s.apply({kind:'sheet.setProtectedRanges',sheetId:sheet,ranges:[{name:'Input',ranges:['A1:B2']}]});
    s.apply({kind:'sheet.setProtection',sheetId:sheet,protection:{sheet:true}});
    const old=s.state();
    for (const text of ['TRANSPOSE(A1:B2)','TRANSPOSE(A1:B3)']) {
      assert.throws(()=>s.apply(formula('D1',text)),/D1.*锁定/u);
      assert.deepEqual(s.state(),old);
    }
    s.apply(set('B2',17));
    roundTrip(s,b=>assert.deepEqual(values(b,'D1 E1 D2 E2'),[1,3,2,17]));
  } finally {s.close()}
});

test('Confirming unavailable dynamic formulas preserves source and caches. Explicit content edits still apply',()=>{
  const seed=blank(name,options);
  const part='xl/worksheets/sheet1.xml';
  let archive;
  try {
    seed.apply(formula('C1','TRANSPOSE({1,3;2,4})',{kind:'dynamicArray',range:'C1:D2'}));
    archive=unzipSync(seed.serializeForSave());
  } finally {seed.close()}
  for (const fn of ['_xludf.RemoteMatrix','_xlfn.UnknownMatrix']) {
    const text=fn+'({1,3;2,4})';
    const source=Buffer.from(archive[part]).toString().replace('TRANSPOSE({1,3;2,4})',text);
    assert.ok(source.includes(text));
    const bytes=zipSync({...archive,[part]:Buffer.from(source)});
    const s=open(name,bytes,options);
    try {
      const original=s.state(), cells='C1 D1 C2 D2';
      s.apply(formula('C1',text));
      assert.deepEqual(s.state(),original);
      assert.deepEqual(values(s,cells),[1,2,3,4]);
      assert.deepEqual(Buffer.from(s.compile({mode:'incremental'}).bytes),Buffer.from(bytes));
      batch(s,formula('C1',text),set('A1',42));
      assert.deepEqual(values(s,cells),[1,2,3,4]);
      assert.equal(read(s,'A1').value,42);
      assert.ok(s.undo());
      assert.deepEqual(values(s,cells),[1,2,3,4]);
      assert.equal(read(s,'A1').value,null);
      s.apply(set('C1',null));
      assert.deepEqual(values(s,cells),[null,null,null,null]);
      assert.ok(s.undo());
      s.apply({kind:'sheet.setTypedCell',sheetId:sheet,cell:'C1',content:{kind:'boolean',value:false}});
      assert.deepEqual(values(s,cells),[false,null,null,null]);
    } finally {s.close()}
  }
});

// A local External save may remove XLDAPR, but leave both an array anchor and
// ANCHORARRAY calls. Build a minimal, metadata-free equivalent for CI.
test('B13 a External-style anchor retains #SPILL! after compilation without promoting a fixed array',()=>{
  const s=blank(name,options);
  try {
    batch(s,set('E11',91),formula('E10','SEQUENCE(3,1,50,10)',{kind:'array',range:'E10'}),
      formula('G10','SUM(_xlfn.ANCHORARRAY(E10))'),formula('K10','SEQUENCE(3)',{kind:'array',range:'K10'}));
    recalc(s);
    roundTrip(s,b=>{
      assert.deepEqual(values(b,'E10 E11 E12 G10'),['#SPILL!',91,null,'#REF!']);
      assert.equal(read(b,'E10').formula.kind,'array');
      assert.equal(b.readWorkbookView({view:'formulaAudit',sheet,cell:'K10'}).spill,undefined);
      assert.deepEqual(b.readWorkbookView({view:'formulaAudit',sheet,cell:'E10'}).spill.proposed.blocker,
        {kind:'occupied-cell',cell:'E11'});
    });
    s.apply(set('E11',null));
    roundTrip(s,b=>assert.deepEqual(values(b,'E10 E11 E12 G10'),[50,60,70,180]));
  } finally {s.close();}
});

for(const [i,path] of process.argv.slice(2).entries()) {
  test('B13 External L139 sample '+(i+1)+' recalculation, both save modes and blocker release',()=>{
    const input=readFileSync(path);
    const s=open(name,input,options);
    try {
      assert.deepEqual(values(s,'E10 G10 I6',second),[50,50,'#CALC!']);
      s.apply(set('D2',3,second));
      recalc(s);
      roundTrip(s,b=>{
        assert.deepEqual(values(b,'E10 G10 I6 G2',second),['#SPILL!','#REF!','#CALC!',135]);
        assert.notEqual(read(b,'E10',second).resultSource,'missing');
        assert.equal(b.readWorkbookView({view:'formulaAudit',sheet:second,cell:'E10'}).spill.proposed.blocker.cell,'E11');
      });
      s.apply(set('E11',null,second));
      roundTrip(s,b=>assert.deepEqual(values(b,'E10 E11 E12 G10',second),[50,60,70,180]));
    } finally {s.close();}
  });
}

test('IFERROR and IFNA preserve empty text, blank anchors, lazy fallbacks and per-element errors',()=>{
  for(const kind of ['array','dynamicArray']){
    const s=blank(name,options);
    try {
      batch(s,formula('B1','IFERROR(A1,7)'),formula('B2','IFNA(A1,7)'),
        formula('B3','IFERROR(1/0,A1)'),formula('B4','IFNA(NA(),A1)'),
        formula('B5','IFERROR(,7)'),formula('B6','IFNA(,7)'),
        formula('B7','IFERROR(1)'),formula('B8','IFNA(1)'),
        formula('C1','HSTACK(A1,A1)'),formula('C2','REPTARRAY(A1,1)'),
        formula('E1','IFERROR({#N/A,2;3,#DIV/0!},{5,6;7,8})',{kind,range:'E1:F2'}),
        formula('E3','IFNA({1,#N/A;#VALUE!,3},A1)',{kind,range:'E3:F4'}),
        formula('E5','IFERROR({5;6},UNSUPPORTEDLOCAL())',{kind,range:'E5:E6'}));
      for (const changed of [false,true]) {
        if (changed) s.apply(set('A1',23));
        roundTrip(s,b=>{
          const expected=changed?23:'';
          assert.deepEqual(values(b,'B1 B2 B3 B4 B5 B6 B7 B8'),[expected,expected,expected,expected,0,0,'#VALUE!','#VALUE!']);
          assert.deepEqual(values(b,'C1 D1 C2'),Array(3).fill(changed?23:0));
          assert.deepEqual(values(b,'E1 F1 E2 F2 E3 F3 E4 F4 E5 E6'),[5,2,3,8,1,expected,'#VALUE!',3,5,6]);
          assert.equal(read(b,'E5').calculationIssue,undefined);
        });
      }
    } finally {s.close();}
  }
});

// Each row relates a §18.17.7 call to a real precedent and a distinct
// boundary call. Trigonometric and logarithmic values use identities and
// known constants rather than the engine's evaluator or its saved caches.
test('P1 scalar definitions, boundary calls, changed precedents, typed values and both compilers',()=>{
  const div='#DIV/0!',num='#NUM!',bad='#VALUE!',na='#N/A';
  const pi=Math.PI;
  // A1 = 1 -> -2, A2 = 1 -> 0, A3 = 2 -> 5, A4 = "Ab" -> "xZa".
  // A5 = absent -> 4, A6 = TRUE -> "3", A7 = #N/A -> #DIV/0!.
  const cases=[
    ['ABS(A1)',1,2,'ABS(0)',0],
    ['ACOS(A2)',0,pi/2,'ACOS(-2)',num],
    ['ACOSH(A2+1)',1.3169578969248166,0,'ACOSH(0.5)',num],
    ['ASIN(A2)',pi/2,0,'ASIN(2)',num],
    ['ASINH(A2)',0.881373587019543,0,'ASINH(-1)',-0.881373587019543],
    ['ATAN(A2)',pi/4,0,'ATAN(-1)',-pi/4],
    ['ATAN2(A2,1)',pi/4,pi/2,'ATAN2(0,0)',div],
    ['ATANH(A2/2)',0.5493061443340548,0,'ATANH(1)',num],
    ['COS(A2*PI())',-1,1,'COS("abc")',bad],
    ['COSH(A2)',1.5430806348152437,1,'COSH(1000)',num],
    ['SIN(A2*PI()/2)',1,0,'SIN("abc")',bad],
    ['SINH(A2)',1.1752011936438014,0,'SINH(-1000)',num],
    ['TAN(A2*PI()/4)',1,0,'TAN("abc")',bad],
    ['TANH(A2)',0.7615941559557649,0,'TANH(-1)',-0.7615941559557649],
    ['DEGREES(A1*PI()/4)',45,-90,'DEGREES(0)',0],
    ['RADIANS(A1*45)',pi/4,-pi/2,'RADIANS(0)',0],
    ['EXP(A2)',Math.E,1,'EXP(1000)',num],
    ['LN(A3)',0.6931471805599453,1.6094379124341003,'LN(0)',num],
    ['LOG(10^A1)',1,-2,'LOG(2,1)',div],
    ['LOG10(10^A1)',1,-2,'LOG10(-1)',num],
    ['POWER(A1,3)',1,-8,'POWER(-1,0.5)',num],
    ['SQRT(A3^2)',2,5,'SQRT(-1)',num],
    ['SQRTPI(A2)',1.772453850905516,0,'SQRTPI(-1)',num],
    ['SIGN(A1)',1,-1,'SIGN(0)',0],
    ['INT(A1/3)',0,-1,'INT(-3)',-3],
    ['TRUNC(A1*1.4)',1,-2,'TRUNC(-125,-1)',-120],
    ['ROUND(A1+0.5,0)',2,-2,'ROUND(-125,-1)',-130],
    ['ROUNDUP(A1*1.4,0)',2,-3,'ROUNDUP(-121,-1)',-130],
    ['ROUNDDOWN(A1*1.4,0)',1,-2,'ROUNDDOWN(-129,-1)',-120],
    ['QUOTIENT(A1*5,2)',2,-5,'QUOTIENT(4,0)',div],
    ['MOD(A1,2)',1,0,'MOD(4,0)',div],
    ['MROUND(A3,2)',2,6,'MROUND(-1,2)',num],
    ['EVEN(A1)',2,-2,'EVEN(0)',0],
    ['ODD(A1)',1,-3,'ODD(0)',1],
    ['FACT(A3)',2,120,'FACT(-1)',num],
    ['FACTDOUBLE(A3)',2,15,'FACTDOUBLE(-2)',num],
    ['COMBIN(A3,2)',1,10,'COMBIN(1,2)',num],
    ['ROMAN(A3)','II','V','ROMAN(4000)',bad],
    ['SUM(A1:A4)',4,3,'SUM({1,#N/A})',na],
    ['SUMSQ(A1:A4)',6,29,'SUMSQ({1,#N/A})',na],
    ['AVERAGE(A1:A4)',4/3,1,'AVERAGE(B2:B4)',div],
    ['PRODUCT(A1:A4)',2,0,'PRODUCT({1,#N/A})',na],
    ['MAX(A1:A4)',2,5,'MAX(B2:B4)',0],
    ['MIN(A1:A4)',1,-2,'MIN(B2:B4)',0],
    ['MEDIAN(A1:A4)',1,0,'MEDIAN({1,3})',2],
    ['COUNT(A1:A7)',3,4,'COUNT({1,TRUE,"3",#N/A})',1],
    ['COUNTA(A1:A7)',6,7,'COUNTA({1,TRUE,"",#N/A})',4],
    ['COUNTBLANK(A4:A7)',1,0,'COUNTBLANK(B2:B4)',3],
    ['ISBLANK(A5)',true,false,'ISBLANK("")',false],
    ['ISNUMBER(A5)',false,true,'ISNUMBER("123")',false],
    ['ISLOGICAL(A6)',true,false,'ISLOGICAL(0)',false],
    ['ISTEXT(A6)',false,true,'ISTEXT("")',true],
    ['ISNONTEXT(A6)',true,false,'ISNONTEXT(B2)',true],
    ['ISNA(A7)',true,false,'ISNA(0)',false],
    ['ISERR(A7)',false,true,'ISERR(#VALUE!)',true],
    ['ISERROR(1/A2)',false,true,'ISERROR(NA())',true],
    ['ISEVEN(A3)',true,false,'ISEVEN(-4.9)',true],
    ['ISODD(A3)',false,true,'ISODD(-3.7)',true],
    ['TYPE(A6)',4,2,'TYPE(1/0)',16],
    ['N(A6)',1,0,'N(NA())',na],
    ['T(A6)','','3','T(7)',''],
    ['CHAR(A3+63)','A','D','CHAR(0)',bad],
    ['CODE(A4)',65,120,'CODE("")',bad],
    ['CLEAN(A4&CHAR(1))','Ab','xZa','CLEAN("")',''],
    ['LEN(A4)',2,3,'LEN("")',0],
    ['LEFT(A4)','A','x','LEFT("ab",-1)',bad],
    ['RIGHT(A4)','b','a','RIGHT("ab",0)',''],
    ['MID(A4,2,4)','b','Za','MID("abc",0,1)',bad],
    ['UPPER(A4)','AB','XZA','UPPER("123")','123'],
    ['LOWER(A4)','ab','xza','LOWER("123")','123'],
    ['PROPER(A4)','Ab','Xza','PROPER("a-b")','A-B'],
    ['EXACT(A4,"Ab")',true,false,'EXACT("a","A")',false],
    ['TRIM("  "&A4&"  y  ")','Ab y','xZa y','TRIM("   ")',''],
    ['REPT(A4,2)','AbAb','xZaxZa','REPT("a",-1)',bad],
    ['REPLACE(A4,2,1,"!")','A!','x!a','REPLACE("a",0,1,"x")',bad],
    ['SUBSTITUTE(A4,"a","!")','Ab','xZ!','SUBSTITUTE("aaa","a","x",2)','axa'],
    ['FIND("A",A4)',1,bad,'FIND("b","ab",3)',bad],
    ['SEARCH("a",A4)',1,3,'SEARCH("z","A")',bad],
  ];
  const ids=cases.map(([expr])=>expr.split('(')[0]);
  assert.equal(new Set(ids).size,cases.length);
  for (const id of ids) assert.ok(standardNames.includes(id),id);
  const problems=new Set();
  const s=blank(name,options);
  try {
    batch(s,set('A1',1),set('A2',1),set('A3',2),set('A4','Ab'),set('A6',true),formula('A7','IF(A2,NA(),1/0)'),
      ...cases.flatMap(([expr,,,edge],i)=>[formula('D'+(i+1),expr),formula('E'+(i+1),edge)]));
    for(const updated of [false,true]) {
      if (updated) batch(s,set('A1',-2),set('A2',0),set('A3',5),set('A4','xZa'),set('A5',4),set('A6','3'));
      roundTrip(s,b=>{
        for(const [i,[expr,initial,next,edge,limit]] of cases.entries()){
          for (const [address,expression,wanted] of [['D'+(i+1),expr,updated?next:initial],['E'+(i+1),edge,limit]]) {
            const c=read(b,address);
            const type=typeof wanted!=='string'?typeof wanted:wanted.startsWith('#')?'error':'formulaString';
            const same=type==='number' ? Math.abs(c.value-wanted)<=1e-10*Math.max(1,Math.abs(wanted)) : c.value===wanted;
            if (!same || c.valueKind!==type || c.formula.text!==expression)
              problems.add(expression+' expected '+type+' '+wanted+' got '+c.valueKind+' '+c.value);
          }
        }
      });
    }
    assert.deepEqual([...problems],[]);
    console.log('ECMA names verified ('+ids.length+')',ids.join(' '));
  } finally {s.close();}
});

test('C-067 nested LET, closure isolation, parameter counts, bounded recursion, MAP and accumulators',()=>{
  const s=blank(name,options);
  try {
    batch(s,{kind:'sheet.setRange',sheet,startCell:'A1',values:[[1,2],[3,4]]},
      formula('D1','LET(xx,A1,fn,LAMBDA(yy,xx+yy),LET(xx,100,fn(xx)))'),
      formula('D2','LET(xx,10,LAMBDA(xx,LET(xx,xx+1,xx))(A1)+xx)'),
      formula('D3','LET(xx,A1,xx,2)'),
      formula('D4','LAMBDA(xx,xx+1)'),
      formula('D5','LAMBDA(xx,xx+1)(1,2)'),
      formula('D6','LAMBDA(fn,fn(fn))(LAMBDA(fn,fn(fn)))'),
      formula('D7','REDUCE(0,A1:B2,LAMBDA(xx,yy,LET(yy,yy*2,xx+yy)))'),
      formula('D8','REDUCE(,A1:B2,LAMBDA(xx,yy,xx+yy))'),
      formula('D9','REDUCE(0,A1:B2,LAMBDA(xx,xx))'),
      formula('F1','MAP(A1:B2,LAMBDA(xx,LET(xx,xx+1,xx*2)))'),
      formula('F3','BYROW(A1:B2,LAMBDA(xx,SUM(xx)))'),
      formula('F5','BYCOL(A1:B2,LAMBDA(xx,SUM(xx)))'),
      formula('F6','SCAN(0,A1:B2,LAMBDA(xx,yy,xx+yy))'),
      formula('F8','MAP(A1:B2,LAMBDA(xx,yy,xx+yy))'),
      formula('F10','SCAN(0,A1:B2,LAMBDA(xx,xx))'),
      formula('F12','BYROW(A1:B2,LAMBDA(xx,yy,xx+yy))'),
      formula('F14','BYCOL(A1:B2,LAMBDA(xx,yy,xx+yy))'));
    for(const changed of [false,true]) {
      if (changed) s.apply(set('A1',8));
      const x=changed?8:1;
      roundTrip(s,b=>{
        assert.deepEqual(values(b,'D1 D2 D3 D4 D5 D6 D7 D8 D9'),
          [x+100,x+11,'#VALUE!','#CALC!','#VALUE!','#NUM!',2*(x+9),x+9,'#VALUE!']);
        assert.deepEqual(values(b,'F1 G1 F2 G2 F3 G3 F4 G4 F5 G5 F6 G6 F7 G7'),
          [2*(x+1),6,8,10,x+2,null,7,null,x+3,6,x,x+2,x+5,x+9]);
        assert.deepEqual(values(b,'F8 F10 F12 F14'),Array(4).fill('#VALUE!'));
        assert.deepEqual(['F1','F3','F5','F6'].map(a=>read(b,a).formula.range),['F1:G2','F3:F4','F5:G5','F6:G7']);
      });
    }
  } finally {s.close();}
});

test('array functions preserve the exact shape, padding, ordering and boundary results after a source edit',()=>{
  const s=blank(name,options);
  const bad='#VALUE!',na='#N/A',empty='#CALC!';
  const cases=[
    ['SEQUENCE(2,2,A1)',x=>[[x,x+1],[x+2,x+3]],'SEQUENCE(2,1,1,-1)',[[1],[0]]],
    ['CHOOSECOLS(A1:B2,-1,1)',x=>[[2,x],[4,3]],'CHOOSECOLS(A1:B2,0)',[[bad]]],
    ['CHOOSEROWS(A1:B2,-1,1)',x=>[[3,4],[x,2]],'CHOOSEROWS(A1:B2,-3)',[[bad]]],
    ['TAKE(A1:B2,1)',x=>[[x,2]],'TAKE(A1:B2,0)',[[empty]]],
    ['DROP(A1:B2,-1)',x=>[[x,2]],'DROP(A1:B2,2)',[[empty]]],
    ['EXPAND(A1:B1,2)',x=>[[x,2],[na,na]],'EXPAND(A1:B2,1)',[[bad]]],
    ['HSTACK(A1:A2,B1)',x=>[[x,2],[3,na]],'HSTACK(C1,B1)',[[0,2]]],
    ['VSTACK(A1:B1,A2)',x=>[[x,2],[3,na]],'VSTACK(C1,B1)',[[0],[2]]],
    ['TOCOL(A1:B2,0,TRUE)',x=>[[x],[3],[2],[4]],'TOCOL({1,#N/A},2)',[[1]]],
    ['TOROW(A1:B2)',x=>[[x,2,3,4]],'TOROW({1,#N/A},2)',[[1]]],
    ['WRAPCOLS(A1:A3,2)',x=>[[x,5],[3,na]],'WRAPCOLS(A1:B2,2)',[[bad]]],
    ['WRAPROWS(A1:A3,2,"-")',x=>[[x,3],[5,'-']],'WRAPROWS(A1:B2,2)',[[bad]]],
    ['SORT(A1:B2)',x=>x<3?[[x,2],[3,4]]:[[3,4],[x,2]],'SORT(A1:B2,3)',[[bad]]],
    ['SORTBY(B1:B2,A1:A2)',x=>x<3?[[2],[4]]:[[4],[2]],'SORTBY(B1:B2,A1:A3)',[[bad]]],
    ['UNIQUE(A1:A3)',x=>x===5?[[5],[3]]:[[x],[3],[5]],'UNIQUE({1;1},FALSE,TRUE)',[[empty]]],
    ['FILTER(A1:B2,A1:A2>2)',x=>x<3?[[3,4]]:[[x,2],[3,4]],'FILTER(A1:B2,A1:A2>9)',[[empty]]],
  ];
  try {
    batch(s,{kind:'sheet.setRange',sheet,startCell:'A1',values:[[1,2],[3,4],[5,6]]},
      ...cases.flatMap(([source,,edge],i)=>[formula('D'+(6*i+1),source),formula('K'+(6*i+1),edge)]));
    for (const x of [1,5]){
      if(x!==1) s.apply(set('A1',x));
      roundTrip(s,b=>{
        for(const [i,[source,expected,edge,limit]] of cases.entries()){
          for (const [base,rows,text] of [[68,expected(x),source],[75,limit,edge]]) {
            const address=(r,c)=>String.fromCharCode(base+c)+(6*i+1+r);
            const top=address(0,0),last=address(rows.length-1,rows[0].length-1);
            assert.equal(read(b,top).formula.range,last===top ? top : top+':'+last,text);
            for(let r=0;r<=rows.length;r++) for(let c=0;c<=rows[0].length;c++){
              const cell=read(b,address(r,c)),value=rows[r]?.[c]??null;
              assert.equal(cell?.value??null,value,text+' '+address(r,c));
              if (typeof value==='string' && value.startsWith('#')) assert.equal(cell.valueKind,'error',text);
              if (value===null) assert.equal(cell?.formulaMembership,undefined,text);
            }
          }
        }
      });
    }
  } finally {s.close();}
});

test('B14 normal range results intersect, preserve syntax, and never collapse array or aggregate operands',()=>{
  const s=blank(name,options);
  try {
    batch(s,{kind:'sheet.setRange',sheet,startCell:'B3',values:[[27,42,43],[13,1,2],[33,4,5],[18,7,8]]},
      formula('G4','B3:B6'),formula('G5','$B$3:$B$6'),formula('G8','B3:B6'),
      formula('C9','$B$3:D$3'),formula('G9','B3:D3'),formula('H4','SUM(B3:B6)'),
      formula('J10','B3:B6',{kind:'dynamicArray',range:'J10:J13'}),formula('M3','{40;50;60}'));
    for (const changed of [false,true]) {
      if (changed) batch(s,set('B4',22),set('C3',63));
      roundTrip(s,b=>{
        const input=changed?22:13;
        assert.deepEqual(values(b,'G4 G5 G8 C9 G9 H4 J10 J11 J12 J13 M3'),
          [input,33,'#VALUE!',changed?63:42,'#VALUE!',78+input,27,input,33,18,40]);
        assert.equal(read(b,'G4').formula.text,'B3:B6');
        assert.equal(read(b,'G5').formula.text,'$B$3:$B$6');
        assert.equal(read(b,'G4').compatibility[0].risk,'bare-range');
      });
    }
    s.undo();
    assert.deepEqual(values(s,'G4 C9'),[13,42]);
    s.redo();
    assert.deepEqual(values(s,'G4 C9'),[22,63]);
  } finally {s.close();}
});

test('A fixed range projects its members without making them dynamic or scalar',()=>{
  const s=blank(name,options);
  try {
    batch(s,{kind:'sheet.setRange',sheet,startCell:'H2',values:[[1],[2],[2],[3]]},
      formula('K15','H2:H5',{kind:'array',range:'K15:K18'}),
      formula('M15','FORMULATEXT(K15)'),formula('M16','FORMULATEXT(K16)'),
      formula('N15','H2:H5',{kind:'dynamicArray',range:'N15:N18'}),formula('O16','FORMULATEXT(N16)'));
    const check=(b,expected)=>assert.deepEqual(values(b,'K15 K16 K17 K18 M15 M16 N16 O16'),
      [1,expected,2,3,'{=H2:H5}','{=H2:H5}',expected,'#N/A']);
    roundTrip(s,b=>check(b,2));
    s.apply(set('H3',13));
    roundTrip(s,b=>check(b,13));
    assert.ok(s.undo());check(s,2);
    assert.ok(s.redo());check(s,13);
  } finally {s.close();}
});

test('Scalar ranges keep the same intersection in displayed formulas, evaluation and formula text',()=>{
  const s=blank(name,options);
  const rows=[
    ['K2','H2:H5+1','=@H2:H5+1',2],
    ['K3','1+H2:H5','=1+@H2:H5',3],
    ['K4','(H2:H5)+H2:H5','=(@H2:H5)+@H2:H5',4],
    ['K5','-H2:H5','=-@H2:H5',-3],
    ['K6','H2:H5%','=@H2:H5%','#VALUE!'],
    ['K7','SUM(H2:H5)+H2:H5','=SUM(H2:H5)+@H2:H5','#VALUE!'],
    ['K8','H2:H5="H2:H5"','=@H2:H5="H2:H5"','#VALUE!'],
    ['K9','SUM(H2:H5+1)','=SUM(@H2:H5+1)','#VALUE!'],
    ['K10','SUM(H2:H5)','=SUM(H2:H5)',8],
    ['K11','H2:H5','=@H2:H5','#VALUE!'],
    ['K12','Sheet1!H2:H5','=@Sheet1!H2:H5','#VALUE!'],
    ['K13','H:H','=@H:H',0],
    ['K14','H:I','=@H:I','#VALUE!'],
    ['K15','2:3','=@2:3','#VALUE!'],
    ['K16','H2:I2','=@H2:I2','#VALUE!'],
    ['K17','SUMPRODUCT(H2:H5*2)','=SUMPRODUCT(H2:H5*2)',16],
    ['K18','_xlfn.SINGLE(H2:H5)','=@H2:H5','#VALUE!'],
  ];
  try{
    batch(s,{kind:'sheet.setRange',sheet,startCell:'H2',values:[[1],[2],[2],[3]]},
      ...rows.flatMap(([r,expr],i)=>[storedScalar(r,expr),formula('M'+(i+2),'FORMULATEXT('+r+')')]));
    const verify=(b,bytes)=>{
      const saved=bytes && savedFormulas(bytes);
      for(const [i,[r,expr,bar,value]]of rows.entries()){
        const cell=read(b,r);
        assert.equal(cell.formula.text,expr,r);
        assert.equal(cell.formulaForms.bar,bar,r);
        assert.equal(cell.value,value,r);
        assert.equal(read(b,'M'+(i+2)).value,bar,r);
        if (saved)assert.equal(saved.get(r),expr,r);
      }
    };
    roundTrip(s,verify);
    s.apply(formula('K11','@H2:H5'));
    verify(s);
    s.apply(set('H4',7));assert.equal(read(s,'K4').value,14);
    assert.ok(s.undo());verify(s);assert.ok(s.redo());assert.equal(read(s,'K4').value,14);
  } finally {s.close()}
});

test('B13 only edited dynamic anchors publish lower-case XLDAPR identifiers',()=>{
  const s=blank(name,options);
  const path='xl/metadata/formulas.xml';
  const uri='{bdbb8cdc-fa1e-496e-a857-3c3f30c029c3}';
  try {
    batch(s,set('A1',2),formula('C2','SEQUENCE(A1,2,10,5)'),formula('G2','SUM(C2#)'));
    const input=unzipSync(s.compile().bytes);
    const metadata=Buffer.from(input[path]).toString();
    assert.ok(metadata.includes(uri));
    const original=metadata.replace(uri,uri.toUpperCase());
    input[path]=Buffer.from(original);
    const b=open(name,zipSync(input),options);
    try {
      const raw=mode=>Buffer.from(unzipSync(b.compile({mode}).bytes)[path]).toString();
      assert.equal(raw('incremental'),original);
      b.apply(set('A10',42));
      assert.equal(raw('incremental'),original);
      b.apply(set('A1',3));
      for (const mode of ['incremental','full']) assert.ok(raw(mode).includes(uri));
      roundTrip(b,t=>assert.deepEqual(values(t,'C4 D4 G2'),[30,35,135]));
      b.undo();
      assert.equal(raw('incremental'),original);
      b.redo();
      assert.ok(raw('incremental').includes(uri));
    } finally {b.close();}
  } finally {s.close();}
});

test('MS-XLSX 2.3.6.1.3.6 FIELDVALUE retains missing keys and propagated errors across authored edits',()=>{
  const s=blank(name,options);
  const model=(b,a)=>b.ast().worksheets.get(sheet).cells.find(c=>c.reference===a);
  const rich=(b,a)=>model(b,a).metadata?.richValue;
  const field=(b,a,key,propagated=false)=>{
    const c=read(b,a);
    assert.equal(c.value,'#FIELD!',a);
    assert.equal(c.errorEncoding.type,12);
    assert.equal(c.errorEncoding.legacy,'#VALUE!');
    assert.equal(c.errorEncoding.propagated,propagated);
    assert.equal(rich(b,a).entries.find(entry=>entry.key==='field').value,key);
  };
  const grid=(b,expected)=>{
    const cells=b.ast().preview.workbook.sheets[0].rows.flatMap(row=>row.cells);
    for(const [ref,value] of Object.entries(expected)){
      const cell=cells.find(c=>c.ref===ref);
      assert.equal(cell.textKind,'error',ref);
      assert.equal(cell.rawValue,'#VALUE!',ref);
      assert.equal(cell.value,value,ref);
      assert.equal(cell.formula,model(b,ref).formula.text,ref);
    }
  };
  const check=(b,key)=>{
    grid(b,{H32:'#FIELD!',I32:'#FIELD!',J32:'#FIELD!'});
    field(b,'H32','Height'); field(b,'I32',key); field(b,'J32',key,true);
    assert.notEqual(model(b,'I32').valueMetadataIndex,model(b,'J32').valueMetadataIndex);
    assert.deepEqual(values(b,'K32 L32 D2'),[13,511,2]);
    assert.equal(read(b,'D2').formulaMembership.masterCell,'D1');
  };
  try {
    batch(s,set('A1','Height'),set('G2',10),formula('D1','SEQUENCE(2)'),
      formula('H32','FIELDVALUE("sample","Height")'),formula('I32','FIELDVALUE(G2,A1)'),
      formula('J32','I32'),formula('K32','ERROR.TYPE(J32)'),formula('L32','IFERROR(H32,511)'));
    for(const mode of ['incremental','full']){
      const {report,bytes}=s.compile({mode});
      assert.deepEqual(report.unplanned,[]);
      const parts=unzipSync(bytes),path='xl/worksheets/sheet1.xml';
      assert.ok(!Buffer.from(parts[path]).toString().includes('#FIELD!'));
      const b=open(name,bytes,{...options,preview:true});
      try {
        check(b,'Height');
        assert.equal(model(b,'I32').valueMetadataIndex,model(b,'H32').valueMetadataIndex);
        assert.deepEqual(Buffer.from(b.serialize()),Buffer.from(bytes));
        b.apply(formula('P32','I32'));
        const cold=(key)=>{
          const written=b.serializeForSave(),t=open(name,written,{...options,preview:true});
          try {
            check(t,key);
            field(t,'P32',key,true);
            assert.equal(model(t,'J32').valueMetadataIndex,model(t,'P32').valueMetadataIndex);
            assert.equal(t.ast().metadataCatalog.richValues.values.length,key==='Height'?2:4);
          } finally {t.close()}
        };
        cold('Height');
        b.apply(set('A1','Weight'));cold('Weight');
        assert.ok(b.undo());cold('Height');
        assert.ok(b.redo());cold('Weight');
        b.apply(formula('I32','VALUE("text")'));
        const errors=open(name,b.serializeForSave(),{...options,preview:true});
        try {grid(errors,{H32:'#FIELD!',I32:'#VALUE!',J32:'#VALUE!',P32:'#VALUE!'})}
        finally {errors.close()}
        roundTrip(b,t=>{
          assert.deepEqual(values(t,'I32 J32 P32 K32'),['#VALUE!','#VALUE!','#VALUE!',3]);
          for(const a of ['I32','J32','P32'])assert.equal(rich(t,a),undefined);
          field(t,'H32','Height');
        });
      }finally{b.close()}
    }
  }finally{s.close()}
});

test('FIELDVALUE does not rewrite an imported untyped error or unrelated metadata on ordinary save',()=>{
  const origin=blank(name,options);
  try {
    batch(origin,formula('H32','FIELDVALUE("sample","Height")'),formula('I32','FIELDVALUE("other","Width")'));
    const parts=unzipSync(origin.serialize()),path='xl/worksheets/sheet1.xml';
    const xml=Buffer.from(parts[path]).toString();
    const cell=xml.match(/<c r="H32"[^>]*>.*?<\/c>/u)[0];
    const source=cell.replace(/ vm="\d+"/u,'').replace('#VALUE!','#FIELD!');
    assert.notEqual(cell,source);
    parts[path]=Buffer.from(xml.replace(cell,source));
    const data=Object.keys(parts).find(p=>p.startsWith('xl/richData/') && p.endsWith('rich-values.xml'));
    parts[data]=Buffer.from(Buffer.from(parts[data]).toString().replace('<rvData ','<rvData xmlns:keep="urn:local" keep:stamp="original" '));
    const bytes=Buffer.from(zipSync(parts)),b=open(name,bytes,options);
    try {
      assert.deepEqual(Buffer.from(b.serialize()),bytes);
      b.apply(set('Z1',17));
      const after=unzipSync(b.serializeForSave());
      assert.deepEqual(Buffer.from(after[data]),Buffer.from(parts[data]));
      assert.ok(Buffer.from(after[path]).toString().includes(source));
      b.apply(formula('P32','FIELDVALUE("new","Weight")'));
      const written=unzipSync(b.serializeForSave());
      assert.ok(Buffer.from(written[path]).toString().includes(source));
      assert.match(Buffer.from(written[data]).toString(),/keep:stamp="original"/u);
    } finally {b.close()}
  }finally{origin.close()}
});

test('MS-XLSX 2.3.6.1.3 rich errors require typed fields and never mask unrelated caches',async()=>{
  const {resolveRichError}=await installed('growth.document.xlsx/dist/engine/xlsxRuntime/spreadsheet/metadata.js');
  const legacy={kind:'error',code:'#VALUE!'};
  const key=(key,value,valueType='integer')=>({key,valueType,value});
  const resolve=(type,extra=[],content=legacy,kind='_error')=>resolveRichError(content,
    {richValue:{type:kind,entries:[key('errorType',type),...extra]}});
  for(const [type,code] of [[4,'#NAME?'],[9,'#CONNECT!'],[10,'#BLOCKED!'],[11,'#UNKNOWN!'],
    [13,'#CALC!'],[14,'#BUSY!'],[19,'#TIMEOUT!']]){
    assert.equal(resolve(type).code,code);
    assert.equal(resolve(type,[key('errorType',type)]),legacy);
    assert.equal(resolve(type,[key('subType','1','string')]),legacy);
  }
  assert.equal(resolve(17,[key('targetValue',{kind:'richValueReference',index:0},'richValueReference')]).code,'#BUSY!');
  assert.equal(resolve(17,[key('targetValue',0)]),legacy);
  assert.equal(resolve(12,[key('field','abc','string')]).code,'#FIELD!');
  assert.deepEqual(resolve(8,[key('rwOffset',2),key('colOffset',0),key('subType',1)]),
    {kind:'error',code:'#SPILL!',fallbackCode:'#VALUE!',errorType:8,propagated:false,propagatedPresent:false,spill:{rows:3,columns:1},subType:1});
  assert.equal(resolve(8,[key('propagated',true,'boolean')]).code,'#SPILL!');
  assert.equal(resolve(13).propagatedPresent,false);
  assert.equal(resolve(13,[key('propagated',false,'boolean')]).propagatedPresent,true);
  for(const n of [8,12,17,18,99,'13']) assert.equal(resolve(n),legacy);
  for(const entries of [[key('rwOffset',2)],[key('propagated',1)],[key('rwOffset',-1),key('colOffset',0)],
    [key('rwOffset',0),key('colOffset',16384)],[key('rwOffset',1048576),key('colOffset',0)]])
    assert.equal(resolve(8,entries),legacy);
  assert.equal(resolve(13,[],legacy,'_entity'),legacy);
  for(const cache of [{kind:'number',value:2},{kind:'error',code:'#REF!'},{kind:'formulaString',value:'#VALUE!'}])
    assert.equal(resolve(13,[],cache),cache);
});

test('B14 grouped ranges, entire axes and shared formulas use the scalar result position only',()=>{
  const s=blank(name,options);
  try {
    batch(s,{kind:'sheet.setRange',sheet,startCell:'B3',values:[[27,42],[13,1],[33,4],[18,7]]},
      formula('G4','((B3:B6))'),formula('H4','B:B'),formula('C12','(3:3)'),formula('I1','$B:$B'),
      formula('J4','($B$3:$B$6)',{kind:'shared',range:'J4:J8',sharedIndex:0}));
    for (const changed of [false,true]) {
      if (changed) batch(s,set('B4',22),set('C3',65));
      roundTrip(s,t=>{
        const value=changed?22:13;
        assert.deepEqual(values(t,'G4 H4 C12 I1 J4 J5 J6 J7 J8'),
          [value,value,changed?65:42,0,value,33,18,'#VALUE!','#VALUE!']);
        const preview=t.readWorkbookView({view:'formula-preview',sheet,cell:'G4',formula:'(B3:B6)',args:['B3:B6']});
        assert.equal(preview.result.value,String(value));
        assert.equal(preview.args[0].value,'{27 ; '+value+' ; 33 ; 18}');
      });
    }
  } finally {s.close();}
});

// Limit the producer-specific repair to real evidence from the External file.
// The name of this fixture is immaterial. Other CLI inputs may be older
// versions where the workbook has already been through another editor.
for (const file of process.argv.slice(2)) {
  const data=unzipSync(readFileSync(file)),path='xl/worksheets/sheet2.xml';
  const xml=Buffer.from(data[path]).toString();
  const match='<c r="E10"><f t="array" ref="E10">_xlfn.SEQUENCE(3,1,50,10)</f><v>50</v></c>';
  if (!xml.includes(match) || !Buffer.from(data['docProps/app.xml']??[]).toString().includes('External')) continue;
  test('B13 an actual blocker with unchanged cached error restores cm, forwarded errors and fixed arrays do not',()=>{
    const direct=match.replace('r="E10"','r="E10" t="e"').replace('>50</v>','>#SPILL!</v>');
    for (const [label,cell,source,expected] of [
      ['cached',direct,xml,'dynamicArray'],
      ['no consumer',direct,xml.replaceAll('_xlfn.ANCHORARRAY(E10)','E10'),'array'],
      ['unblocked single',match.replace('ref="E10"','ref="E10:E10"').replace('3,1,50,10','1,1,50,10'),xml,'array'],
      ['error argument',direct.replace('3,1,50,10','A11,1,50,10'),
        xml.replace(/(<row r="11"[^>]*>)/,'$1<c r="A11" t="e"><v>#SPILL!</v></c>'),'array'],
    ]){
      const input=source.replace(match,cell);
      assert.ok(input.includes(cell));
      if(label==='error argument')assert.ok(input.includes('r="A11" t="e"'));
      const s=open(name,zipSync({...data,[path]:Buffer.from(input)}),options);
      try {
        assert.equal(read(s,'E10',second).formula.kind,'array');
        recalc(s);
        if(label==='error argument') {
          assert.equal(read(s,'E10',second).value,'#SPILL!');
          assert.equal(s.readWorkbookView({view:'formulaAudit',sheet:second,cell:'E10'}).spill.proposed.blocked,false);
        }
        roundTrip(s,(b,bytes)=>{
          const f=read(b,'E10',second).formula;
          assert.equal(f.kind,expected,label);
          if(bytes && expected==='dynamicArray') {
            assert.equal(f.dynamicMetadata.sourceUri,'{bdbb8cdc-fa1e-496e-a857-3c3f30c029c3}');
            assert.equal(read(b,'E10',second).value,'#SPILL!');
          }
        });
        s.undo();
        assert.equal(read(s,'E10',second).formula.kind,'array');
      } finally {s.close();}
    }
  });
}

test('A resolved branch cannot replace the stored result of an unavailable branch',()=>{
  const part='xl/worksheets/sheet1.xml',build=blank(name,options);
  const cached=['#NAME?',true,42,'vendor result'];
  const fallback=['_xludf.TEMP(1)','ISERROR(_xludf.TEMP(2))','_xludf.MEASURE(3)','_xludf.TEXTRESULT(4)'];
  const refs=['B1','C1','D1','E1'];
  const unknown=fallback.map(fn=>'IF(A1=0,0,'+fn+')');
  let data;
  try{
    batch(build,set('A1',1),...['#NAME?','TRUE','42','"vendor result"'].map((v,i)=>formula(refs[i],'IF(A1=0,0,'+v+')')),
      formula('F1','D1+1'));
    const files=unzipSync(build.serialize());
    let xml=Buffer.from(files[part]).toString();
    for(const [i,r]of refs.entries()){
      const old=read(build,r).formula.text;
      assert.ok(xml.includes('<f>'+old+'</f>'),old);
      xml=xml.replace('<f>'+old+'</f>','<f>'+unknown[i]+'</f>');
    }
    assert.ok(xml.includes('<v>42</v>'));
    files[part]=Buffer.from(xml.replace('<v>42</v>','<v>42.000</v>'));
    data=Buffer.from(zipSync(files));
  }finally{build.close()}
  const verify=(doc,bytes)=>{
    if(bytes)assert.ok(Buffer.from(unzipSync(bytes)[part]).toString().includes('<v>42.000</v>'));
    assert.deepEqual(values(doc,'B1 C1 D1 E1 F1'),[...cached,43]);
    for(const [i,r]of refs.entries()){
      const c=read(doc,r);
      assert.equal(c.formula.text,unknown[i]);
      assert.equal(c.resultSource,'part-cache',r);
      assert.equal(c.calculationIssue.state,'cached',r);
    }
  };
  const t=open(name,data,options);
  try{
    verify(t);assert.deepEqual(Buffer.from(t.serialize()),data);
    t.apply(set('A1',0));
    assert.deepEqual(values(t,'B1 C1 D1 E1 F1'),[0,0,0,0,1]);
    for(const ref of refs)assert.equal(read(t,ref).calculationIssue,undefined);
    recalc(t);t.apply(set('A1',1));verify(t);
    assert.ok(t.undo());assert.deepEqual(values(t,'B1 C1 D1 E1 F1'),[0,0,0,0,1]);
    assert.ok(t.redo());verify(t);
    roundTrip(t,verify);
    t.apply(set('A1',0));
    t.apply(formula('D1','IF(A1=0,77,_xludf.OTHER(1))'));
    t.apply(set('A1',1));
    assert.equal(read(t,'D1').value,77);
    assert.notEqual(read(t,'D1').resultSource,'part-cache');
  }finally{t.close()}
});
