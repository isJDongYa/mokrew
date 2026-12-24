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
// 02, groups 14–16. All formulas are evaluated in process using a private
// in-memory workbook. No add-ins, scripts, URLs or data sources are invoked.
import assert from 'node:assert/strict';
import {after,test} from 'node:test';
import {writeFileSync} from 'node:fs';
import {strFromU8,strToU8,unzipSync,zipSync} from 'fflate';
import {Socket} from 'node:net';
import childProcess from 'node:child_process';
import {syncBuiltinESMExports} from 'node:module';
import {batch,blank,formula,open,range,read,recalc,roundMatrices,set,sheet} from '../xlsx-function-roundtrip.mjs';

import {join} from 'node:path';
import {documentCheck,installed} from '../document-check.mjs';

const {xlsxStoredFormulaText}=await installed('document/dist/xlsx/formula-language.js');
const {output}=documentCheck('xlsx','extra-functions');
const attempts={};
function stored(formula) {
  const expression=xlsxStoredFormulaText(formula);
  assert.notEqual(expression,formula,'Expected the extension namespace on '+formula);
  return expression;
}
const settings={preview:false},file='extensions.xlsx',report={};
const bad='#VALUE!',num='#NUM!',na='#N/A',div='#DIV/0!',ref='#REF!';
const install=(s,cases)=>batch(s,...cases.map(([r,expr])=>formula(r,expr)));
const run=(s,cases,matrices,extra,options=settings)=>roundMatrices(s,file,options,cases,matrices,extra);
// A PY reference is valid only with a workbook relationship to a script
// collection. An inert placeholder avoids placing executable content in tests.
function withScript(){
  const template=blank(file,settings);
  const z=unzipSync(template.save());
  template.close();
  const add=(part,end,value)=>{
    const xml=strFromU8(z[part]);
    assert.ok(xml.includes(end));
    z[part]=strToU8(xml.replace(end,value+end));
  };
  add('xl/_rels/workbook.xml.rels','</Relationships>',
    '<Relationship Id="rScripts" Type="http://schemas.microsoft.com/office/2023/09/relationships/Python" Target="placeholder.xml"/>');
  add('[Content_Types].xml','</Types>','<Override PartName="/xl/placeholder.xml" ContentType="application/vnd.ms-excel.python+xml"/>');
  z['xl/placeholder.xml']=strToU8('<p:python xmlns:p="http://schemas.microsoft.com/office/spreadsheetml/2023/python">'+
    '<p:pythonScripts><p:pythonScript><p:code>INERT_PLACEHOLDER</p:code></p:pythonScript></p:pythonScripts></p:python>');
  return open(file,zipSync(z),settings);
}
function scenario(name,fn,create=()=>blank(file,settings)){
  test(name,t=>{
    const deny=()=>{throw new Error('Unexpected external operation')};
    const guards=[t.mock.method(Socket.prototype,'connect',deny),t.mock.method(globalThis,'fetch',deny),
      ...['exec','execSync','execFile','execFileSync','spawn','spawnSync','fork'].map(k=>t.mock.method(childProcess,k,deny))];
    syncBuiltinESMExports();
    let s;
    try{s=create();fn(s)}finally{
      attempts[name]=guards.reduce((count,guard)=>count+guard.mock.callCount(),0);
      s?.close();
      t.mock.restoreAll();
      syncBuiltinESMExports();
    }
    for(const g of guards)assert.equal(g.mock.callCount(),0);
  });
}
const column=(items,letter='G')=>items.map(([expr,value],i)=>[letter+(i+1),expr,value]);
const trace=(s,cell)=>s.readWorkbookView({view:'xlsx-agent-ast',selector:{scope:'calculation',sheetId:sheet,cell}}).xlsx;

scenario('EUROCONVERT rates, signs, precision, significant digits and source changes',s=>{
  // Council Regulation (EC) No 2866/98 Art. 1. Expected values are literal.
  const rates=[['EUR',1,1],['BEF',40.3399,40],['LUF',40.3399,40],['DEM',1.95583,1.96],
    ['ESP',166.386,166],['FRF',6.55957,6.56],['IEP',0.787564,0.79],['ITL',1936.27,1936],
    ['NLG',2.20371,2.2],['ATS',13.7603,13.76],['PTE',200.482,200],['FIM',5.94573,5.95],
    ['GRD',340.75,341],['SIT',239.64,239.64]];
  const cases=column([
    ...rates.flatMap(([code,rate,rounded])=>[
      ['EUROCONVERT(1,"EUR","'+code+'",TRUE)',rate],['EUROCONVERT(1,"EUR","'+code+'")',rounded],
      ['EUROCONVERT('+rate+',"'+code+'","EUR")',1]]),
    ['EUROCONVERT(1.2,"DEM","EUR")',0.61],['EUROCONVERT(1,"FRF","EUR",TRUE,3)',0.152],
    ['EUROCONVERT(1,"FRF","EUR",FALSE,3)',0.15],['EUROCONVERT(1,"FRF","DEM",TRUE,3)',0.29728616],
    ['EUROCONVERT(-1,"fRf","dem",TRUE,3)',-0.29728616],['EUROCONVERT(0,"DEM","EUR")',0],
    ['EUROCONVERT(1.2345,"ITL","ITL")',1.2345],['EUROCONVERT(1,"DEM","EUR",,3)',0.51],
    ['EUROCONVERT(1,"USD","EUR")',bad],['EUROCONVERT(1,"EUR","XYZ")',bad],
    ['EUROCONVERT(1,"EUR","DEM",TRUE,2)',bad],['EUROCONVERT(1,"EUR","DEM",TRUE,3.5)',bad],
    ['EUROCONVERT(1,"DEM")',bad],['EUROCONVERT(1,"DEM","EUR",TRUE,3,0)',bad],
    ['EUROCONVERT(1/0,"DEM","EUR")',div],['EUROCONVERT("x","DEM","EUR")',bad],
  ]);
  install(s,cases);
  report.euro=run(s,cases);
});

scenario('local XML and URI encoding; absolute paths, attribute values, declared arrays, refusal boundaries',s=>{
  const cases=column([
    ['ENCODEURL("中国 a&b!?")','%E4%B8%AD%E5%9B%BD%20a%26b%21%3F'],
    ['ENCODEURL("A-z_9~./()#%")','A-z_9~.%2F%28%29%23%25'],['ENCODEURL("")',''],
    ['ENCODEURL("📊")','%F0%9F%93%8A'],['ENCODEURL(1/0)',div],['ENCODEURL(1,2)',bad],
    ['ENCODEURL(REPT(" ",10923))',bad],['LEN(ENCODEURL(REPT(" ",10922)))',32766],
    ['_xlfn.FILTERXML("<r><n>19</n></r>","/r/n")',19],
    ['_xlfn.FILTERXML("<r><n k=""b"">x</n></r>","//n/@k")','b'],
    ['_xlfn.FILTERXML("<r><n>1</n><n>3</n></r>","/r/n[2]")',3],
    ['_xlfn.FILTERXML("<r><n>1</n><n>3</n></r>","//n")',1],
    ['_xlfn.FILTERXML("<x>1</y>","/x")',bad],['_xlfn.FILTERXML("<r/>","/x")',bad],
    ['_xlfn.FILTERXML("<!DOCTYPE r><r/>","/r")',bad],
    ['_xlfn.FILTERXML("<r xmlns=""urn:local""><a/></r>","//a")',bad],
    ['_xlfn.FILTERXML("<r/>","//r[0]")',bad],['_xlfn.FILTERXML(NA(),"/n")',na],
    ['_xlfn.FILTERXML("<r/>")',bad],
  ]);
  install(s,cases);
  report.xml=run(s,cases);
  const xml='<r><n>1</n><n>3</n><n>tail</n></r>';
  const expr='_xlfn.FILTERXML(A1,"//n")';
  batch(s,set('A1',xml),{...set('C1',null),formula:{kind:'dynamicArray',range:'C1:C3',text:expr}});
  report.xmlUpdates=[[[1],[3],['tail']],[[42],[7],['text']],[[1],[3],['tail']]].map((matrix,i)=>{
    if(i)s.apply(set('A1',i===1?'<r><n>42</n><n>7</n><n>text</n></r>':xml));
    return run(s,[['C1',expr,matrix[0][0]]],{C1:matrix});
  });
});

scenario('blocked external operations, preserved literal syntax, caches and dependent diagnostics',s=>{
  const formulas=[
    "CALL(A1)",
    "REGISTER.ID(\"test\",A1)",
    "_xlfn.WEBSERVICE(A1)",
    "DDE(\"sample\",\"test\",A1)",
    "_xlfn.LONGTEXT(\"hello\",\"world\")",
    "_xlfn.PQSOURCE(01234567-89ab-cdef-0123-456789abcdef)",
    "_xlfn._xlws.PY(0,1,A1)",
    "_xlfn.PYTHON_STR(A1)",
    "_xlfn.PYTHON_TYPE(A1)",
    "_xlfn.PYTHON_TYPENAME(A1)",
    "_xlfn.QUERYSTRING(\"key\",A1)"
  ];
  const cases=formulas.flatMap((expr,i)=>[
    ['D'+(i+1),expr,21+i],['E'+(i+1),'IFERROR(D'+(i+1)+',33)',null],['F'+(i+1),expr,null],
  ]);
  batch(s,set('A1','sample'),...cases.map(([r,e,value])=>({...formula(r,e),value})));
  const check=t=>{
    for(const [r,expr] of cases){
      const n=Number(r.slice(1));
      const name=formulas[n-1].replace(/^(_xlfn\.)?(_xlws\.)?/u,'').split('(')[0];
      const issue=read(t,r).calculationIssue;
      assert.equal(issue?.state,r.startsWith('D')?'cached':'pending',r+' '+expr);
      assert.equal(issue.name,name);
      assert.equal(issue.code,name==='LONGTEXT'?'#NAME?':'#BLOCKED!');
      if(r.startsWith('E'))assert.equal(issue.dependency,'Sheet1!D'+n);
      else if(name!=='LONGTEXT')assert.deepEqual(read(t,r).providers,[{name,source:'blocked',status:'disabled',network:false}]);
    }
  };
  const stages=[[],[set('J1','unrelated')],[set('A1','other')],[set('A1','sample')]];
  report.offline=stages.map(commands=>{
    if(commands.length)batch(s,...commands);
    const verified=run(s,cases,{},check);
    return {...verified,commands,diagnostics:cases.map(([r])=>[r,read(s,r).calculationIssue]),
      providers:formulas.map((_,i)=>read(s,'D'+(i+1)).providers??[])};
  });
},withScript);

scenario('MS-XLSX longtext-params and externally evaluated operand boundaries are never executed',s=>{
  const literals=n=>'_xlfn.LONGTEXT('+Array(n).fill('"a"').join(',')+')';
  const limit=n=>'_xlfn.LONGTEXT('+[...Array(16).fill('"'+'x'.repeat(255)+'"'),'"'+'y'.repeat(n-4080)+'"'].join(',')+')';
  const rows=[[literals(1),null],[literals(2),2],[literals(17),17],[literals(18),null],['_xlfn.LONGTEXT(A1,"b")',null],
    [limit(4095),4095],[limit(4096),4096]];
  const cases=column([
    ...rows.map(([expr])=>[expr,null]),
    ['_xlfn._xlws.PY(0,0)',null],['_xlfn._xlws.PY(0,1,'+Array(252).fill('0').join(',')+')',null],
    ['_xlfn.QUERYSTRING('+Array(127).fill('"k",A1').join(',')+')',null],
    ['_xlfn.PQSOURCE("legacy")',null],['_xlfn.QUERYSTRING("legacy")',null],
    ['CALL("test","sample","type",A1)',null],['REGISTER.ID("test","sample","type")',null],
  ]);
  install(s,cases);
  const verified=run(s,cases,{},t=>{
    for(const [i,[r]] of cases.entries())assert.equal(read(t,r).calculationIssue?.code,i<rows.length?'#NAME?':'#BLOCKED!',r);
  });
  const syntax=rows.map(([,characters],i)=>{
    const solver=trace(s,'G'+(i+1)).solver;
    assert.equal(solver?.reason,characters===null?'invalid-literals':'syntax-only');
    assert.equal(solver.characters,characters??undefined);
    return solver;
  });
  report.grammar={...verified,syntax};
},withScript);

scenario('missing script collection fails closed in both compilers',s=>{
  s.apply(formula('C1','_xlfn._xlws.PY(0,0)'));
  recalc(s);
  assert.equal(read(s,'C1').calculationIssue?.code,'#BLOCKED!');
  for(const mode of ['incremental','full'])assert.throws(()=>s.compile({mode}),/no Python script collection/u);
  report.unboundPython='refused';
});

scenario('anchor reference follows movement of the spill boundary, blocker, shrink and recovery',s=>{
  const expression='_xlfn.SEQUENCE(D1)';
  const sum='SUM(_xlfn.ANCHORARRAY(A1))';
  const invalid='SUM(_xlfn.ANCHORARRAY(D1))';
  batch(s,set('D1',2),set('A3','occupied'),formula('A1',expression),formula('B1',sum),formula('C1',invalid));
  report.anchor=[[2,3],[4,ref],[4,10],[1,1],[2,3]].map(([height,total],i)=>{
    if(i===2)s.apply(set('A3',null));
    else if(i)s.apply(set('D1',height));
    const blocked=total===ref;
    const values=blocked?[['#SPILL!']]:Array.from({length:height},(_,j)=>[j+1]);
    return run(s,[['A1',expression,values[0][0]],['B1',sum,total],['C1',invalid,ref]],{A1:values},t=>{
      assert.equal(read(t,'A1').formula.range,blocked||height===1?'A1':'A1:A'+height);
      if(blocked)assert.equal(read(t,'A3').value,'occupied');
      if(i>=3)assert.equal(read(t,'A3').value,null);
    });
  });
});

scenario('book name is derived from the environment and sheet names follow workbook changes',s=>{
  const book=stored('BOOKNAME()');
  const list=stored('SHEETSNAME()');
  const vertical=stored('SHEETSNAME(,1)');
  const local=stored('SHEETSNAME(B9)');
  const external=stored('SHEETSNAME(,0,"other.xlsx")');
  batch(s,{kind:'workbook.addSheet',name:'Other'},formula('A1',book),formula('B1',list),formula('E1',vertical),
    formula('F1',local),formula('G1',external));
  report.names=['Sheet1','North','Sheet1'].map((name,i)=>{
    if(i)s.apply({kind:'workbook.renameSheet',sheetId:sheet,name});
    return run(s,[['A1',book,na],['B1',list,name],['E1',vertical,name],['F1',local,name],['G1',external,na]],
      {B1:[[name,'Other']],E1:[[name],['Other']]});
  });
  let bytes=s.compile({mode:'incremental'}).bytes;
  report.path=['books/one.xlsx','reports/二.xlsx','books/one.xlsx'].map(documentPath=>{
    const options={...settings,formulaEnvironment:{documentPath}};
    const copy=open(file,bytes,options);
    try{
      const verified=run(copy,[['A1',book,documentPath.split('/')[1]]],{},undefined,options);
      bytes=copy.compile({mode:'incremental'}).bytes;
      return {documentPath,...verified};
    }finally{copy.close()}
  });
});

scenario('ECMA signed ceiling, USDOLLAR examples, local decimal, Chinese and array boundaries',s=>{
  const cases=column([
    ['ECMA.CEILING(4.3,2)',6],['ECMA.CEILING(4.3,-2)',num],['ECMA.CEILING(-4.3,2)',-4],
    ['ECMA.CEILING(-4.3,-2)',-6],['ECMA.CEILING(-2.5,1)',-2],['ECMA.CEILING(1,0)',0],
    ['ECMA.CEILING(0.14,0.01)',0.14],['ECMA.CEILING(0.140001,0.01)',0.15],
    ['ECMA.CEILING(1)',bad],['ECMA.CEILING(1/0,1)',div],
    ['USDOLLAR(1234.567)','$1,234.57'],['USDOLLAR(1234.567,-2)','$1,200'],
    ['USDOLLAR(-1234.567,4)','($1,234.5670)'],['USDOLLAR(0,0)','$0'],['USDOLLAR("bad")',bad],
    ['RMB(1234.56,2)','￥1,234.56'],['RMB(-1234.567)','￥-1,234.57'],['RMB(1234.567,-2)','￥1,200'],
    ['RMB(1/0)',div],['NUMBERSTRING(0,1)','○'],['NUMBERSTRING(0,2)','零'],
    ['NUMBERSTRING(1234,2)','壹仟贰佰叁拾肆'],['NUMBERSTRING(100010001,1)','一亿○一万○一'],
    ['NUMBERSTRING(10100,2)','壹万零壹佰'],['NUMBERSTRING(123,3)','一二三'],
    ['NUMBERSTRING(-1,1)',num],['NUMBERSTRING(1,0)',num],['NUMBERSTRING(1E16,3)',num],
    [stored('ROUNDBANK(2.5,0)'),2],[stored('ROUNDBANK(-3.5,0)'),-4],[stored('ROUNDBANK(1.225,2)'),1.22],
    [stored('ROUNDBANK(1.235,2)'),1.24],[stored('ROUNDBANK(250,-2)'),200],[stored('ROUNDBANK(350,-2)'),400],
    [stored('ROUNDBANK(1/0,0)'),div],[stored('ROUNDBANK(2)'),bad],
    [stored('SUBSTITUTES("a.b",".","-")'),'a-b'],[stored('SUBSTITUTES("ababa",{"a","b"},{"x","y"})'),'xyxyx'],
    [stored('SUBSTITUTES("ababa",{"a","b"},{"x","y"},2)'),'abxya'],
    [stored('SUBSTITUTES("x","x","y",0)'),bad],[stored('SUBSTITUTES("abc",{"a","b"},{"x","y","z"})'),bad],
    [stored('SUBSTITUTES(REPT("x",20000),"x","yy")'),bad],
    [stored('REGEXP("ab123","[0-9]+")'),'123'],[stored('REGEXP("ab123","[a-z]+",1)'),true],
    [stored('REGEXP("ab123","abc",1)'),false],[stored('REGEXP("ab123","abc")'),na],
    [stored('REGEXP("ab123cd456","[0-9]+",2,"x")'),'abxcdx'],[stored('REGEXP("ab","(",0)'),na],
    [stored('REGEXP("ab","a",4)'),bad],[stored('REGEXP("a12b3","[0-9]+",3)'),'12'],
    [stored('REPTARRAY(42,1)'),42],[stored('REPTARRAY(1,0)'),bad],[stored('REPTARRAY(1,-1)'),bad],
    [stored('REPTARRAY(1,1048577)'),num],[stored('REPTARRAY(1/0,1)'),div],
    [stored('REPTARRAY({1,2;3,4},2,2)'),1],
  ]);
  install(s,cases);
  report.local=run(s,cases,{G50:[['12','3']],G56:[[1,2,1,2],[3,4,3,4],[1,2,1,2],[3,4,3,4]]});
});

scenario('local input changes and restoration without reauthoring the formulas',s=>{
  const a=[1,'A 12','1.96','A%2012','12','A-12','一',2.5,2];
  const b=[2,'B 34','3.91','B%2034','34','B-34','二',3.5,4];
  report.updates=[a,b,a].map(([n,label,eur,escaped,match,sub,digits,half,rounded],i)=>{
    batch(s,range('A1',[[n,label,half]]));
    const cases=column([
      ['EUROCONVERT(A1,"EUR","DEM")',Number(eur)],['ENCODEURL(B1)',escaped],
      ['ECMA.CEILING(C1,1)',Math.ceil(half)],['NUMBERSTRING(A1,1)',digits],
      [stored('REGEXP(B1,"[0-9]+")'),match],[stored('SUBSTITUTES(B1," ","-")'),sub],
      [stored('ROUNDBANK(C1,0)'),rounded],['USDOLLAR(A1)','$'+n+'.00'],['RMB(A1)','￥'+n+'.00'],
      [stored('REPTARRAY(B1,A1,2)'),label],
    ]);
    if(!i)install(s,cases);
    return run(s,cases,{G10:Array.from({length:n},()=>[label,label])},t=>{
      if(n===1)assert.equal(read(t,'G11').value,null);
    });
  });
});

after(()=>{
  assert.equal(Object.keys(report).length,11);
  report.externalOperations=attempts;
  assert.equal(Object.keys(attempts).length,9);
  assert.ok(Object.values(attempts).every(count=>count===0));
  writeFileSync(join(output,'report.json'),JSON.stringify(report,null,2)+'\n');
});
