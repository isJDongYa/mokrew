// P1 §18.17.7, MS-XLSX §2.2.3 and the named Microsoft function articles.
// Run against a built tree. Inputs and legacy workbooks are made in memory.
import assert from 'node:assert/strict';
import {test,after} from 'node:test';
import {resolve} from 'node:path';
import {pathToFileURL} from 'node:url';
import {writeFileSync} from 'node:fs';
import {createHash} from 'node:crypto';
import {unzipSync,zipSync,strFromU8,strToU8} from 'fflate';
const session=resolve(process.env.MOKREW_DOCUMENT_TREE??'dist/tree','node_modules/@mokrew/growth.document.xlsx/dist/engine/xlsxRuntime/session.js');
const {createEmptyXlsxDocumentSession:blank,createXlsxDocumentSession:open}=await import(pathToFileURL(session));
const options={preview:false,clock:{now:()=>new Date(2026,11,13,12)},random:()=>.5,formulaEnvironment:{locale:'zh-CN'}};
const file='math.xlsx',sheet='workbook:sheet:1',part='xl/worksheets/sheet1.xml';
const set=(cell,value)=>({kind:'sheet.setCell',sheet,cell,value});
const formula=(cell,text,range)=>({...set(cell,null),formula:range?{kind:'array',text,range}:{kind:'normal',text}});
const range=(startCell,values)=>({kind:'sheet.setRange',sheet,startCell,values});
const batch=(s,...commands)=>s.apply({kind:'document.batch',commands});
const read=(s,cell)=>s.readWorkbookView({view:'xlsx-agent-ast',selector:{scope:'cell',sheetId:sheet,cell}}).xlsx.cell;
const recalc=s=>s.apply({kind:'workbook.recalculate'});
const [output]=process.argv.slice(2);
const report={cases:[],arrays:[],copies:[]};
const num='#NUM!',bad='#VALUE!',zero='#DIV/0!',na='#N/A';
const future=new Set(('ACOT ACOTH AGGREGATE ARABIC BASE CEILING.MATH CEILING.PRECISE COMBINA COT COTH CSC CSCH DECIMAL '+
  'FLOOR.MATH FLOOR.PRECISE MUNIT RANDARRAY SEC SECH').split(' '));
// PERCENTOF is a local catalog spelling, outside the 159 names in §2.2.3.
const spelling=(name,expr)=>future.has(name)||name==='PERCENTOF'?expr.replace(name+'(','_xlfn.'+name+'('):expr;
const csc=1/Math.sinh(1),coth=1/Math.tanh(1),sech=1/Math.cosh(1);
const cases=[
  // Name, formula, A1, initial result, replacement A1, new result, edge pairs.
  ['ACOT','ACOT(A1)',1,Math.PI/4,-1,3*Math.PI/4,['ACOT(0)',Math.PI/2],['ACOT("bad")',bad]],
  ['ACOTH','ACOTH(A1)',2,Math.log(3)/2,-2,-Math.log(3)/2,['ACOTH(1)',num],['ACOTH(-0.5)',num],['ACOTH("bad")',bad]],
  ['AGGREGATE','AGGREGATE(14,6,A1:A3,2)',1,2,4,3,['AGGREGATE(13,0,{2;2;9})',2],['AGGREGATE(13,0,{1;2;3})',na],
    ['AGGREGATE(9,,{1;2;3})',6],['AGGREGATE(9,6,{2;#N/A;3})',5],['AGGREGATE(9,0,{2;#N/A;3})',na],
    ['AGGREGATE(14,6,A1:A3)',bad],['AGGREGATE(9,8,A1:A3)',bad]],
  ['ARABIC','ARABIC(A1)',' XIV ',14,'-xiv',-14,['ARABIC("")',0],['ARABIC("mxmvii")',1997],
    ['ARABIC("-")',bad],['ARABIC("abc")',bad],['ARABIC(42)',bad],['ARABIC(REPT("M",255))',255000],['ARABIC(REPT("M",256))',bad]],
  ['BASE','BASE(A1,16,4)',15,'000F',255,'00FF',['BASE(10,2)','1010'],['BASE(35.8,36.5)','Z'],
    ['BASE(-1,2)',num],['BASE(2^53,2)',num],['BASE(1,1)',num],['BASE(1,37)',num],['BASE(1,10,256)',num],['BASE("bad",2)',bad]],
  ['CEILING.MATH','CEILING.MATH(A1)',-2.1,-2,2.1,3,['CEILING.MATH(-2.1,,1)',-3],['CEILING.MATH(-2.1,-2,1)',-4],
    ['CEILING.MATH(0.14,0.01)',0.14],['CEILING.MATH(2,0)',0],['CEILING.MATH("bad")',bad]],
  ['CEILING.PRECISE','CEILING.PRECISE(A1,-2)',-2.1,-2,2.1,4,['CEILING.PRECISE(-2.5)',-2],['CEILING.PRECISE(5,0)',0],['CEILING.PRECISE("bad")',bad]],
  ['COMBINA','COMBINA(A1,2)',3,6,4,10,['COMBINA(3,0)',1],['COMBINA(4.9,3.8)',20],['COMBINA(1,8)',1],['COMBINA(-2,1)',num],
    ['COMBINA(0,1)',num],['COMBINA(1000,3)',167167000],['COMBINA(1000,1000)',num],['COMBINA("x",2)',bad]],
  ['COT','COT(A1)',Math.PI/4,1,-Math.PI/4,-1,['COT(0)',zero],['COT(2^27)',num],['COT("x")',bad]],
  ['COTH','COTH(A1)',1,coth,-1,-coth,['COTH(0)',zero],['COTH(-2^27)',num],['COTH("x")',bad]],
  ['CSC','CSC(A1)',Math.PI/2,1,-Math.PI/2,-1,['CSC(0)',zero],['CSC(2^27)',num],['CSC("x")',bad]],
  ['CSCH','CSCH(A1)',1,csc,-1,-csc,['CSCH(0)',zero],['CSCH(2^27)',num],['CSCH("x")',bad]],
  ['DECIMAL','DECIMAL(A1,16)','ff',255,'A0',160,['DECIMAL("1010",2)',10],['DECIMAL("z",36)',35],
    ['DECIMAL("2",2)',num],['DECIMAL("1",37)',num],['DECIMAL(REPT("0",256),2)',num],['DECIMAL("1","x")',bad]],
  ['FLOOR.MATH','FLOOR.MATH(A1)',-2.1,-3,2.1,2,['FLOOR.MATH(-2.1,,1)',-2],['FLOOR.MATH(-2.1,-2,1)',-2],
    ['FLOOR.MATH(0.3,0.1)',0.3],['FLOOR.MATH(2,0)',0],['FLOOR.MATH("bad")',bad]],
  ['FLOOR.PRECISE','FLOOR.PRECISE(A1,-2)',-2.1,-4,2.1,2,['FLOOR.PRECISE(-2.5)',-3],['FLOOR.PRECISE(5,0)',0],['FLOOR.PRECISE("bad")',bad]],
  ['GCD','GCD(A1:A2)',6,2,9,1,['GCD(8,12)',4],['GCD(0,0)',0],['GCD(24.5,36.3)',12],['GCD(-0.5,2)',num],['GCD(2^53,2)',num],['GCD("x",3)',bad]],
  ['ISO.CEILING','ISO.CEILING(A1)',-1.5,-1,4.3,5,['ISO.CEILING(0.14,0.01)',0.14],['ISO.CEILING(-4.3,-2)',-4],['ISO.CEILING(2,0)',0],['ISO.CEILING("x")',bad]],
  ['LCM','LCM(A1:A3)',2,6,4,12,['LCM(6,9)',18],['LCM(0,6)',0],['LCM(24.99,36.45)',72],
    ['LCM(-0.5,4)',num],['LCM(2^52,3)',num],['LCM("x",3)',bad]],
  ['MDETERM','MDETERM(A1:A1)',2,2,-4,-4,['MDETERM({1,2;3,4})',-2],['MDETERM({1,2,3;4,5,6;7,8,9})',0],
    ['MDETERM({1E200,0,0,0;0,1E200,0,0;0,0,1E-200,0;0,0,0,1E-200})',1],['MDETERM({0,1;1,0})',-1],
    ['MDETERM({1,2})',bad],['MDETERM({1,2;3,#N/A})',na],['MDETERM({1,"x";3,4})',bad]],
  ['MINVERSE','MINVERSE(A1:A1)',2,.5,-4,-.25,['MINVERSE({1,2,3;4,5,6;7,8,9})',num],['MINVERSE({1,2})',bad],
    ['MINVERSE({1,2;3,#N/A})',na],['MINVERSE({0})',num],['MINVERSE({1,"x";3,4})',bad]],
  ['MMULT','MMULT(A1:A1,{3})',2,6,-4,-12,['MMULT({1,2},{3,4})',bad],['MMULT({1,#N/A},{3;4})',na],
    ['MMULT({1,"x"},{3;4})',bad],['MMULT({1E16,1,-1E16},{1;1;1})',1]],
  ['MULTINOMIAL','MULTINOMIAL(A1:A3)',1,60,2,210,['MULTINOMIAL(2)',1],['MULTINOMIAL(2,3,4)',1260],
    ['MULTINOMIAL(-1,2)',num],['MULTINOMIAL(1000,1000)',num],['MULTINOMIAL("x",1)',bad]],
  ['MUNIT','SUM(MUNIT(A1))',3,3,1,1,['INDEX(MUNIT(3),2,2)',1],['MUNIT(0)',bad],['MUNIT(-1)',bad]],
  ['PERCENTOF','PERCENTOF(A1,A2:A3)',2,.4,4,.8,['PERCENTOF(2,4)',.5],['PERCENTOF({1,2},{3;7})',.3],
    ['PERCENTOF(1,0)',zero],['PERCENTOF({1,#N/A},2)',na],['PERCENTOF(1E300,1E-200)',num]],
  ['PI','PI()*A1',1,Math.PI,2,2*Math.PI,['PI()',Math.PI],['PI(1)',bad]],
  ['RAND','RAND()*A1',1,.5,3,1.5,['RAND()',.5],['RAND(1)',bad]],
  ['RANDARRAY','SUM(RANDARRAY(A1,2,1,5,TRUE))',2,12,3,18,['RANDARRAY()',.5],['SUM(RANDARRAY(2,1,5,5,TRUE))',10],
    ['RANDARRAY(0,1)',bad],['RANDARRAY(1,1,3,2)',bad],['RANDARRAY(1,1,-1E308,1E308)',0]],
  ['RANDBETWEEN','RANDBETWEEN(1,A1)',5,3,9,5,['RANDBETWEEN(5,5)',5],['RANDBETWEEN(-2,2)',0],
    ['RANDBETWEEN(-1E308,1E308)',0],['RANDBETWEEN(2,1)',num],['RANDBETWEEN("bad",3)',bad]],
  ['SEC','SEC(A1)',0,1,Math.PI,-1,['SEC(2^27)',num],['SEC("bad")',bad]],
  ['SECH','SECH(A1)',0,1,1,sech,['SECH(-2^27)',num],['SECH("bad")',bad]],
  ['SERIESSUM','SERIESSUM(A1,0,1,{1,2,3})',2,17,-1,2,['SERIESSUM(2,1,1,{1,2,3})',34],
    ['SERIESSUM(1,1,1,{1E16,1,-1E16})',1],['SERIESSUM(2,0,1,{1,"x"})',bad],['SERIESSUM(2,1,1,{1,#N/A})',na]],
  ['SUBTOTAL','SUBTOTAL(9,A1:A3)',1,6,4,9,['SUBTOTAL(0,A2:A3)',num],['SUBTOTAL(112,A2:A3)',num],
    ['SUBTOTAL(1,A2:A3)',2.5],['SUBTOTAL(2,A2:A3)',2],['SUBTOTAL(106,A2:A3)',6]],
  ['SUMIF','SUMIF(B1:B3,"a",A1)',1,4,4,7,['SUMIF(A2:A3,">2")',3],['SUMIF(B2:B3,"?",A2:A3)',5],
    ['SUMIF(B2:B3,"~*",A2:A3)',0],['SUMIF(B2:B3,"a*",A2:A3)',3]],
  ['SUMIFS','SUMIFS(A1:A3,B1:B3,"a",A1:A3,">1")',1,3,4,7,['SUMIFS(A2:A3,B2:B3,"a")',3],
    ['SUMIFS(A2,B2:B3,"a")',3],['SUMIFS(A2:A3,B2:B3,"a",B2:B3)',bad],['SUMIFS(A2:A3,B2:B3,"*",B2,"b")',bad]],
  ['SUMPRODUCT','SUMPRODUCT(A1:A3,A1:A3)',1,14,4,29,['SUMPRODUCT({2,3},{4,5})',23],
    ['SUMPRODUCT({2,"x",TRUE},{4,5,6})',8],['SUMPRODUCT({2,3},{4;5})',num],['SUMPRODUCT({2,#N/A})',na],['SUMPRODUCT({1E16,1,-1E16})',1]],
  ['SUMX2MY2','SUMX2MY2(A1:A1,{2})',1,-3,3,5,['SUMX2MY2({2,3,9,1,8,7,5},{6,5,11,7,5,4,4})',-55]],
  ['SUMX2PY2','SUMX2PY2(A1:A1,{2})',1,5,3,13],
  ['SUMXMY2','SUMXMY2(A1:A1,{2})',1,1,4,4],
];
for(const row of cases.slice(-3)){
  const name=row[0],i=['SUMX2MY2','SUMX2PY2','SUMXMY2'].indexOf(name);
  row.push([name+'({2,3,9;1,8,7},{6,5,11;7,5,4})',[-64,480,78][i]],
    [name+'({0,2,"x",TRUE},{3,4,2,5})',[-21,29,13][i]],[name+'({1,2},{1})',na],[name+'({1,#N/A},{2,3})',na]);
}

const sha=bytes=>createHash('sha256').update(bytes).digest('hex');
function same(c,expected,label){
  const type=typeof expected==='number'?'number':expected.startsWith('#')?'error':'formulaString';
  assert.equal(c?.valueKind,type,label+' type');
  if(type==='number')assert.ok(Number.isFinite(c.value)&&Math.abs(c.value-expected)<=1e-10*Math.max(1,Math.abs(expected)),
    label+' expected '+expected+' got '+c.value);
  else assert.equal(c.value,expected,label);
  return c.value;
}
function xmlChecks(bytes,formulas) {
  const xml=strFromU8(unzipSync(bytes)[part]);
  for(const [cell,expr] of formulas){
    const encoded=expr.replaceAll('&','&amp;').replaceAll('<','&lt;').replaceAll('>','&gt;');
    const match=xml.match(new RegExp('<(?:\\w+:)?c\\b[^>]*\\br="'+cell+'"[^>]*>\\s*<(?:\\w+:)?f(?: [^>]*)?>([^<]*)<'));
    assert.equal(match?.[1]?.replaceAll('&quot;','"'),encoded,cell+' encoded formula');
  }
}
function round(s,formulas,verify,settings={}){
  const outputs=[];
  for(const mode of ['incremental','full']){
    const {bytes,report:r}=s.compile({mode,...settings});
    if(mode==='incremental'&&!settings.target)assert.deepEqual(r.unplanned,[]);
    if(formulas)xmlChecks(bytes,formulas);
    const t=open(file,bytes,options);
    try{
      const results=verify(t);
      recalc(t);
      assert.deepEqual(verify(t),results);
      outputs.push({mode,sha256:sha(bytes),results});
    }finally{t.close()}
  }
  return outputs;
}
for(const [name,expr,initial,first,edited,second,...edges] of cases)test(name+' inputs, boundary values, dependency and OOXML',()=>{
  const s=blank(file,options);
  const input=[expr,...edges.map(([f])=>f)];
  const formulas=input.map((f,i)=>['D'+(i+1),spelling(name,f)]);
  const record={name,initial,edited,formulas,edges:edges.map(([,v])=>v),states:[]};
  function verify(t,expected){
    return formulas.map(([address,text],index)=>{
      const c=read(t,address);
      assert.equal(c?.formula?.text,text,address+' '+expr);
      return same(c,index?edges[index-1][1]:expected,text);
    });
  }
  try{
    batch(s,range('A1',[[initial,'a'],[2,'b'],[3,'a']]),...input.map((f,i)=>formula('D'+(i+1),f)));
    for(const [i,[a,expected]] of [[initial,first],[edited,second],[initial,first]].entries()){
      if(i)s.apply(set('A1',a));
      recalc(s);
      const values=verify(s,expected);
      const outputs=round(s,formulas,t=>verify(t,expected));
      record.states.push({a,expected,values,outputs});
    }
    report.cases.push(record);
  }finally{s.close()}
});



for(const [name,kind,expr,initial,edited] of [
  ['MINVERSE','array','MINVERSE(A1:B2)',[[1,-1],[-1,2]],[[.5,-.5],[-.5,1.5]]],
  ['MMULT','array','MMULT(A1:B2,A1:B2)',[[5,3],[3,2]],[[10,4],[4,2]]],
  ['MUNIT','dynamicArray','MUNIT(A1)',[[1,0],[0,1]],[[1,0,0],[0,1,0],[0,0,1]]],
  ['RANDARRAY','array','RANDARRAY(2,2,0,A1)',[[1,1],[1,1]],[[1.5,1.5],[1.5,1.5]]],
  ['RANDARRAY','dynamicArray','RANDARRAY(A1,2,0,A1)',[[1,1],[1,1]],[[1.5,1.5],[1.5,1.5],[1.5,1.5]]],
])test(name+' '+kind+' checks full rectangle and empty margin',()=>{
  const s=blank(file,options),text=spelling(name,expr);
  const record={name,kind,text,states:[]};
  try{
    batch(s,range('A1',[[2,1],[1,1]]),{...set('D1',null),formula:{kind,text:expr,range:'D1:E2'}});
    for(const [i,expected] of [initial,edited,initial].entries()){
      if(i)s.apply(set('A1',i===1?3:2));
      recalc(s);
      const verify=t=>{
        const anchor=read(t,'D1').formula;
        assert.equal(anchor.kind,kind);
        assert.equal(anchor.text,text);
        assert.equal(anchor.range,'D1:'+'DEF'[expected[0].length-1]+expected.length);
        for(let r=0;r<=3;r++)for(let c=0;c<=3;c++){
          const cell='DEFG'[c]+(r+1),v=read(t,cell);
          if(r<expected.length&&c<expected[r].length)same(v,expected[r][c],cell);
          else assert.equal(v?.value??null,null,cell+' must be outside the result');
        }
        return expected;
      };
      verify(s);
      record.states.push({expected,outputs:round(s,[['D1',text]],verify)});
    }
    report.arrays.push(record);
  }finally{s.close()}
});
test('aligned SUMIF and SUMIFS depend on the last cell of the expanded range',()=>{
  const s=blank(file,options);
  const inputs=[['D1','SUMIFS(A1,B1:B3,"a")'],['D2','SUMIF(B1:B3,"a",A1)'],['D3','SUMIFS(C1:C3,B1:B3,"a")']];
  try{
    batch(s,range('A1',[[1,'a',true],[2,'b',false],[3,'a',false]]),...inputs.map(([a,t])=>formula(a,t)));
    recalc(s);
    for(const [a,v] of [[3,4],[8,9],[3,4]]){
      if(read(s,'A3').value!==a)s.apply(set('A3',a));
      const verify=t=>inputs.map(([cell],i)=>same(read(t,cell),i===2?1:v,cell));
      verify(s);
      report.arrays.push({name:'SUMIF/SUMIFS',a,outputs:round(s,inputs,verify)});
    }
  }finally{s.close()}
});
test('SUBTOTAL and AGGREGATE distinguish hidden rows, filters and nested totals',()=>{
  const s=blank(file,options);
  const list=['SUBTOTAL(9,A1:A4)','SUBTOTAL(109,A1:A4)','AGGREGATE(9,0,A1:A4)','AGGREGATE(9,1,A1:A4)','AGGREGATE(9,4,A1:A4)'];
  try{
    batch(s,range('A1',[[1],[2],[3]]),formula('A4','SUBTOTAL(9,A1:A3)'),...list.map((f,i)=>formula('D'+(i+1),f)));
    recalc(s);
    s.apply({kind:'sheet.setRowProperties',sheetId:sheet,row:2,hidden:true});
    recalc(s);
    const inputs=list.map((f,i)=>['D'+(i+1),spelling('AGGREGATE',f)]);
    const verify=(t,values)=>inputs.map(([cell],i)=>same(read(t,cell),values[i],cell));
    verify(s,[6,4,6,4,12]);
    s.apply({kind:'sheet.setAutoFilterColumn',sheetId:sheet,reference:'A1:A3',columnId:0,criteria:{kind:'values',values:['2']}});
    recalc(s);
    const expected=[3,1,6,1,9];
    verify(s,expected);
    report.arrays.push({name:'SUBTOTAL/AGGREGATE',expected,outputs:round(s,inputs,t=>verify(t,expected))});
  }finally{s.close()}
});
test('MUNIT oversize result requests recalculation and avoids a nonstandard cached error',()=>{
  const s=blank(file,options);
  try{
    s.apply(formula('D1','MUNIT(1000000)'));recalc(s);
    same(read(s,'D1'),'#SPILL!','oversize');
    const outputs=[];
    for(const mode of ['incremental','full']){
      const {bytes}=s.compile({mode}),z=unzipSync(bytes);
      assert.ok(!strFromU8(z[part]).includes('#SPILL!'));
      assert.match(strFromU8(z['xl/workbook.xml']),/fullCalcOnLoad="(?:1|true)"/u);
      const t=open(file,bytes,options);
      try{
        assert.equal(read(t,'D1').formula.text,'_xlfn.MUNIT(1000000)');
        recalc(t);
        outputs.push({mode,sha256:sha(bytes),result:same(read(t,'D1'),'#SPILL!','oversize')});
      }finally{t.close()}
    }
    report.arrays.push({name:'MUNIT',oversize:true,outputs});
  }finally{s.close()}
});


for(const legacy of [false,true])test((legacy?'legacy':'authored')+' formula spelling survives neighboring edits and separate External export',()=>{
  const formulas=['AGGREGATE(13,0,{2;2;9})','COMBINA(3,2)','INDEX(MUNIT(3),2,2)','CEILING.PRECISE(-2.5,1)','ISO.CEILING(4.3)'];
  const names=['AGGREGATE','COMBINA','MUNIT','CEILING.PRECISE','ISO.CEILING'];
  const expected=[2,6,1,-2,5],addresses=formulas.map((_,i)=>'D'+(i+1));
  const author=blank(file,options);
  let input;
  try{
    batch(author,...formulas.map((f,i)=>formula(addresses[i],f)),formula('F1','"AGGREGATE(1)"'));
    recalc(author);
    input=author.compile({mode:'full'}).bytes;
    if(legacy){
      const z=unzipSync(input);
      z[part]=strToU8(strFromU8(z[part]).replaceAll('_xlfn.',''));
      input=zipSync(z,{mtime:new Date(2026,11,16)});
    }
  }finally{author.close()}
  const texts=formulas.map((f,i)=>[addresses[i],legacy?f:spelling(names[i],f)]);
  const verify=t=>{
    assert.equal(read(t,'F1').formula.text,'"AGGREGATE(1)"');
    return texts.map(([cell,expr],i)=>{
      assert.equal(read(t,cell).formula.text,expr);
      return same(read(t,cell),expected[i],cell);
    });
  };
  const s=open(file,input,options);
  try{
    verify(s);
    s.apply(set('H7',42));
    recalc(s);verify(s);
    const ordinary=round(s,texts,verify);
    const copies=round(s,undefined,t=>addresses.map((cell,i)=>{
      const c=read(t,cell);
      if(i<3)assert.notEqual(c.formula.text,texts[i][1]);
      return {formula:c.formula.text,value:same(c,expected[i],cell)};
    }),{target:'compatible-copy',acceptFormulaTextChange:true});
    verify(s);
    for(const mode of ['incremental','full'])xmlChecks(s.compile({mode}).bytes,texts);
    report.copies.push({legacy,input:sha(input),texts,ordinary,copies});
  }finally{s.close()}
});
test('255 arguments, one too many, and a single reference covering 256 numbers',()=>{
  const s=blank(file,options);
  const patterns=[['GCD','','1',1],['LCM','','1',1],['MULTINOMIAL','','0',1],['SUBTOTAL','9,','A1',254],
    ['SUMPRODUCT','','A1',1],['AGGREGATE','9,0,','A1',253],['SUMIFS','A1,','A1,1',1]];
  const inputs=patterns.flatMap(([name,prefix,arg,expected])=>[255,256].map(size=>{
    const length=Math.ceil((size-prefix.split(',').length+1)/arg.split(',').length);
    const expr=name+'('+prefix+Array(length).fill(arg).join(',')+')';
    return [expr,spelling(name,expr),size===255?expected:bad];
  }));
  for(const f of ['GCD(A1:A256)','LCM(A1:A256)','MULTINOMIAL(A1:A256)'])inputs.push([f,f,f.startsWith('LCM')?0:1]);
  try{
    batch(s,range('A1',Array.from({length:256},(_,i)=>[Number(i===0)])),...inputs.map(([f],i)=>formula('D'+(i+1),f)));
    recalc(s);
    const verify=t=>inputs.map(([,,v],i)=>same(read(t,'D'+(i+1)),v,'argument limit '+i));
    verify(s);
    report.arrays.push({name:'arity',inputs:patterns,outputs:round(s,inputs.map(([,f],i)=>['D'+(i+1),f]),verify)});
  }finally{s.close()}
});
test('SUMIF and SUMIFS retain cancellation residuals for matching values',()=>{
  const s=blank(file,options);
  const inputs=[['D1','SUMIF(B1:B3,1,A1:A3)'],['D2','SUMIFS(A1:A3,B1:B3,1)']];
  try{
    batch(s,range('A1',[[1e16,1],[1,1],[-1e16,1]]),...inputs.map(([c,f])=>formula(c,f)));
    recalc(s);
    const verify=t=>inputs.map(([cell])=>same(read(t,cell),1,cell));
    verify(s);
    report.arrays.push({name:'criteria summation',outputs:round(s,inputs,verify)});
  }finally{s.close()}
});
after(()=>{
  if(output)writeFileSync(output,JSON.stringify(report,null,2)+'\n');
});
