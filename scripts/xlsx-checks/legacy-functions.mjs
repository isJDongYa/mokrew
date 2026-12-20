import { documentCheck } from '../document-check.mjs';
import assert from 'node:assert/strict';
import {test,after} from 'node:test';
import {writeFileSync} from 'node:fs';
import {unzipSync,zipSync,strFromU8,strToU8} from 'fflate';
import {blank,open,sheet,set,formula,batch,range,read,recalc,round,sha} from '../xlsx-function-roundtrip.mjs';

const checkFiles = documentCheck('xlsx', 'legacy-functions');

const file='legacy-functions.xlsx',part='xl/worksheets/sheet1.xml';
const options={preview:false,formulaEnvironment:{locale:'zh-CN'}};
const num='#NUM!',div='#DIV/0!',bad='#VALUE!',na='#N/A';
const rows=[];
const args255=Array(255).fill(1).join(',');
const delta='1000000000000000,1000000000000001';
function add(name,args,start,first,change,second,examples){
  const expr=value=>name+'('+value+')';
  const checks=[...examples,['',bad],[args.replace(/A1(?::[AB][23])?/u,'1/0'),div]];
  assert.equal(new Set(checks.map(([v])=>v)).size,checks.length,name+' repeated input');
  rows.push({name,expr:expr(args),start,first,change,second,examples:checks.map(([v,target])=>[expr(v),target])});
}
// All targets are analytic or independently high-precision constants. No
// expected values come from evaluating a related function in the workbook.
add('BETADIST','A1,1,2',.5,.75,.25,.4375,[
  ['0,1,2',0],['1,2,1',1],['2,1,2,,4',.75],['3,2,1,2,4',.25],['1e-50,2,1',1e-100],
  ['0,1,1,0,0',num],['1,0,2',num],['1,2,-1',num],['2,1,1',num],['1,1',bad],['1,1,1,1,1,1',bad]]);
add('BETAINV','A1,1,2',.5,1-Math.SQRT1_2,.75,.5,[
  ['.5,1,2,-4.5,7.3',-1.043860018001261],['.5,1,2,,2.3',.6736544032709407],
  ['1e-100,2,1',1e-50],['.5,1,1,-1E308,1E308',0],['0,1,1',num],['1,1,1',num],
  ['.1,0,1',num],['.1,1,0',num],['.5,1,1,3,1',num],['1,1',bad]]);
add('BINOMDIST','A1,4,.5,TRUE',1,5/16,2,11/16,[
  ['2.9,4.9,.5,FALSE',6/16],['0,4,0,FALSE',1],['4,4,1,FALSE',1],['2,4,1,TRUE',0],
  ['0,0,.7,TRUE',1],['0,100,.5,FALSE',2**-100],['-1,4,.5,TRUE',num],['5,4,.5,TRUE',num],
  ['1,4,2,FALSE',num],['1,4,.4',bad],['1,4,.5,"x"',bad]]);
add('CEILING','A1,2',-4.3,-4,4.3,6,[
  ['-4.3,-2',-6],['4.3,-2',num],['.14,.01',.14],['.140001,.01',.15],['-2.5,-2',-4],['0,2',0],
  ['1,0',0],['1E300,1E-100',1e300],['"x",1',bad],['1',bad]]);
add('CHIDIST','A1,2',2,Math.exp(-1),4,Math.exp(-2),[
  ['400,2',1.3838965267367375e-87],['2,2.9',Math.exp(-1)],['0,1',1],['1e10,1e10',.49999811936805484],
  ['1,10000000001',num],['-1,2',num],['2,0',num],['2',bad]]);
add('CHIINV','A1,2',.25,-2*Math.log(.25),.5,-2*Math.log(.5),[
  ['1e-100,2',200*Math.LN10],['.5,2.9',2*Math.LN2],['1,2',0],['0,2',num],['1.1,2',num],
  ['.5,0',num],['.5,1e10',num],['.5',bad]]);
add('CHITEST','A1:B2,E1:F2',2,1,6,.004677734981047266,[
  ['{10,20;20,10},{15,15;15,15}',.009823274507519248],['{1,2},{0,2}',div],['{2,1},{-1,1}',num],
  ['{2,2},{2,2,2}',na],['{2;2},{2;2}',1],['1,1',na],['1',bad]]);
add('CONFIDENCE','A1,2,4',.05,1.9599639845400542,.5,.6744897501960817,[
  ['.05,2,4.9',1.9599639845400542],['.05,1,1',1.9599639845400542],['2e-60,1,1',16.39727821271871],
  ['0,1,1',num],['1,1,1',num],['.05,0,1',num],['.05,1,0',num],['.05,1',bad]]);
add('COVAR','A1:A2,B1:B2',1,.5,3,-.5,[
  ['{1,2,3},{2,4,6}',4/3],['{1,2,3},{6,4,2}',-4/3],['{1,"x",3},{2,4,6}',2],
  ['{1,2},{1,2,3}',na],['{"x","y"},{2,3}',div],['{2},{3}',0],
  ['{'+delta+'},{'+delta+'}',.25],['1',bad]]);
add('CRITBINOM','6,.5,A1',.75,4,.5,3,[
  ['4.9,.5,.3125',1],['4,.5,.31250001',2],['0,.5,.7',0],['100,.5,1-2^-53',89],['53,.5,1-2^-53',52],
  ['-1,.5,.5',num],['2,0,.5',num],['2,1,.5',num],['2,.5,0',num],['2,.5,1',num],['2,.5',bad]]);
add('EXPONDIST','A1,2,TRUE',0,0,.5,1-Math.exp(-1),[
  ['0,2,FALSE',2],['1,2,FALSE',2*Math.exp(-2)],['1e-100,3,TRUE',3e-100],
  ['-1,1,TRUE',num],['1,0,FALSE',num],['1,1',bad],['"x",1,FALSE',bad]]);
add('FDIST','A1,2,2',1,.5,3,.25,[
  ['0,2,2',1],['2,3,5',.23262391800007856],['3,2.9,2.2',.25],['1e300,1,1',6.3661977236758134e-151],
  ['1,0,2',num],['1,1,1e10',num],['-1,2,2',num],['1,2',bad]]);
add('FINV','A1,2,2',.5,1,.25,3,[
  ['1e-100,2,2',1e100],['.25,2.9,2.4',3],['1,2,2',0],['0,2,2',num],['1.1,2,2',num],
  ['.5,0,2',num],['.5,2,1e10',num],['.5,2',bad]]);
add('FLOOR','A1,2',-4.3,-6,4.3,4,[
  ['-4.3,-2',-4],['4.3,-2',num],['.29,.01',.29],['-.29,-.01',-.29],['.289999,.01',.28],
  ['-.14,.01',-.14],['0,2',0],['1E300,1E-100',1e300],['"x",1',bad],['1',bad]]);
add('FTEST','A1:A2,B1:B2',1,.5903344706017331,0,1,[
  ['{1,2,3},{3,2,1}',1],['{1,1},{1,2}',div],['{1},{1,2}',div],['{1,2},{1,2,"x"}',1],
  ['{'+delta+'},{1,2}',1],['{1E200,2E200},{1E200,2E200}',1],['{1,2}',bad]]);
add('GAMMADIST','A1,1,2,TRUE',0,0,2,1-Math.exp(-1),[
  ['2,1,2,FALSE',Math.exp(-1)/2],['10,9,2,TRUE',.06809363472184855],['0,2,1,FALSE',0],
  ['1e-50,2,1,TRUE',5e-101],['-1,1,2,TRUE',num],['1,0,1,TRUE',num],['1,1,0,FALSE',num],['1,1,1',bad]]);
add('GAMMAINV','A1,1,2',.5,2*Math.LN2,.75,4*Math.LN2,[
  ['.068,9,2',9.997129967472659],['1E-100,1,2',2e-100],['0,1,1',0],['1,1,1',num],
  ['-.1,1,1',num],['.5,1,0',num],['.5,-1,1',num],['1,1',bad]]);
add('HYPGEOMDIST','A1,2,2,4',0,1/6,1,2/3,[
  ['1.9,4.5,8.9,20.9',.3632610939112487],['2,2,4,4',1],['0,2,0,4',num],['0,2,3,4',num],
  ['2,1,3,4',num],['1,5,2,4',num],['0,0,1,4',num],['1,2,3',bad]]);
add('LOGINV','A1,0,1',.5,1,.975,Math.exp(1.9599639845400542),[
  ['1e-60,0,1',Math.exp(-16.39727821271871)],['.5,1,2',Math.E],['0,1,1',num],['1,1,1',num],
  ['.5,0,0',num],['.5,1000,1',num],['.5,0',bad]]);
add('LOGNORMDIST','A1,0,1',1,.5,2,.7558914042144173,[
  ['1,1,1',.15865525393145705],['1,10,1',7.619853024160526e-24],['0,0,1',num],['1,0,0',num],
  ['1,0',bad],['1,0,1,TRUE',bad]]);
add('MODE','A1,2,1',1,1,2,2,[
  ['{4,2,2,4}',4],['{1,2,3}',na],['{1,"2",2,TRUE}',na],['{0,0,4}',0],['"2",TRUE,2',2],
  ['"x",1',bad],[args255,1],[args255+',1',bad]]);
add('NEGBINOMDIST','A1,2,.5',0,.25,2,.1875,[
  ['6.9,10.8,.5',.0763702392578125],['0,1,.2',.2],['0,1,0',num],['0,1,1',num],
  ['-1,1,.5',num],['1,0,.5',num],['1,1',bad],['1,1,.5,TRUE',bad]]);
add('NORM.INV','A1,2,3',.5,2,.975,2+3*1.9599639845400542,[
  ['1e-60,0,1',-16.39727821271871],['0,0,1',num],['1,0,1',num],['.5,1,0',num],['.5,1',bad],['.5,"x",1',bad]]);
add('NORMDIST','A1,0,1,TRUE',0,.5,-1,.15865525393145705,[
  ['0,0,2,FALSE',1/(2*Math.sqrt(2*Math.PI))],['10,0,1,FALSE',7.694598626706419e-23],
  ['-30,0,1,TRUE',4.906713927148187e-198],['1,0,-1,TRUE',num],['1,0,1',bad],['1,0,1,"x"',bad]]);
add('NORMSDIST','A1',0,.5,-1,.15865525393145705,[
  ['-10',7.619853024160526e-24],['-30',4.906713927148187e-198],['1',.841344746068543],['"x"',bad],['1,TRUE',bad]]);
add('NORMSINV','A1',.5,0,.975,1.9599639845400542,[
  ['1e-60',-16.39727821271871],['.025',-1.9599639845400542],['0',num],['1',num],['-1',num],['"x"',bad],['1,1',bad]]);
add('PERCENTILE','{1,2,3,4},A1',.3,1.9,1,4,[
  ['{3,1,5},0',1],['{2,2,2},.5',2],['{1,"x",5},.25',2],['{1,3},1.1',num],
  ['{1,2},-.1',num],['B9:B10,.5',num],['{1,3},"x"',bad],['{1}',bad]]);
add('PERCENTRANK','{1,2,3,4},A1',2,.333,3,.666,[
  ['{12,6,7,9,3,8},4',.066],['{1,2,3,4},2,2',.33],['{1,2,3,4},2,',.333],['{1,2,2,4},2',.333],
  ['{1,2,3},0',na],['{1,2,3},4',na],['{1,2,3},3',1],['{1,2},1,0',num],['B9:B10,1',num],['1',bad]]);
add('POISSON','A1,1,FALSE',0,Math.exp(-1),2,Math.exp(-1)/2,[
  ['2.9,5,TRUE',.12465201948308114],['0,0,FALSE',1],['1,0,FALSE',0],['2,0,TRUE',1],
  ['0,200,TRUE',Math.exp(-200)],['-1,2,TRUE',num],['0,-1,TRUE',num],['1,2',bad]]);
add('QUARTILE','{1,2,4,7,8,9,10,12},A1',1,3.5,2,7.5,[
  ['{2,4,6},0',2],['{2,4,6},4',6],['{2,4,6},3.9',5],['{2,4},-1',num],['{2,4},5',num],
  ['B9:B10,1',num],['{1,2}',bad]]);
add('RANK','A1,{3,1,3,2}',3,1,2,3,[
  ['2,{3,1,3,2},1',2],['3,{3,1,3,2},-1',3],['4,{1,2}',na],['1,{3,1,"2",TRUE},0',2],
  ['1,{1,2},',2],['1,{1,2},"x"',bad],['1',bad]]);
for(const [name,sample,sd] of [['STDEV',true,true],['STDEVP',false,true],['VAR',true,false],['VARP',false,false]]){
  const target=variance=>sd?Math.sqrt(variance):variance;
  const two=target(sample ? .5 : .25);
  add(name,'A1,2,3',1,target(sample?1:2/3),2,target(sample?1/3:2/9),[
    ['1',sample?div:0],['1,2',two],['TRUE,"2"',two],['{1,2,"4",TRUE}',two],['B9:B10',div],
    [delta,two],['1E308,1E308',0],['1E200,-1E200',sd?Math.sqrt(sample?2:1)*1e200:num],
    ['1E-200,-1E-200',sd?Math.sqrt(sample?2:1)*1e-200:0],['"x",1',bad],[args255,0],[args255+',1',bad]]);
}
add('TDIST','A1,1,1',0,.5,1,.25,[
  ['1,1.9,2.9',.5],['1,1,1.9',.25],['1,2,1',.21132486540518712],['1,1E10,1',.1586552539435556],
  ['1e100,1,2',6.366197723675814e-101],['-1,2,1',num],['1,0,2',num],['1,2,3',num],['1,2',bad]]);
add('TINV','A1,1',.5,1,1,0,[
  ['.05,10',2.2281388519862747],['.5,1.8',1],['1e-100,1',6.366197723675813e99],['0,1',num],['1.1,1',num],
  ['.2,0',num],['.5',bad]]);
add('TTEST','A1:A3,B1:B3,2,1',1,.15672595728843218,2,.24952122561354362,[
  ['{1,2,3},{2,4,8},1,1',.07836297864421609],['{1,2,3},{2,4,8},2.9,2.9',.22412238564949704],
  ['{1,2,3},{2,4,8},2,3',.2663472837351423],['{1,2},{1,2,3},1,1',na],
  ['{1,2,3},{2,3,4},2,1',div],['{1,2},{1,2},3,1',num],['{1,2},{1,2},1,4',num],['1,2,3',bad]]);
add('WEIBULL','A1,2,1,TRUE',0,0,1,1-Math.exp(-1),[
  ['1,2,1,FALSE',2*Math.exp(-1)],['0,1,2,FALSE',.5],['1e-50,2,1,TRUE',1e-100],
  ['-1,1,1,TRUE',num],['1,0,1,TRUE',num],['1,1,0,TRUE',num],['1,1,1',bad]]);
add('ZTEST','{1,2,3},A1',1,.0416322583317752,2,.5,[
  ['{1,2,3},1.5',.19323811538561633],['{1,2,3},1,',.0416322583317752],['{1,2,3},2,3',.5],
  ['{1,2,3},3',.9583677416682248],['B9:B10,1',na],['{1},1',div],['{1},1,2',.5],
  ['{1,2},2,0',num],['{1,2},2,-1',num],['{1,1},1',div],['1',bad]]);

assert.equal(new Set(rows.map(row=>row.name)).size,40);
const report={names:rows.map(row=>row.name),examples:rows.reduce((n,r)=>n+r.examples.length,0),cases:[],sources:[]};
const query=(s,scope,cell)=>s.readWorkbookView({view:'xlsx-agent-ast',selector:{scope,sheetId:sheet,cell}}).xlsx.items;
const stored=(name,text)=>name==='NORM.INV'?'_xlfn.'+text:text;
const digests=result=>result.outputs.map(({mode,sha256})=>({mode,sha256}));
for(const strict of [false,true])for(const {name,expr,start,first,change,second,examples} of rows){
  test((strict?'Strict ':'Transitional ')+name,()=>{
    const s=blank(file,options);
    const texts=[expr,...examples.map(([text])=>text)];
    const formulas=texts.map((text,i)=>['D'+(i+1),stored(name,text)]);
    const record={name,strict,formulas,expected:examples.map(e=>e[1]),states:[]};
    try{
      if(strict)s.apply({kind:'document.setConformance',conformance:'strict'});
      batch(s,range('A1',[[start,2],[2,name==='CHITEST'?2:4],[3,8]]),range('E1',[[2,2],[2,2]]),
        ...texts.map((text,i)=>formula(formulas[i][0],text)));
      for(const [index,[a,expected]] of [[start,first],[change,second],[start,first]].entries()){
        if(index)s.apply(set('A1',a));
        const checks=formulas.map(([ref,text],i)=>[ref,text,i?examples[i-1][1]:expected]);
        const result=round(s,file,options,checks,t=>{
          const state=t.state();
          assert.equal(t.ast().workbook.conformance,strict?'strict':'transitional');
          assert.equal(read(t,'A1').value,a);
          assert.ok(query(t,'precedents','D1').some(p=>p.sheetId===sheet&&p.left===1&&p.top===1));
          assert.ok(query(t,'dependents','A1').some(p=>p.sheetId===sheet&&p.cell==='D1'&&p.direct));
          for(const [ref,text,target] of checks){
            const c=read(t,ref);
            if(t!==s)assert.equal(c.resultSource,'part-cache',text);
            if(typeof target==='number')assert.ok(Math.abs(c.value-target)<=Math.abs(target)*1e-11,
              text+' expected '+target+', got '+c.value);
          }
          assert.deepEqual(t.state(),state);
        });
        record.states.push({a,expected,values:result.values,outputs:digests(result)});
      }
      assert.notEqual(record.states[0].values[0],record.states[1].values[0]);
      assert.deepEqual(record.states[0].values,record.states[2].values);
      report.cases.push(record);
    }finally{s.close()}
  });
}

// Even when defaults coincide, never rebind the imported name to its modern
// counterpart. The two calls can differ in arity, tail, domain or tie policy.
const comparisons=[
  ['BETAINV(1,1,1)',num,'BETA.INV(1,1,1)',1],
  ['BETADIST(A1,1,2)',.75,'BETA.DIST(A1,1,2,FALSE)',1,.4375,1.5],
  ['NEGBINOMDIST(0,2,1)',num,'NEGBINOM.DIST(0,2,1,FALSE)',1],
  ['HYPGEOMDIST(1,2,2,4)',2/3,'HYPGEOM.DIST(1,2,2,4,TRUE)',5/6],
  ['LOGNORMDIST(1,0,1)',.5,'LOGNORM.DIST(1,0,1,FALSE)',1/Math.sqrt(2*Math.PI)],
  ['NORMSDIST(0)',.5,'NORM.S.DIST(0,FALSE)',1/Math.sqrt(2*Math.PI)],
  ['NORMINV(A1,0,1)',0,'NORM.INV(A1,0,1)',0,-.6744897501960817,-.6744897501960817],
  ['FDIST(3,2,2)',.25,'F.DIST(3,2,2,TRUE)',.75],
  ['FINV(.25,2,2)',3,'F.INV(.25,2,2)',1/3],
  ['CHIDIST(2,2)',Math.exp(-1),'CHISQ.DIST(2,2,TRUE)',1-Math.exp(-1)],
  ['CHIINV(.25,2)',-2*Math.log(.25),'CHISQ.INV(.25,2)',-2*Math.log(.75)],
  ['CEILING(-4.3,-2)',-6,'CEILING.PRECISE(-4.3,-2)',-4],
  ['FLOOR(-4.3,-2)',-4,'FLOOR.PRECISE(-4.3,-2)',-6],
  ['TDIST(1,1,1)',.25,'T.DIST(1,1,TRUE)',.75],
  ['TINV(.5,1)',1,'T.INV(.5,1)',0],
  ['PERCENTILE({1,2,3},0)',1,'PERCENTILE.EXC({1,2,3},0)',num],
  ['QUARTILE({1,2,3},0)',1,'QUARTILE.EXC({1,2,3},0)',num],
  ['PERCENTRANK({1,2,3},1)',0,'PERCENTRANK.EXC({1,2,3},1)',.25],
  ['RANK(2,{2,2,1})',1,'RANK.AVG(2,{2,2,1})',1.5],
  ['COVAR({1,2},{1,2})',.25,'COVARIANCE.S({1,2},{1,2})',.5],
  ['CONFIDENCE(.05,1,1)',1.9599639845400542,'CONFIDENCE.T(.05,1,1)',div],
];
for(const legacy of [false,true])test('paired names, original ZIP and disposable External copy, plain='+legacy,()=>{
  const s=blank(file,options);
  let source;
  const checks=changed=>comparisons.flatMap(([a,v,b,w,v2=v,w2=w],i)=>[
    ['D'+(i+1),a,changed?v2:v],['E'+(i+1),legacy?b:'_xlfn.'+b,changed?w2:w],
  ]);
  try{
    batch(s,set('A1',.5),...checks(false).map(([ref,text])=>formula(ref,text.replace('_xlfn.',''))));
    recalc(s);
    const parts=unzipSync(s.compile({mode:'full'}).bytes);
    const xml=strFromU8(parts[part]);
    assert.equal(xml.match(/_xlfn\./gu)?.length,comparisons.length);
    if(legacy)parts[part]=strToU8(xml.replaceAll('_xlfn.',''));
    source=zipSync(parts,{mtime:new Date(2026,11,16)});
  }finally{s.close()}
  const before=sha(source),doc=open(file,source,options),runs=[];
  try{
    for(const [i,a] of [.5,.25,.5].entries()){
      if(i)doc.apply(set('A1',a));
      const data=checks(i===1);
      const result=round(doc,file,options,data);
      const copies=[];
      for(const mode of ['incremental','full']){
        const exported=doc.compile({mode,target:'compatible-copy',acceptFormulaTextChange:true});
        const copy=open(file,exported.bytes,options);
        try{
          recalc(copy);
          const stored=data.map(([ref,text,target])=>{
            const actual=read(copy,ref);
            if(typeof target==='number')assert.ok(Math.abs(actual.value-target)<=Math.abs(target)*1e-11,text);
            else assert.equal(actual.value,target,text);
            assert.equal(read(doc,ref).formula.text,text);
            return [ref,actual.formula.text,actual.value];
          });
          copies.push({mode,sha256:sha(exported.bytes),stored});
        }finally{copy.close()}
      }
      runs.push({a,data,outputs:digests(result),copies});
    }
    assert.equal(sha(source),before);
    report.sources.push({legacy,before,runs});
  }finally{doc.close()}
});
after(()=>{
  assert.equal(report.cases.length,80);
  assert.equal(report.sources.length,2);
  writeFileSync(checkFiles.output + '/report.json',JSON.stringify(report,null,2)+'\n');
});
