import { documentCheck } from '../document-check.mjs';
import assert from 'node:assert/strict';
import {test,after} from 'node:test';
import {writeFileSync} from 'node:fs';
import {unzipSync,zipSync,strFromU8,strToU8} from 'fflate';
import {blank,open,sheet,set,formula,batch,range,read,recalc,round,sha} from '../xlsx-function-roundtrip.mjs';

const checkFiles = documentCheck('xlsx', 'engineering-functions');
// Self-contained engineering fixtures. Independent values for Bessel, erf
// and complex functions were calculated with mpmath at 60 decimal places.

const file='engineering.xlsx', part='xl/worksheets/sheet1.xml', options={preview:false,formulaEnvironment:{locale:'zh-CN'}};
const project=(s,scope,cell)=>s.readWorkbookView({view:'xlsx-agent-ast',selector:{scope,sheetId:sheet,cell}}).xlsx;
const num='#NUM!',bad='#VALUE!',na='#N/A';
const extension=new Set('BITAND BITOR BITXOR BITLSHIFT BITRSHIFT ERF.PRECISE ERFC.PRECISE IMCOSH IMCOT IMCSC IMCSCH IMSEC IMSECH IMSINH IMTAN'.split(' '));
const rows=[];
function add(name,args,start,first,change,second,examples){
  const expr=value=>name+'('+value+')';
  const invalid=['',bad], propagate=[args.replace('A1','#N/A'),na];
  const data=[...examples,invalid,propagate].map(([a,expected])=>[expr(a),expected]);
  assert.equal(new Set(data.map(([text])=>text)).size,data.length,name+' repeated case');
  rows.push({name,expr:expr(args),start,first,change,second,examples:data});
}
for (const [name,a,b,one,fifth,high,special] of [
  ['BESSELI',1.2660658777520084,2.2795853023360673,.565159103992485,.023137792256107265,9.908078782703992e41,
    [['0,0',1],['0,3',0],['-1,1',-.565159103992485],['-5.6,0',46.73755129263727],['1000,0',num]]],
  ['BESSELJ',.7651976865579666,.22389077914123567,.4400505857449335,.014627861747899214,.02610580944772528,
    [['0,0',1],['0,2',0],['-1,1',-.4400505857449335],['-5.6,0',.02697088468511436],['16,0',-.1748990739836292],
     ['1E18,0',-4.934387036790141e-10],['1E-110,2',1.25e-221],['50,80',2.8051557721833452e-11]]],
  ['BESSELK',.42102443824070834,.11389387274953344,.6019072301972346,3.904137191875102,5.042417068756187e-45,
    [['0,0',num],['-1,1',num],['1E-125,2',2e250],['1E-125,3',num]]],
  ['BESSELY',.08825696421567696,.5103756726497451,-.7812128213002887,-4.989778875097248,-.0754301199237623,
    [['0,0',num],['-1,1',num],['16,0',.0958109970807124],['1E18,0',-6.270071914094411e-10]]],
])add(name,'A1,0',1,a,2,b,[['1,1.8',one],['2.345,5',fifth],['100,4',high],['1,-1',num],['"x",1',bad],
  ['1,"n"',bad],['1',bad],['1,1,2',bad],...special]);

// Two's-complement reference using BigInt fixed-width conversion, not the
// engine's number conversion or bit operations.
const bases={BIN:2,OCT:8,HEX:16,DEC:10};
const bits={BIN:10,OCT:30,HEX:40};
const word=(v,base)=>base==='DEC'?v:BigInt.asUintN(bits[base],BigInt(v)).toString(bases[base]).toUpperCase();
for(const from of Object.keys(bases))for(const to of Object.keys(bases)){
  if(from===to)continue;
  const n=from==='DEC'?bits[to]:to==='DEC'?bits[from]:Math.min(bits[from],bits[to]);
  const limit=2**(n-1), source=v=>JSON.stringify(word(v,from));
  const samples=[-limit,-1,0,1,limit-1].map(v=>[source(v),word(v,to)]);
  if(from==='DEC'||bits[from]>n)samples.push([source(limit),num],[source(-limit-1),num]);
  if(from==='DEC')samples.push(['2.9',word(2,to)],['-2.9',word(-2,to)],['"word"',bad]);
  else samples.push(['"00000000000"',num],[{BIN:'"2"',OCT:'"8"',HEX:'"G"'}[from],num],['"-1"',num]);
  if(from==='HEX')samples.push(['"fE"',word(254,to)]);
  if(to==='DEC')samples.push([source(2)+',1',bad]);
  else samples.push([source(5)+',',word(5,to)],[source(5)+',5.9',word(5,to).padStart(5,'0')],
    [source(5)+',10',word(5,to).padStart(10,'0')],[source(5)+',11',num],[source(5)+',0',num],
    [source(5)+',"bad"',bad],[source(42)+',1',num],[source(-1)+',1',word(-1,to)],[source(2)+',1,1',bad]);
  add(from+'2'+to,'A1',word(5,from),word(5,to),word(-1,from),word(-1,to),samples);
}

const max=2**48-1,top=2**47;
const bitErrors=[['-1,1',num],['1.25,1',num],['281474976710656,1',num],['"x",1',bad],['1,"x"',bad],['1',bad],['1,2,3',bad]];
for(const [name,first,second,hi,lo] of [['BITAND',2,3,top,0],['BITOR',7,3,max,max],['BITXOR',5,0,max-top,max]]){
  add(name,'A1,3',6,first,3,second,[...bitErrors,['1,-1',num],['1,2.5',num],['1,281474976710656',num],
    [max+','+top,hi],[top+','+(top-1),lo],['0,0',0]]);
}
for(const [name,sign] of [['BITLSHIFT',1],['BITRSHIFT',-1]]){
  add(name,'A1,2',12,sign===1?48:3,6,sign===1?24:1,[...bitErrors,['1,54',num],['1,-54',num],
    ['3,1.5',num],['8,-1.5',num],['0,53',0],['1,'+47*sign,top],['1,'+48*sign,num],
    [max+','+-53*sign,0],['12,-2',sign===1?3:48],[max+',0',max]]);
}

const conversions=[];
const convert=(v,a,b,target)=>conversions.push([v+',"'+a+'","'+b+'"',target]);
for(const [base,list] of [
  ['g',[[453.59237,'lbm'],[28.349523125,'ozm'],[14593.902937206364,'sg'],[1.66053906660e-21,'u'],[.06479891,'grain']]],
  ['lbm',[[100,'shweight cwt'],[112,'uk_cwt lcwt hweight'],[14,'stone'],[2000,'ton'],[2240,'uk_ton LTON brton']]],
  ['m',[[1e-10,'ang'],[.3048,'ft'],[.0254,'in'],[.9144,'yd'],[1609.344,'mi'],[1852,'Nmi'],[1.143,'ell'],
    [9460730472580800,'ly'],[3.085677581491367e16,'pc parsec'],[1609.3472186944373,'survey_mi']]],
  ['in',[[1/72,'Picapt Pica'],[1/6,'pica']]],
  ['sec',[[1,'s'],[60,'mn min'],[3600,'hr'],[86400,'day d'],[31557600,'yr']]],
  ['Pa',[[1,'P p'],[101325,'at atm'],[133.322387415,'mmHg'],[6894.75729316836,'psi'],[101325/760,'Torr']]],
  ['N',[[1e-5,'dy dyn'],[4.4482216152605,'lbf']]],
  ['J',[[1055.05585262,'BTU btu'],[4.184,'c'],[4.1868,'cal'],[1e-7,'e'],[1.602176634e-19,'ev eV'],
    [1.3558179483314,'flb'],[3600,'wh Wh'],[2684519.5376961725,'HPh hh']]],
  ['W',[[1,'w'],[745.6998715822702,'H hp h HP'],[735.49875,'PS']]],
  ['T',[[1e-4,'ga']]],
  ['l',[[1,'L lt'],[.001,'ml'],[.02,'AU_tbs'],[1.4147,'CZ_mass'],[.358,'CZ_mug'],[.015,'GB_tbs CA_tbs JP_tbs'],
    [4.54609,'imperial_gal uk_gal AU_gal CA_gal GB_gal'],[.0284130625,'imperial_oz AU_oz CA_oz GB_oz'],
    [.56826125,'imperial_pt AU_pt CA_pt GB_pt uk_pt'],[1.1365225,'imperial_qt uk_qt AU_qt CA_qt GB_qt'],[.2,'JP_cup'],
    [.25,'metric_cup AU_cup CA_cup NZ_cup'],[.005,'metric_tsp tspm AU_tsp CA_tsp JP_tsp GB_tsp'],
    [3.785411784,'gal US_gal'],[.946352946,'qt US_qt'],[.473176473,'pt us_pt US_pt'],[.2365882365,'cup US_cup'],
    [.0295735295625,'oz US_oz'],[.01478676478125,'tbs US_tbs'],[.00492892159375,'tsp US_tsp'],[158.987294928,'barrel'],
    [35.23907016688,'bushel'],[2831.6846592,'GRT regton'],[1132.67386368,'MTON']]],
  ['m2',[[4046.8564224,'uk_acre'],[4046.872609874252,'us_acre'],[100,'ar'],[10000,'ha'],[2500,'Morgen'],[1e6,'km^2 km2']]],
  ['m^3',[[1e-6,'cm^3 cm3'],[1e-9,'mm^3 mm3']]],
  ['m/s',[[1,'m/sec'],[1/3600,'m/h m/hr'],[.44704,'mph'],[1852/3600,'kn'],[1853.184/3600,'admkn'],[1/3.6,'km/h km/hr']]],
  ['bit',[[8,'byte'],[8e6,'Mbyte'],[8388608,'Mibyte'],[1024,'kibit'],[2**80,'Yibit']]],
])for(const [factor,aliases] of list)for(const name of aliases.split(' '))convert(1,name,base,factor);
for(const [unit,inch] of [['ang',1e-10],['ft',.3048],['in',.0254],['ly',9460730472580800],['mi',1609.344],
  ['Nmi',1852],['yd',.9144],['Picapt',.0254/72],['Pica',.0254/72]]){
  for(const exponent of [2,3])for(const token of ['','^'])convert(1,unit+token+exponent,'m'+exponent,inch**exponent);
}
for(const [i,prefix] of ['Y','Z','E','P','T','G','M','k','h','da','e','d','c','m','u','n','p','f','a','z','y'].entries()){
  convert(1,prefix+'m','m',10**[24,21,18,15,12,9,6,3,2,1,1,-1,-2,-3,-6,-9,-12,-15,-18,-21,-24][i]);
}
for(const [i,prefix] of ['ki','Mi','Gi','Ti','Pi','Ei','Zi','Yi'].entries())convert(1,prefix+'byte','byte',2**(10*i+10));
for(const entry of [[32,'F','C',0],[0,'K','C',-273.15],[212,'fah','cel',100],[491.67,'Rank','kel',273.15],
  [80,'Reau','C',100],[1,'yd','cm',91.44],[1,'yd','mm',914.4],[10,'ozm','g',283.49523125],
  [1,'mi','Nmi',1609.344/1852],['1E300','ly','ly',1e300],[1,'ft2','m',na],[1,'kyd','m',na],[1,'m','g',na],
  [1,'KG','g',na],[1,'Mm','mm',1e9],[1,'Mim','m',na],[1,'kml','ml',na],[1,'?','?',na]])convert(...entry);
add('CONVERT','A1,"km","m"',1,1000,-2,-2000,[...conversions,['"bad","km","m"',bad],['1,"km"',bad],['1,"km","m",1',bad]]);

add('DELTA','A1,2',2,1,3,0,[['0',1],['0,',1],['-1',0],['1,1',1],['-1,-1',1],['"x"',bad],['1,"x"',bad],['1,2,3',bad]]);
add('GESTEP','A1,2',2,1,1,0,[['0',1],['-1,',0],['-5.6',0],['1,1',1],['-1,-2',1],['"x"',bad],['1,"x"',bad],['1,2,3',bad]]);
for(const complement of [false,true])for(const precise of [false,true]){
  const name=(complement?'ERFC':'ERF')+(precise?'.PRECISE':'');
  const pos=complement?.15729920705028513:.8427007929497149;
  const neg=complement?1.8427007929497148:-.8427007929497149;
  const limits=[['0',complement?1:0],['1.234',complement?.08096058304233159:.9190394169576684],
    ['10',complement?2.088487583762545e-45:1],['"bad"',bad],['0,1,2',bad]];
  if(!precise&&!complement)limits.push(['1,',pos],['1.234,4.5432',.08096058291050978],['0,1.345',.9428441710878559],
    ['10,11',2.0884875823216786e-45],['11,10',-2.0884875823216786e-45],['-1,1',2*pos],['0,"bad"',bad]);
  else limits.push(['1,2',bad]);
  add(name,'A1',1,pos,-1,neg,limits);
}

add('COMPLEX','A1,-1,"j"',0,'-j',2,'2-j',[['0,0','0'],['2,0','2'],['0,1','i'],['2,1,','2+i'],
  ['1,-1,"i"','1-i'],['0,2,"j"','2j'],['1,1,"I"',bad],['1,1,"J"',bad],['"bad",1',bad],['1,"bad"',bad],
  ['1',bad],['1,1,"i",2',bad]]);
const invalid=[['"3+-4i"',num],['"1+2k"',num],['"2 + 3i"',num],['TRUE()',bad],['1,2',bad]];
for(const [name,a,b,v,w,samples] of [
  ['IMABS','3+4i','-5+12j',5,13,[['"3E200+4E200i"',5e200],['0',0]]],
  ['IMAGINARY','3+4i','-2.5-34.6j',4,-34.6,[['"i"',1],['"0-j"',-1],['"2E+12-1.5E-2j"',-.015],['42',0]]],
  ['IMARGUMENT','i','-j',Math.PI/2,-Math.PI/2,[['"-1"',Math.PI],['"13+4i"',.2984989315861793],['0',num]]],
  ['IMREAL','3+4i','-2.5-34.6j',3,-2.5,[['"j"',0],['"2E+12-1.5E-2j"',2e12],['42',42]]],
  ['IMCONJUGATE','3+4i','-1-4j','3-4i','-1+4j',[['0','0'],['"i"','-i'],['"-j"','j']]],
])add(name,'A1',a,v,b,w,[...invalid,...samples]);
for(const [name,x,y,more] of [
  ['IMCOS',.833730025131149,-.9888977057628651,[['0','1'],['"1000i"',num]]],
  ['IMCOSH',.833730025131149,.9888977057628651,[['0','1'],['1000',num]]],
  ['IMCOT',.21762156185440268,-.8680141428959249,[['0',num],['"1000j"','-j']]],
  ['IMCSC',.6215180171704284,-.30393100162842646,[['0',num],['"1000j"','0']]],
  ['IMCSCH',.30393100162842646,-.6215180171704284,[['0',num],['1000','0']]],
  ['IMEXP',1.4686939399158851,2.2873552871788423,[['0','1'],['1000',num]]],
  ['IMLN',.34657359027997264,.7853981633974483,[['0',num],['1','0'],['"-1+0j"','3.14159265358979j']]],
  ['IMLOG10',.1505149978319906,.34109408846046035,[['0',num],['100','2'],['"3+4i"',[.698970004336019,.402719196273373,'i']]]],
  ['IMLOG2',.5,1.1330900354567985,[['0',num],['8','3'],['"3+4i"',[2.321928094887362,1.337804212450976,'i']]]],
  ['IMSEC',.4983370305551868,.591083841721045,[['0','1'],['"1000i"','0']]],
  ['IMSECH',.4983370305551868,-.591083841721045,[['0','1'],['1000','0']]],
  ['IMSIN',1.2984575814159773,.6349639147847361,[['0','0'],['"1000i"',num]]],
  ['IMSINH',.6349639147847361,1.2984575814159773,[['0','0'],['1000',num]]],
  ['IMSQRT',1.09868411346781,.45508986056222733,[['0','0'],['4','2'],['-4','2i'],['"-4+0j"','2j'],['"3-4j"','2-j']]],
  ['IMTAN',.27175258531951174,1.0839233273386946,[['0','0'],['"1000j"','j']]],
])add(name,'A1','1+i',[x,y,'i'],'1-j',[x,-y,'j'],[...invalid,...more]);

const binary=[['"3+i","2-j"',bad],['"bad",1',num],['1,"bad"',num],['1',bad],['1,2,3',bad]];
add('IMDIV','A1,2','6+4i','3+2i','-2-2j','-1-j',[...binary,['1,0',num],['"13+4i","5+3i"',[77/34,-19/34,'i']],
  ['"1e300+1e300j","1e300+1e300j"','1']]);
add('IMSUB','A1,2','5+4i','3+4i','5-4j','3-4j',[...binary,['"13+4i","5+3i"','8+i'],['"i","i"','0']]);
add('IMPOWER','A1,2','i','-1','1+j','2j',[['0,0',num],['0,-1',num],['"-2",3','-8'],['"i",-3','i'],
  ['"1+i",0','1'],['"-4+0j",0.5','2j'],['"1+i",3','-2+2i'],['"2.3+4.5i",2.5',[-52.9752689709953,22.138528463954,'i']],
  ['"bad",2',num],['"i","bad"',bad],['1',bad],['1,1,1',bad]]);
for(const name of ['IMSUM','IMPRODUCT']){
  const sum=name==='IMSUM',ones=Array(255).fill('1').join(',');
  add(name,'A1,"i"','1+i',sum?'1+2i':'-1+i','-i',sum?'0':'1',[
    ['1','1'],['"i","j"',bad],['"x",1',num],['1,"i",#DIV/0!','#DIV/0!'],
    ['B1:B4',sum?'6+4j':'-3+11j'],['"i","i"',sum?'2i':'-1'],[ones,sum?'255':'1'],[ones+',1',bad],
    ...(sum?[['"1E16+i","1+i","-1E16"','1+2i']]:[['"1.3-2j","-3.4+3j","2.3-6j"','67.834+15.13j']])]);
}

assert.equal(rows.length,54);
assert.equal(new Set(rows.map(row=>row.name)).size,54);
assert.equal(rows.filter(row=>extension.has(row.name)).length,15);
const report={names:rows.map(row=>row.name),examples:rows.reduce((total,row)=>total+row.examples.length,0),cases:[],legacy:[]};
const spelled=(name,text)=>extension.has(name)?'_xlfn.'+text:text;
const coefficient=/^([+-]?(?:\d+(?:\.\d*)?|\.\d+)(?:E[+-]?\d+)?)([+-](?:\d+(?:\.\d*)?|\.\d+)(?:E[+-]?\d+)?)([ij])$/u;
function verifyValue(c,target,label){
  if(Array.isArray(target)){
    assert.equal(c.valueKind,'formulaString',label);
    const m=coefficient.exec(c.value);
    assert.ok(m,label+' invalid complex result '+c.value);
    assert.equal(m[3],target[2],label);
    for(let j=0;j<2;j++)assert.ok(Math.abs(Number(m[j+1])-target[j])<=5e-13*Math.abs(target[j]),
      label+' expected '+target+' got '+c.value);
    return c.value;
  }
  if(typeof target==='number'){
    assert.equal(c.valueKind,'number',label+' '+String(c.value));
    if(Number.isSafeInteger(target))assert.equal(c.value,target,label);
    else assert.ok(Number.isFinite(c.value)&&Math.abs(c.value-target)<=5e-11*Math.abs(target),
      label+' expected '+target+' got '+c.value);
  }else assert.equal(c.value,target,label);
  return target;
}
function verifyLinks(s){
  const precedents=project(s,'precedents','D1').items;
  assert.ok(precedents.some(p=>p.sheetId===sheet&&p.left===1&&p.top===1&&p.right===1&&p.bottom===1));
  assert.ok(project(s,'dependents','A1').items.some(p=>p.sheetId===sheet&&p.cell==='D1'&&p.direct));
}
for(const strict of [false,true])for(const {name,expr,start,first,change,second,examples} of rows){
  test((strict?'Strict':'Transitional')+' '+name,()=>{
    const s=blank(file,options);
    const texts=[expr,...examples.map(([input])=>input)];
    const formulas=texts.map((text,i)=>['D'+(i+1),spelled(name,text)]);
    const record={name,strict,formulas,expected:examples.map(([,v])=>v),states:[]};
    try{
      if(strict)s.apply({kind:'document.setConformance',conformance:'strict'});
      batch(s,set('A1',start),range('B1',[['1+j'],['2+j'],[null],['3+2j']]),...texts.map((text,i)=>formula('D'+(i+1),text)));
      for(const [index,[a,expected]] of [[start,first],[change,second],[start,first]].entries()){
        if(index)s.apply(set('A1',a));
        recalc(s);
        // Independently validate complex components, then pin the exact
        // formatted text across both compilers, cache reads and recalculation.
        const checks=formulas.map(([cell,text],i)=>{
          const target=i?examples[i-1][1]:expected;
          return [cell,text,verifyValue(read(s,cell),target,text)];
        });
        const {values,outputs}=round(s,file,options,checks,t=>{
          assert.equal(t.ast().workbook.conformance,strict?'strict':'transitional');
          assert.equal(read(t,'A1').value,a);
          verifyLinks(t);
          const before=t.state();
          for(const [i,[cell,text]] of checks.entries()){
            const result=read(t,cell);
            if(t!==s)assert.equal(result.resultSource,'part-cache',cell+' '+text);
            verifyValue(result,i?examples[i-1][1]:expected,text);
          }
          assert.deepEqual(t.state(),before);
        });
        record.states.push({a,expected,values,outputs:outputs.map(({mode,sha256})=>({mode,sha256}))});
      }
      assert.notEqual(record.states[0].values[0],record.states[1].values[0]);
      assert.deepEqual(record.states[0].values,record.states[2].values);
      report.cases.push(record);
    }finally{s.close()}
  });
}

// The parser must not force an old source into the spelling used by new
// formulas. A target:'compatible-copy' export is disposable and may use local aliases.
for(const legacy of [false,true])test('extension source spellings and opt-in the target application copy, legacy='+legacy,()=>{
  const sample=rows.filter(r=>extension.has(r.name));
  const initial=sample.map((r,i)=>['D'+(i+1),r.expr.replace('A1','A'+(i+1))]);
  const s=blank(file,options);
  let source;
  try{
    batch(s,...sample.map((r,i)=>set('A'+(i+1),r.start)),...initial.map(([cell,text])=>formula(cell,text)),
      formula('G1','"IMCOSH(1)"'),formula('G2','IMSQRT("4")'));
    recalc(s);
    const parts=unzipSync(s.compile({mode:'full'}).bytes);
    const xml=strFromU8(parts[part]);
    assert.equal(xml.match(/_xlfn\./gu)?.length,extension.size);
    if(legacy)parts[part]=strToU8(xml.replaceAll('_xlfn.',''));
    source=zipSync(parts,{mtime:new Date(2026,11,16)});
  }finally{s.close()}
  const startHash=sha(source),t=open(file,source,options);
  try{
    const checks=changed=>initial.map(([ref,plain],i)=>{
      const r=sample[i],text=legacy?plain:spelled(r.name,plain);
      return [ref,text,verifyValue(read(t,ref),changed?r.second:r.first,text)];
    });
    const before=round(t,file,options,checks(false));
    batch(t,...sample.map((r,i)=>set('A'+(i+1),r.change)));
    recalc(t);
    const edited=round(t,file,options,checks(true));
    const compatibility=[];
    for(const mode of ['incremental','full']){
      const exported=t.compile({mode,target:'compatible-copy',acceptFormulaTextChange:true});
      const copy=open(file,exported.bytes,options);
      try{
        recalc(copy);
        const values=edited.cases.map(([cell,text,expected])=>{
          const c=read(copy,cell);
          if(typeof expected==='number')verifyValue(c,expected,text);
          else assert.equal(c.value,expected,text);
          return {formula:c.formula.text,value:c.value};
        });
        assert.equal(read(copy,'G1').formula.text,'"IMCOSH(1)"');
        assert.equal(read(copy,'G2').value,'2');
        compatibility.push({mode,values,sha256:sha(exported.bytes)});
      }finally{copy.close()}
      assert.equal(read(t,'G2').formula.text,'IMSQRT("4")');
      assert.deepEqual(checks(true),edited.cases);
    }
    batch(t,...sample.map((r,i)=>set('A'+(i+1),r.start)));
    const restored=round(t,file,options,before.cases);
    assert.deepEqual(restored.values,before.values);
    assert.equal(sha(source),startHash);
    report.legacy.push({legacy,startHash,before,edited,compatibility,restored});
  }finally{t.close()}
});
after(()=>{
  assert.equal(report.cases.length,108);
  assert.equal(report.legacy.length,2);
  writeFileSync(checkFiles.output + '/report.json',JSON.stringify(report,null,2)+'\n');
});
