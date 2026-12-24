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
import { withHarborModels, xlsxLocalCubeFixtures } from '../xlsx-local-cube-fixture.mjs';
import { fixtureFiles, fixtureTools } from '../document-service-fixture.mjs';
// 02 fn12. ECMA-376 Part 1 §§18.17.7.65–71 and MS-OI29500 §§2.1.914–916.
// No server or add-in. Only the internal model and facts of sample 125 are used.
import assert from 'node:assert/strict';
import {test,after} from 'node:test';
import * as fs from 'node:fs';
import {join} from 'node:path';
import {tmpdir} from 'node:os';
import {Socket} from 'node:net';
import childProcess from 'node:child_process';
import {syncBuiltinESMExports} from 'node:module';
import {strFromU8,strToU8,unzipSync,zipSync} from 'fflate';
import {batch,blank,formula,open,read,recalc,round,set,sha,sheet} from '../xlsx-function-roundtrip.mjs';

import { documentCheck, installed as pkg } from '../document-check.mjs';
const {fixtures:dir,output}=documentCheck('xlsx', 'cube-authorization');
const [active,detached]=xlsxLocalCubeFixtures.map(file=>{
  const source=fs.readFileSync(join(dir,file));
  return {file,bytes:withHarborModels(source),sha256:sha(source)};
});
const {Documents}=await pkg('growth.documents/dist/documents.js');
const {Store,atomicWrite,atomicWriteNew}=await pkg('storage/dist/index.js');
const {create}=await pkg('growth.document.xlsx/dist/format.js');
const {calculateXlsxWorkbook}=await pkg('growth.document.xlsx/dist/engine/xlsxRuntime/spreadsheet/formulaCalculation.js');
const settings={preview:false};
const second='workbook:sheet:2',facts='workbook:sheet:3';
const model='xl/cube/local-model-1.xml',connections='xl/cube-connections.xml',rels='xl/_rels/workbook.xml.rels';
const na='#N/A',bad='#VALUE!',blocked='#BLOCKED!';
const cases=[
  ['CUBEKPIMEMBER("Sales","MySalesKPI",1)','MySalesKPI'],
  ['CUBEMEMBER("Sales","[Time].[2004]")','Fiscal 2004'],
  ['CUBEMEMBERPROPERTY("Sales","[Time].[2004]","Fiscal Half")','Calendar year'],
  ['CUBERANKEDMEMBER("Sales","Summer",1)','June'],
  ['CUBESET("Sales","Summer","Months")','Months'],
  ['CUBESETCOUNT(CUBESET("Sales","Summer"))',3],
  ['CUBEVALUE("Sales","[Measures].[Profit]","[Time].[2004]","[All Product].[Beverages]")',47],
];
const names=cases.map(([expr])=>expr.split('(')[0]);
const report={sources:[active,detached].map(({file,sha256})=>({file,sha256})),names,checks:{},externalOperations:{}};
const check=(title,callback)=>test(title,async t=>{
  const deny=()=>{throw Error('Unexpected external operation')};
  const guards=[t.mock.method(Socket.prototype,'connect',deny),t.mock.method(globalThis,'fetch',deny),
    ...['exec','execSync','execFile','execFileSync','spawn','spawnSync','fork'].map(key=>t.mock.method(childProcess,key,deny))];
  syncBuiltinESMExports();
  try{
    const result=await callback();
    const external=guards.reduce((n,guard)=>n+guard.mock.callCount(),0);
    assert.equal(external,0);
    report.externalOperations[title]=external;
    report.checks[title]=result;
  }finally{t.mock.restoreAll();syncBuiltinESMExports()}
});
function change(bytes,part,from,to){
  const parts=unzipSync(bytes),xml=strFromU8(parts[part]);
  const edited=xml.replace(from,to);
  assert.notEqual(edited,xml);
  parts[part]=strToU8(edited);
  return zipSync(parts);
}
function sourceMutation(cell,value){
  return {...set(cell,value),sheet:facts};
}
function local(c,ref){
  assert.equal(c.calculationIssue,undefined,ref+' '+JSON.stringify(c.calculationIssue));
  assert.ok(c.providers?.length,ref);
  for(const p of c.providers)assert.deepEqual(p,{name:p.name,source:'local-cube',status:'local',network:false},ref);
}
function offline(c,ref,state){
  assert.equal(c.calculationIssue?.code,blocked,ref);
  assert.equal(c.calculationIssue.state,state,ref);
  assert.ok(c.providers?.length,ref);
  for(const p of c.providers)assert.deepEqual(p,{name:p.name,source:'local-cube',status:'missing-source',network:false},ref);
}
const {parseOoxmlXml,childOoxmlElements,firstOoxmlElement,getOoxmlAttribute}=await pkg('document/dist/opc/ooxml/xmlAst.js');
function checkNative(parts,rows){
  const sheets=new Map();
  const ns='http://schemas.openxmlformats.org/spreadsheetml/2006/main';
  const text=node=>node?.children.map(x=>x.value).join('');
  for(const [ref,expression,expected,id=sheet] of rows){
    if(!sheets.has(id)){
      const path='xl/worksheets/sheet'+id.split(':').at(-1)+'.xml';
      const root=parseOoxmlXml(strFromU8(parts[path])).children.find(x=>x.kind==='element');
      const body=firstOoxmlElement(root,ns,'sheetData');
      const cells=childOoxmlElements(body,ns,'row').flatMap(row=>childOoxmlElements(row,ns,'c'));
      sheets.set(id,new Map(cells.map(c=>[getOoxmlAttribute(c,undefined,'r'),c])));
    }
    const c=sheets.get(id).get(ref);
    assert.equal(text(firstOoxmlElement(c,ns,'f')),expression,ref);
    const actual=text(firstOoxmlElement(c,ns,'v'));
    const type=getOoxmlAttribute(c,undefined,'t')??'n';
    if(expected===null)assert.equal(actual,undefined,ref);
    else if(typeof expected==='number'){
      assert.equal(type,'n',ref);
      assert.ok(actual && Math.abs(Number(actual)-expected)<=1e-11*Math.max(1,Math.abs(expected)),ref);
    }else if(typeof expected==='boolean'){
      assert.equal(type,'b',ref);
      assert.equal(actual,expected?'1':'0',ref);
    }else{
      assert.equal(type,expected.startsWith('#')?'e':'str',ref);
      assert.equal(actual,expected,ref);
    }
  }
}
function verify(s,bytes,rows,extra){
  const src=bytes&&unzipSync(bytes);
  const relationships=p=>strFromU8(p[rels]).replace(/^<\?xml.*\?>\s*/u,'').replaceAll(' />','/>');
  return round({...s,compile(options){
    const saved=s.compile(options);
    const parts=unzipSync(saved.bytes);
    checkNative(parts,rows);
    if(src){
      for(const key of [model,'xl/cube/local-model-2.xml',connections])assert.deepEqual(parts[key],src[key],key);
      assert.equal(relationships(parts),relationships(src));
    }
    return saved;
  }},src?active.file:'none.xlsx',settings,rows,extra);
}

const sourceRows=[
  [sheet,'F2',cases[0][0],'MySalesKPI'],
  [sheet,'F6','CUBEMEMBER("Sales","[Time].[Fiscal].[2004]")','Fiscal 2004'],
  [sheet,'F10','CUBEMEMBERPROPERTY("Sales","[Time].[Fiscal].[2004]",$A$3)','Calendar year'],
  [second,'F2','CUBERANKEDMEMBER("Sales",$D$4,1,"Top Month")','Top Month'],
  [second,'F8','CUBESET("Sales","[Product].[All Products].Children","Products",1,"[Measures].[Sales Amount]")','Products'],
  [second,'F11','CUBESETCOUNT(A3)',3],
  [second,'F13',cases[6][0],47],
];
const sources=s=>s.inspectPackage({view:'workbook-package',section:'data-sources'}).rows
  .filter(x=>x.kind==='local-cube').map(x=>x.title);
const values=s=>sourceRows.map(([id,ref])=>read(s,ref,id).value);
const redacted=c=>({value:c.value,source:c.resultSource,providers:c.providers,issue:c.calculationIssue});

check('live facts, expired cache, undo and recovery',()=>{
  const s=open(active.file,active.bytes,settings);
  try{
    assert.deepEqual(sources(s),['Sales','Finance']);
    const stale=values(s);
    assert.deepEqual(stale,Array(7).fill('Needs recalculation'));
    const expected=sourceRows.map(x=>x[3]);
    recalc(s);
    assert.deepEqual(values(s),expected);
    const stages=[];
    function stage(key,available,profit,rank){
      const rows=sourceRows.map(([id,ref,expr,value])=>[ref,expr,ref==='F13'?profit:value,id]);
      rows.push(['F20','F13+F14+F15',profit*3,second],['F9','CUBERANKEDMEMBER("Finance",F7,1)',rank,second]);
      const inspect=t=>{
        const ast=t.ast();
        for(const [id,ref] of sourceRows){
          const c=read(t,ref,id);
          if(available)local(c,ref);
          else offline(c,ref,'cached');
        }
        const d=read(t,'F20',second);
        if(available)assert.equal(d.calculationIssue,undefined);
        else assert.equal(d.calculationIssue.dependency,'Sets and Values!F13');
        assert.equal(t.ast(),ast);
      };
      inspect(s);
      assert.deepEqual(values(s),[...expected.slice(0,6),profit],key);
      const status=sourceRows.map(([id,ref])=>redacted(read(s,ref,id)));
      stages.push({key,status,...verify(s,active.bytes,rows,inspect)});
    }
    stage('fresh',true,47,'Equipment');
    batch(s,sourceMutation('F3',37),sourceMutation('D5',40));
    assert.equal(read(s,'F9',second).value,'Food');
    assert.equal(read(s,'F13',second).value,53);
    s.undo();
    assert.deepEqual(values(s),expected);
    s.redo();
    stage('changed facts',true,53,'Food');
    // Missing dimension member renders all cached results stale. Mutate a
    // contributing fact while unavailable. No dependent may use 53 as live.
    s.apply(sourceMutation('B3','Unknown product'));
    s.apply(sourceMutation('F3',44));
    stage('stale',false,53,'Food');
    s.apply(sourceMutation('B3','Beverages'));
    stage('recovered',true,60,'Food');
    return {stale,stages};
  }finally{s.close()}
});


// One literal edit at a time, with every formula already present. Observe
// automatic dependency updates before workbook.recalculate or either compiler.
check('seven independently changed precedents, undo, redo and typed reopen',()=>{
  const s=open(active.file,active.bytes,settings);
  const pair='{[2004].[June],[2004].[August]}';
  // Input H, target I and dependent J. Keep CUBESETCOUNT's nested caption
  // constant to prove that its count comes from the set, not the visible text.
  const probes=[
    [1,2,'CUBEKPIMEMBER("Sales","MySalesKPI",H1)','MySalesKPI','MySalesKPI Goal','CUBEVALUE("Sales",I1)',461,450],
    ['[Products].[Food]','[Product].[Equipment]','CUBEMEMBER("Sales",H2)','Food','Equipment','CUBEVALUE("Sales",I2)',106,140],
    ['MEMBER_CAPTION','Fiscal Half','CUBEMEMBERPROPERTY("Sales","[Time].[2004]",H3)','Fiscal 2004','Calendar year','LEN(I3)',11,13],
    [1,3,'CUBERANKEDMEMBER("Sales","Summer",H4)','June','August','CUBEVALUE("Sales",I4)',80,216],
    ['Summer',pair,'CUBESET("Sales",H5,IF(H5="Summer","Months","First and last"))',
      'Months','First and last','CUBESETCOUNT(I5)',3,2],
    ['Summer','{[2004].[June]}','CUBESETCOUNT(CUBESET("Sales",H6,"Same caption"))',3,1,'I6*2',6,2],
    ['[Measures].[Sales Amount]','[Measures].[Profit]','CUBEVALUE("Sales",H7)',461,199,'I7+1',462,200],
  ];
  const rows=changed=>[
    ...probes.flatMap((p,i)=>[['I'+(i+1),p[2],p[i<changed?4:3]],['J'+(i+1),p[5],p[i<changed?7:6]]]),
    ['K5','CUBEVALUE("Sales",I5)',changed>=5?296:366],
    ['K6','CUBESET("Sales",H6,"Same caption")','Same caption'],
    ['K7','CUBESETCOUNT(K6)',changed>=6?1:3],
  ];
  function inspect(t,changed){
    const ast=t.ast();
    for(const [i,p] of probes.entries())assert.equal(read(t,'H'+(i+1)).value,p[i<changed?1:0]);
    const results=rows(changed).map(([ref,expr,value])=>{
      const c=read(t,ref);
      assert.equal(c.formula?.text,expr,ref);
      assert.equal(c.value,value,ref);
      assert.equal(c.valueKind,typeof value==='number'?'number':'formulaString',ref);
      if(expr.startsWith('CUBE'))local(c,ref);
      else assert.equal(c.calculationIssue,undefined);
      return c.value;
    });
    assert.equal(t.ast(),ast);
    return results;
  }
  try{
    const initial=rows(0);
    batch(s,...probes.map(([input],i)=>set('H'+(i+1),input)),
      ...initial.map(([ref,expr])=>formula(ref,expr)));
    function stage(index,phase){
      const live=inspect(s,index);
      const checked=verify(s,active.bytes,rows(index),t=>inspect(t,index));
      return {index,phase,live,...checked};
    }
    const stages=[stage(0,'initial')],edits=[];
    for(const [i,p] of probes.entries()){
      const input='H'+(i+1),target='I'+(i+1),dependent='J'+(i+1);
      assert.equal(p[2].split('(')[0],names[i]);
      const before=inspect(s,i);
      s.apply(set(input,p[1]));
      const changed=inspect(s,i+1);
      assert.notEqual(before[i*2],changed[i*2]);
      assert.notEqual(before[i*2+1],changed[i*2+1]);
      s.undo();
      const undone=inspect(s,i);
      assert.deepEqual(undone,before);
      stages.push(stage(i,'undo '+input));
      s.redo();
      const redone=inspect(s,i+1);
      assert.deepEqual(redone,changed);
      const transition=[before,changed,undone,redone].map(values=>values.slice(i*2,i*2+2));
      edits.push({name:names[i],input,target,dependent,from:p[0],to:p[1],transition});
      stages.push(stage(i+1,'redo '+input));
    }
    return {edits,stages};
  }finally{s.close()}
});

for(const [title,source,part,from,to] of [
  ['no provider'],
  ['detached Sales with live Finance',detached],
  ['unbound external source',active,connections,'Provider=Mokrew.InWorkbookCube;','Provider=MSOLAP;Data Source=https://echoink-fixture.invalid/;'],
  ['deleted connection with residual dbPr',active,connections,'name="Sales"','name="Sales" deleted="1"'],
  ['Web connection with mismatched marker',active,connections,'name="Sales" type="5"','name="Sales" type="4"'],
  ['malformed model id',active,model,'connectionId="1"','connectionId="0x1"'],
  ['stale model names missing worksheet',active,model,'sheet="Harbor Facts"','sheet="No Such Facts"'],
  ['over-limit declarations including late duplicate',active,rels,'</p:Relationships>',
    Array.from({length:15},(_,i)=>'<p:Relationship Id="rAdditional'+i+'" '+
      'Type="urn:mokrew:spreadsheet:local-cube:1/workbook-cube" Target="'+
      (i===14?'cube/local-model-1.xml':'cube/local-model-2.xml')+'"/>').join('')+'</p:Relationships>'],
  ['duplicate model claim',active,rels,'</p:Relationships>',
    '<p:Relationship Id="rDuplicate" Type="urn:mokrew:spreadsheet:local-cube:1/workbook-cube" '+
    'Target="cube/local-model-1.xml"/></p:Relationships>'],
]){
  check(title,()=>{
    const disabled=title.startsWith('over-limit');
    const bytes=part?change(source.bytes,part,from,to):source?.bytes;
    const s=source?open(source.file,bytes,settings):blank('none.xlsx',settings);
    try{
      const known=sources(s);
      const declared=!source||disabled?[]:title.startsWith('stale model')?['Sales','Finance']:['Finance'];
      assert.deepEqual(known,declared);
      const rows=cases.flatMap(([expr],i)=>{
        const n=i+1;
        return [['J'+n,expr,990+n],['K'+n,expr,null],['L'+n,'IFERROR(J'+n+',-1)',null]];
      });
      batch(s,...rows.map(([ref,expr,value])=>({...formula(ref,expr),value})));
      s.apply(set('Z1','unrelated'));
      if(source){
        s.apply(sourceMutation('F3',44));
        s.apply(sourceMutation('D5',40));
        if(!disabled)rows.push(['F9','CUBERANKEDMEMBER("Finance",F7,1)','Food',second]);
      }
      const validate=t=>{
        for(const [ref,,,id] of rows){
          const c=read(t,ref,id);
          if(id){local(c,ref);continue}
          if(ref.startsWith('L')){
            assert.equal(c.calculationIssue?.code,blocked,ref);
            assert.equal(c.calculationIssue?.dependency,(source?'Member Examples':'Sheet1')+'!J'+ref.slice(1),ref);
          }else{
            offline(c,ref,ref.startsWith('J')?'cached':'pending');
            assert.equal(c.providers[0].name,names[Number(ref.slice(1))-1]);
          }
        }
      };
      const result=verify(s,bytes,rows,validate);
      const native=calculateXlsxWorkbook(s.compile({mode:'full'}).bytes);
      for(const [ref,,,id] of rows)if(!id)assert.equal(native.value(sheet,ref).code,blocked,ref+' native');
      return {input:bytes&&sha(bytes),known,...result,status:rows.map(([ref,,,id])=>[ref,redacted(read(s,ref,id))])};
    }finally{s.close()}
  });
}


check('members, tuples, sets, sort modes, properties, measures and empty intersections',()=>{
  const s=open(active.file,active.bytes,settings);
  try{
    const rank=(order,by='')=>'CUBERANKEDMEMBER("Sales",CUBESET("Sales","Summer",,'+order+by+'),1)';
    const repeated=n=>'CUBEVALUE("Sales",'+Array(n).fill('"[Products].[Food]"').join(',')+')';
    const rows=[
      ['I1','CUBEKPIMEMBER("Sales","MySalesKPI",1.99)','MySalesKPI'],
      ['I2','CUBEKPIMEMBER("Sales","MySalesKPI",2,"Goal with custom caption")','Goal with custom caption'],
      ['I3','CUBEVALUE("Sales",I1)',461],
      ['I4','CUBEVALUE("Sales",I2)',450],
      ['I5','CUBEMEMBER("Sales","[Products].[Food]","Same caption")','Same caption'],
      ['I6','CUBEMEMBER("Sales","[Product].[Equipment]","Same caption")','Same caption'],
      ['I7','CUBESET("Sales",I5:I6,"Distinct members")','Distinct members'],
      ['I8','CUBESETCOUNT(I7)',2],
      ['I9','CUBERANKEDMEMBER("Sales",I7,2.8)','Equipment'],
      ['I10','CUBEMEMBERPROPERTY("Sales",I9,"MEMBER_UNIQUE_NAME")','[Product].[Equipment]'],
      ['I11','CUBEMEMBERPROPERTY("Sales",I5,"MEMBER_CAPTION")','Food'],
      ['I12','CUBEVALUE("Sales",I7)',246],
      ['I13','CUBEVALUE("Sales",I5)',106],
      ['I14','CUBEVALUE("Sales",I6)',140],
      ['I15','CUBEMEMBER("Sales",{[Products].[Food];[Time].[Fiscal].[2004]})','Fiscal 2004'],
      ['I16','CUBEVALUE("Sales",I15)',106],
      ['I17','CUBEMEMBER("Sales",C12:D12)','Fiscal 2004'],
      ['I18','CUBEMEMBER("Sales",(B4,C6,D5),"Specified tuple")','Specified tuple'],
      ['I19','CUBEVALUE("Sales",I18)',80],
      ['I20','CUBEMEMBERPROPERTY("Sales","[Store].[MyFavoriteStore]","[Store].[Store Name].[Store Sqft]")',12500],
      ['I21','CUBEVALUE("Sales")',461],
      ['I22','CUBEVALUE("Sales","[2005].[January]","[Products].[Food]")',''],
      ['I23','CUBEVALUE("Sales",CUBESET("Sales","{}"))',''],
      ['I24','CUBESETCOUNT(CUBESET("Sales","{}"))',0],
      ['I25','CUBESETCOUNT(CUBESET("Sales","[Products].[Food].Children"))',0],
      ['I26','CUBESETCOUNT(CUBESET("Sales","[Product].[Product].[Product Category].Members"))',3],
      ['I27','CUBESETCOUNT(CUBESET("Sales","[Time].[Fiscal].[2004].Children"))',3],
      ['I28','CUBEVALUE("Sales","[Time].[2004]",CUBESET("Sales","Summer"))',366],
      ['I29','CUBEVALUE("Sales",CUBESET("Sales","{[Products].[Food],[Product].[Food]}"))',106],
      ['I30','CUBERANKEDMEMBER("Sales","Order(Summer,[Measures].[Sales Amount],DESC)",1)','August'],
      ['I31','CUBERANKEDMEMBER("Sales",CUBESET("Sales","{([Products].[Food],[2004].[July]),([Product].[Equipment],[2004].[June])}",,3),1)','July'],
      // Sales receipts are 80, 70, 216, in model order June, July, August.
      ...['June','July','August','August','June','June','August'].map((v,i)=>
        ['I'+(32+i),rank(i,i===1||i===2?',"[Measures].[Sales Amount]"':''),v]),
      ['I39',repeated(254),106],
      ['J1','CUBEKPIMEMBER("Sales","MySalesKPI",0)',na],
      ['J2','CUBEKPIMEMBER("Sales","MySalesKPI",7)',na],
      ['J3','CUBEKPIMEMBER("Sales","Absent",1)',na],
      ['J4','CUBEMEMBER("Sales","[Time].[2100]")',na],
      ['J5','CUBEMEMBER("Sales","([2004].[June],[2004].[July])")',na],
      ['J6','CUBEMEMBERPROPERTY("Sales",I5,"Missing")',na],
      ['J7','CUBEMEMBERPROPERTY("Sales",I15,"MEMBER_CAPTION")',bad],
      ['J8','CUBERANKEDMEMBER("Sales","Summer",0)',na],
      ['J9','CUBERANKEDMEMBER("Sales","Summer",4)',na],
      ['J10','CUBESET("Sales","Summer",,1)',bad],
      ['J11','CUBESET("Sales","Summer",,2,"[Measures].[No measure]")',na],
      ['J12','CUBESET("Sales","Summer",,7)',na],
      ['J13','CUBESET("Sales","Summer",,6.5)',na],
      ['J14','CUBESET("Sales","Summer",,-0.1)',na],
      ['J15','CUBESET("Sales","{[Products].[Food],[2004].[July]}")',na],
      ['J16','CUBESETCOUNT(CUBESET("Sales","[Missing].Members"))',na],
      ['J17','CUBESETCOUNT(CUBESET("Sales",".Members"))',na],
      ['J18','CUBESETCOUNT("Distinct members")',na],
      ['J19','CUBESETCOUNT(I5)',na],
      ['J20','CUBESETCOUNT(1/0)','#DIV/0!'],
      ['J21','CUBEVALUE("Sales",CUBEMEMBER("Finance","[Products].[Food]"))',na],
      ['J22','CUBEVALUE("Sales","[2004].[June]","[2004].[July]")',na],
      ['J23','CUBEVALUE("Sales","[Measures].[Goal]","[Measures].[Profit]")',na],
      ['J24','CUBESET("Sales","{[Products].[Food],}")',na],
      ['J25',repeated(255),bad],
      ['J26','CUBESETCOUNT(I7,1)',bad],
      ['J27','CUBERANKEDMEMBER("Sales","Summer","invalid")',bad],
      ['J28','CUBEKPIMEMBER("Sales","MySalesKPI")',bad],
      ['J29','CUBEMEMBER("Sales")',bad],
      ['J30','CUBEMEMBERPROPERTY("Sales",I5)',bad],
      ['J31','CUBESET("Sales")',bad],
      ['J32','CUBERANKEDMEMBER("Sales","Summer")',bad],
      ['J33','CUBESETCOUNT(CUBESET("Sales","[Missing].Children"))',na],
    ];
    batch(s,...rows.map(([ref,expr])=>formula(ref,expr)));
    return verify(s,active.bytes,rows,t=>{
      for(const [ref] of rows)local(read(t,ref),ref);
    });
  }finally{s.close()}
});


check('typed properties, all six KPI component references and model-defined aggregates',()=>{
  // Extend only the local declaration. The six original fact rows remain unchanged.
  let bytes=change(active.bytes,model,'</c:kpi>',
    '<c:component number="3" member="[Measures].[Profit]"/><c:component number="4" member="[Measures].[Unit Sales]"/>'+
    '<c:component number="5" member="[Measures].[Goal]"/><c:component number="6" member="[Time].[Fiscal].[2004]"/></c:kpi>');
  bytes=change(bytes,model,'</c:member>',
    '<c:property name="IsClosed" type="boolean" value="0"/><c:property name="IsFiscal" type="boolean" value="1"/></c:member>');
  const aggregates=['count','min','max','average'];
  bytes=change(bytes,model,'<c:set ',aggregates.map(a=>'<c:measure name="[Measures].['+a+']" caption="'+a+
    '" column="Sales Amount" aggregate="'+a+'"/>').join('')+'<c:set ');
  const s=open(active.file,bytes,settings);
  try{
    const rows=[
      ...['[Measures].[Sales Amount]','[Measures].[Goal]','[Measures].[Profit]','[Measures].[Unit Sales]',
        '[Measures].[Goal]','[Time].[Fiscal].[2004]'].flatMap((member,i)=>{
        const ref='H'+(i+1);
        return [[ref,'CUBEKPIMEMBER("Sales","MySalesKPI",'+(i+1)+',"KPI")','KPI'],
          ['I'+(i+1),'CUBEMEMBERPROPERTY("Sales",'+ref+',"MEMBER_UNIQUE_NAME")',member],
          ['J'+(i+1),'CUBEVALUE("Sales",'+ref+')',[461,450,199,41,450,366][i]]];
      }),
      ['K1','CUBEMEMBERPROPERTY("Sales","[Time].[2004]","IsClosed")',false],
      ['K2','CUBEMEMBERPROPERTY("Sales","[Time].[2004]","IsFiscal")',true],
      ...aggregates.map((a,i)=>['K'+(i+3),'CUBEVALUE("Sales","[Measures].['+a+']")',[6,26,140,461/6][i]]),
      ['K7','CUBEVALUE("Sales","[Measures].[count]","[2005].[January]","[Products].[Food]")',0],
    ];
    batch(s,...rows.map(([ref,expr])=>formula(ref,expr)));
    return {input:sha(bytes),...verify(s,bytes,rows,t=>{for(const [ref] of rows)local(read(t,ref),ref)})};
  }finally{s.close()}
});

check('Agent edit, revoke mid-projection, deny later reads and writes, save and reopen',async()=>{
  const root=fs.mkdtempSync(join(tmpdir(),'xlsx-fn12-'));
  const path=join(root,active.file);
  fs.writeFileSync(path,active.bytes);
  const provider=create(),store=new Store(join(root,'store'));
  const context={callId:'fn12',session:{id:'owner',workspaceId:'book',turns:[]},signal:new AbortController().signal};
  const documents=new Documents(store,{},{
    path:(_,file)=>{assert.equal(file,path);return path},
    plan:(_context,_retry,execute)=>({execute}),
  },fixtureFiles({...fs,atomicWrite,atomicWriteNew}),{},()=>provider,()=>context);
  const tools = fixtureTools(documents, 'xlsx');
  try{
    const invoke=async(name,args)=>(await (await tools.get(name).prepare(args,context)).execute()).value;
    const {id}=await documents.open({path},context);
    await documents.mode(id,true);
    const cell=(id,sheetId,cell)=>invoke('document_read',{id,xlsx:{scope:'cell',sheetId,cell}});
    const edit=(id,revision,command)=>invoke('document_edit',{id,revision,command});
    const current=await cell(id,sheet,'F2');
    const before=current.document.revision;
    const attempt=await edit(id,before,{kind:'workbook.recalculate'});
    const changed=await edit(id,attempt.revision,sourceMutation('F3',37));
    const revision=changed.revision;
    assert.ok(revision>before);
    const revoked=[];
    const denied=async promise=>assert.rejects(promise,e=>{
      assert.match(e.message,/当前会话或工作区/u);
      assert.ok(!e.result?.value?.content);
      return true;
    });
    for(const [i,[sheetId,ref,expr,value]] of sourceRows.entries()){
      const get=()=>cell(id,sheetId,ref);
      const accepted=await get();
      const projected=accepted.content.xlsx.cell;
      assert.equal(projected.formula.text,expr);
      assert.equal(projected.value,i===6?53:value);
      local(projected,ref);
      assert.equal(projected.providers[0].name,names[i]);
      const project=provider.project.bind(provider);
      const arrived=Promise.withResolvers(),resume=Promise.withResolvers();
      provider.project=async(...args)=>{
        const content=await project(...args);
        provider.project=project;
        arrived.resolve();
        await resume.promise;
        return content;
      };
      const pending=get();
      await arrived.promise;
      context.session.id='revoked';
      resume.resolve();
      try{
        await denied(pending);
        await denied(get());
        await denied(edit(id,revision,sourceMutation('F3',999)));
        await denied(invoke('document_save',{id,revision}));
      }finally{context.session.id='owner'}
      const restored=await get();
      assert.deepEqual(restored.content.xlsx.cell,projected);
      assert.equal(restored.document.revision,revision);
      assert.equal(sha(fs.readFileSync(path)),sha(active.bytes));
      revoked.push({sheetId,ref,...redacted(projected),rejected:['in-flight read','read','edit','save']});
    }
    await invoke('document_save',{id,revision});
    const saved=fs.readFileSync(path);
    checkNative(unzipSync(saved),sourceRows.map(([id,ref,expr,value])=>[ref,expr,ref==='F13'?53:value,id]));
    await documents.discard(id);
    for(const [sh,ref] of sourceRows)await assert.rejects(cell(id,sh,ref),/已关闭/u);
    const reopened=await documents.open({path},context);
    const values=[];
    for(const [i,[sh,ref,expr,value]] of sourceRows.entries()){
      const result=(await cell(reopened.id,sh,ref)).content.xlsx.cell;
      assert.equal(result.value,i===6?53:value);
      assert.equal(result.formula.text,expr);
      assert.equal(result.resultSource,'part-cache');
      local(result,ref);
      values.push(result.value);
    }
    return {before,revision,revoked,saved:sha(saved),values};
  }finally{
    await documents.close();
    store.close();
    fs.rmSync(root,{recursive:true,force:true});
  }
});
after(()=>{
  assert.equal(Object.keys(report.checks).length,14);
  for(const {file,sha256} of report.sources)assert.equal(sha(fs.readFileSync(join(dir,file))),sha256);
  const rounds=Object.values(report.checks).flatMap(x=>x.stages??(x.outputs?[x]:[]));
  report.summary={groups:Object.keys(report.checks).length,rounds:rounds.length,
    rows:rounds.reduce((n,x)=>n+x.cases.length,0),compilations:rounds.flatMap(x=>x.outputs).length,
    external:Object.values(report.externalOperations).reduce((n,k)=>n+k,0)};
  fs.writeFileSync(join(output, 'report.json'),JSON.stringify(report,null,2)+'\n');
});
