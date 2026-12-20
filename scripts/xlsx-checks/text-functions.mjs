import { documentCheck } from '../document-check.mjs';
import assert from 'node:assert/strict';
import {test,after} from 'node:test';
import {writeFileSync} from 'node:fs';
import {unzipSync,zipSync,strFromU8,strToU8} from 'fflate';
import {blank,open,sheet,set,formula,batch,range,read,recalc,round,roundMatrices,sha} from '../xlsx-function-roundtrip.mjs';

const checkFiles = documentCheck('xlsx', 'text-functions');

const file='text.xlsx',part='xl/worksheets/sheet1.xml';
const options={preview:false,formulaEnvironment:{locale:'zh-CN'}};
const extension=new Set('ARRAYTOTEXT CONCAT DETECTLANGUAGE FORMATNUMBER NUMBERVALUE REGEXEXTRACT REGEXREPLACE REGEXTEST TEXTAFTER TEXTBEFORE TEXTJOIN TEXTSPLIT TRANSLATE UNICHAR UNICODE VALUETOTEXT'.split(' '));
const qualified=(name,text)=>extension.has(name)?'_xlfn.'+text:text;
const query=(s,scope,cell)=>s.readWorkbookView({view:'xlsx-agent-ast',selector:{scope,sheetId:sheet,cell}}).xlsx.items;
const bad='#VALUE!',na='#N/A',div='#DIV/0!';
const repeat=n=>Array(n).fill('"x"').join(',');
const cases=[];
function add(name,args,start,first,change,second,examples){
  const expr=arg=>name+'('+arg+')';
  const checks=[...examples,['',bad]];
  if(!['ARRAYTOTEXT','VALUETOTEXT'].includes(name))checks.push([args.replace('A1','1/0'),div]);
  assert.equal(new Set(checks.map(([v])=>v)).size,checks.length,name+' repeated input');
  cases.push({name,expr:expr(args),start,first,change,second,examples:checks.map(([arg,value])=>[expr(arg),value])});
}
add('ARRAYTOTEXT','A1:B2,1','甲','{"甲","a";2,"b"}','é','{"é","a";2,"b"}',[
  ['{1,"x";TRUE,FALSE}','1, x, TRUE, FALSE'],['{1,"x";TRUE,FALSE},1','{1,"x";TRUE,FALSE}'],
  ['{"a""b",#N/A},1','{"a""b",#N/A}'],['"",1','{""}'],['1,2',bad],['1,1/0',div],
  ['REPT("a",32764),1',bad],['1,1,1',bad]]);
add('BAHTTEXT','A1',1234,'หนึ่งพันสองร้อยสามสิบสี่บาทถ้วน',21.21,'ยี่สิบเอ็ดบาทยี่สิบเอ็ดสตางค์',[
  ['0','ศูนย์บาทถ้วน'],['-11.5','ลบสิบเอ็ดบาทห้าสิบสตางค์'],['0.01','หนึ่งสตางค์'],
  ['1.995','สองบาทถ้วน'],['1000000','หนึ่งล้านบาทถ้วน'],['"x"',bad],['1,2',bad]]);
add('CONCAT','A1,B1:B3','甲','甲ab','Ａ','Ａab',[
  ['{1,"乙";FALSE,"x"}','1乙FALSEx'],['"","a",""','a'],['"x",1/0',div],
  [repeat(253),'x'.repeat(253)],[repeat(254),bad],['REPT("a",32767),"x"',bad]]);
add('CONCATENATE','"(",A1,")"',3,'(3)','文字','(文字)',[
  ['3," + ",4," = ",3+4','3 + 4 = 7'],['"a","",FALSE','aFALSE'],[repeat(255),'x'.repeat(255)],
  [repeat(256),bad],['REPT("a",32767),"x"',bad]]);
add('DOLLAR','A1',1234.565,'￥1,234.57',-1.005,'￥-1.01',[
  ['125,-1','￥130'],['123.456,1.8','￥123.5'],['0,0','￥0'],['"x"',bad],['1,32767',bad],['1,1,1',bad]]);
add('FINDB','"A",A1','中A',3,'Ｂ中A',5,[
  ['"A","中a"',bad],['"A","中A",2',3],['"A","A中A",2',4],['"","中A",2',2],
  ['"de","abcdef"',4],['"*","中*"',3],['"a","a",0',bad],['"x","abc",5',bad],['"x"',bad]]);
add('FIXED','A1,2,TRUE',1234.565,'1234.57',-1.005,'-1.01',[
  ['1234567','1,234,567.00'],['1234567.555555,4,TRUE','1234567.5556'],['.555555,10','0.5555550000'],
  ['1234567,-3','1,235,000'],['1234,,TRUE','1234.00'],['125,-1.9','130'],['1,2,"x"',bad],['1,1,1,1',bad]]);
add('FORMATNUMBER','A1,"0.00"" hours"""',12.5,12.5,1.25,1.25,[
  ['"abc","0.00"','abc'],['FALSE,"0"',false],['12.5',12.5],['1,42',bad],['1,"0;0;0;0;0"',bad],['1,1/0',div],['1,"0",1',bad]]);
add('LEFTB','A1,2','中A','中','A中','A ',[
  ['"ABC"','A'],['"中"',' '],['"中",0',''],['"中A",20','中A'],['"abc",1.9','a'],['"ｶＡ",1','ｶ'],
  ['"",2',''],['"中",-1',bad],['"中",2,2',bad]]);
add('LENB','A1','中A',3,'ｶＡé',5,[
  ['""',0],['"abcd"',4],['"中文Ａ１"',8],['"ｶﾞ"',2],['"𠀀A"',3],['"é"',2],['"x","y"',bad]]);
add('MIDB','A1,2,2','A中B','中','中A',' A',[
  ['"abcdef",3,2','cd'],['"A中",2,1',' '],['"中A",5,1',''],['"中A",3,10','A'],['"abc",2,0',''],
  ['"a",0,1',bad],['"a",1,-1',bad],['"a",1',bad]]);
add('NUMBERVALUE','A1,",","."','1.234,56',1234.56,'3,5%%',.00035,[
  ['"1,234.5"',1234.5],['""',0],['" 2 5x5 ","xx","."',25.5],['"2.500,27",",,",".."',2500.27],
  ['"2,5,0",",","."',bad],['"3,5.1",",","."',bad],['"1.5",",","_"',bad],['"x"',bad],['"1",",",","',bad],
  ['"3.5%"',.035],['"2e3"',2000],['1,2,3,4',bad]]);
add('PHONETIC','A1','東京','東京','大阪','大阪',[
  ['B1:B3','a'],['(B1,B3)',na],['B3',''],['A2',''],['"字"','字'],['1',bad],['"a","b"',bad]]);
add('REGEXEXTRACT','A1,"[0-9]+",1','中12ab07',[['12','07']],'ab42',[['42']],[
  ['"ab12","[0-9]+"','12'],['"ab12","([A-Z]+)([0-9]+)",2,1',[['ab','12']]],
  ['"甲甲","\\p{Script=Han}+"','甲甲'],['"abc","z"',na],['"abc","("',bad],
  ['"a","a",3',bad],['"abc","b",,2',bad],['"x"',bad]]);
add('REGEXREPLACE','A1,"([a-z]+)([0-9]+)","$2:$1",-1,1','AB12-cd34','AB12-34:cd','z9','9:z',[
  ['"a1b2","[0-9]","x"','axbx'],['"a1b2","[0-9]","x",1','axb2'],['"a1","b","x"','a1'],
  ['"中aA","a","X",,1','中XX'],['"x","(","x"',bad],['"x","x","y",,2',bad],
  ['"x","x"',bad],['"aa","a",REPT("x",17000)',bad]]);
add('REGEXTEST','A1,"^abc"','abc',true,'Abc',false,[
  ['"Abc","^abc",1',true],['"中","^.$"',true],['"","^$"',true],['"abc","(?i)^A"',true],
  ['"b","["',bad],['"abc","a",3',bad],['"a"',bad]]);
add('REPLACEB','A1,1,2,"x"','中A','xA','A中','x ',[
  ['"abc",5,2,"!"','abc!'],['"中文",3,0,"A"','中A文'],['"abc",2,20,"X"','aX'],
  ['"中",2,1,"A"',' A'],['"a",0,1,"x"',bad],['"a",1,-1,"x"',bad],
  ['REPT("a",32767),1,0,"x"',bad],['"a",1,1',bad]]);
add('RIGHTB','A1,2','A中','中','中A',' A',[
  ['"abc"','c'],['"中"',' '],['"中",0',''],['"中A",20','中A'],['"é",1','́'],['"Ａｶ",1','ｶ'],
  ['"",2',''],['"中",-1',bad],['"中",2,2',bad]]);
add('SEARCHB','"a",A1','中A',3,'Ｂ中a',5,[
  ['"de","abcdEF"',4],['"a","中A",2',3],['"?B","a中b"',2],['"~*","中*"',3],
  ['"x","中A"',bad],['"","中A",2',2],['"a","a",0',bad],['"x","abc",5',bad],['"x"',bad]]);
add('TEXT','A1,"0.0%"',.125,'12.5%',-.001,'-0.1%',[
  ['1234.567,"$#,##0.00"','$1,234.57'],['1.005,"0.00"','1.01'],['1234,"0000000"','0001234'],
  ['.5,"hh:mm"','12:00'],['DATE(2026,3,14),"yyyy-mm-dd"','2026-03-14'],['12200000,"0.00E+00"','1.22E+07'],
  ['"x","0"',bad],['1,"0;0;0;0;0"',bad],['1',bad]]);
for(const before of [false,true])add(before?'TEXTBEFORE':'TEXTAFTER','A1,"::",-1',
  '甲::乙::丙',before?'甲::乙':'丙','A::B',before?'A':'B',[
  ['"A-B-C","-"',before?'A':'B-C'],['"A-B-C","-",2',before?'A-B':'C'],
  ['"abCd","c",,1',before?'ab':'d'],['"abc","",1',before?'':'abc'],['"abc","",-1',before?'abc':''],
  ['"",",",1',before?'':na],['"abc","x",,,1',before?'abc':''],['"abc","x",,,,42',42],['"abc","x"',na],
  ['"abc","a",0',bad],['"abc","a",4',bad],['"a","a",1,2',bad],['"abc"',bad]]);
add('TEXTJOIN','"-",TRUE,A1,B1:B3','甲','甲-a-b',42,'42-a-b',[
  ['"-",FALSE,"A","","B"','A--B'],['{";",":"},TRUE,1,2,3,4','1;2:3;4'],
  ['"",TRUE,1,FALSE,"b"','1FALSEb'],['",","FALSE","a","","b"','a,,b'],
  ['",","x",1',bad],['"",TRUE',bad],['"",TRUE,'+repeat(252),'x'.repeat(252)],
  ['"",TRUE,'+repeat(253),bad],['"-",TRUE,REPT("a",32767),"x"',bad]]);
add('TEXTSPLIT','A1,",",";"','甲,乙;丙',[['甲','乙'],['丙',na]],'a;b',[['a'],['b']],[
  ['"a,b",","',[['a','b']]],['"a;b",,";"',[['a'],['b']]],['"abXcdxEF","x",,,1',[['ab','cd','EF']]],
  ['"a,,b",",",,TRUE',[['a','b']]],['"a,,b",","',[['a','','b']]],['"a,b;c",",",";",,,0',[['a','b'],['c',0]]],
  ['"中|文,a",{"|",","}',[['中','文','a']]],['"a,b",{",",#N/A}',na],['"x",""',bad],['"a","a",,,2',bad],['"x"',bad]]);
add('UNICHAR','A1',20013,'中',128512,'😀',[
  ['65.9','A'],['32',' '],['0',bad],['-1',bad],['55296',na],['57343',na],['1114112',bad],['1,2',bad]]);
add('UNICODE','A1','甲A',30002,'😀A',128512,[
  ['" "',32],['"é"',101],['"Ａ"',65313],['"𠀀"',131072],['""',bad],['1,2',bad]]);
add('VALUE','A1','￥1,234.5',1234.5,'(42.5)',-42.5,[
  ['"$1,000"',1000],['"23-Mar-2002"',37338],['"16:48:00"',.7],['"1e3"',1000],
  ['"12.5%"',.125],['"12,34"',bad],['"abc"',bad],['""',bad],['"1","x"',bad]]);
add('VALUETOTEXT','A1,1','a"b','"a""b"',true,'TRUE',[
  ['123.5','123.5'],['"中"','中'],['"x",1','"x"'],['{1,"a";FALSE,2},1',[['1','"a"'],['FALSE','2']]],
  ['1,1/0',div],['1,2',bad],['1,0,1',bad],['REPT("a",32767),1',bad]]);

assert.equal(cases.length,28);
const report={names:cases.map(c=>c.name),examples:cases.reduce((n,c)=>n+c.examples.length,0),cases:[],offline:[],supplement:[]};
function links(t,ref,size=1){
  assert.ok(query(t,'precedents',ref).some(p=>p.sheetId===sheet&&p.left===1&&p.top===1&&p.right===size&&p.bottom===size));
  assert.ok(query(t,'dependents','A1').some(p=>p.sheetId===sheet&&p.cell===ref&&p.direct));
}
const outputs=result=>result.outputs.map(({mode,sha256})=>({mode,sha256}));
for(const strict of [false,true])for(const {name,expr,start,first,change,second,examples} of cases){
  test((strict?'Strict ':'Transitional ')+name,()=>{
    const s=blank(file,options),texts=[expr,...examples.map(e=>e[0])];
    const formulas=texts.map((text,i)=>['D'+(1+i*4),qualified(name,text)]);
    const record={name,strict,formulas,expected:examples.map(e=>e[1]),states:[]};
    try{
      if(strict)s.apply({kind:'document.setConformance',conformance:'strict'});
      batch(s,set('A1',start),set('A2',2),range('B1',[['a'],['b']]),...texts.map((text,i)=>formula(formulas[i][0],text)));
      for(const [index,[a,expected]] of [[start,first],[change,second],[start,first]].entries()){
        if(index)s.apply(set('A1',a));
        const matrices={};
        const checks=formulas.map(([ref,text],i)=>{
          const value=i?examples[i-1][1]:expected;
          if(Array.isArray(value))matrices[ref]=value;
          return [ref,text,Array.isArray(value)?value[0][0]:value];
        });
        const result=roundMatrices(s,file,options,checks,matrices,t=>{
          const before=t.state();
          assert.equal(t.ast().workbook.conformance,strict?'strict':'transitional');
          assert.equal(read(t,'A1').value,a);
          links(t,'D1',name==='ARRAYTOTEXT'?2:1);
          for(const [ref,text] of checks)if(t!==s)assert.equal(read(t,ref).resultSource,'part-cache',text);
          for(const [anchor,rows] of Object.entries(matrices)){
            const row=Number(anchor.slice(1));
            for(const [i,line] of rows.entries())for(const [j,value] of line.entries()){
              const c=read(t,String.fromCharCode(68+j)+(row+i));
              if(typeof value==='string'&&!value.startsWith('#')){
                const kinds=i||j?['inlineString','formulaString']:['formulaString'];
                assert.ok(kinds.includes(c.valueKind),anchor+' '+c.valueKind);
              }else assert.equal(c.valueKind,typeof value==='string'?'error':typeof value,anchor);
            }
            assert.equal(read(t,String.fromCharCode(68+rows[0].length)+row).value,null,anchor+' extra column');
            assert.equal(read(t,'D'+(row+rows.length)).value,null,anchor+' extra row');
          }
          if(name==='FORMATNUMBER'){
            assert.equal(read(t,'D1').formattedValue,a.toFixed(2)+' hours');
            assert.equal(read(t,'D1').preferredFormat,'0.00" hours"');
          }
          assert.deepEqual(t.state(),before);
        });
        record.states.push({a,expected,values:result.values,outputs:outputs(result)});
      }
      assert.notEqual(record.states[0].values[0],record.states[1].values[0]);
      assert.deepEqual(record.states[0].values,record.states[2].values);
      report.cases.push(record);
    }finally{s.close()}
  });
}

for(const strict of [false,true])for(const [name,args,cache] of [
  ['TRANSLATE','A1,"en","zh-Hans"','猫'],['DETECTLANGUAGE','A1','en'],
]){
  test((strict?'Strict ':'Transitional ')+name+' preserves imported caches offline',()=>{
    const s=blank(file,options),expr=name+'('+args+')',stored=qualified(name,expr);
    const result={name,strict,stored,cache,states:[]};
    try{
      if(strict)s.apply({kind:'document.setConformance',conformance:'strict'});
      batch(s,set('A1','cat'),{...formula('D1',expr),value:cache},formula('D2',name+'(A1)'));
      // Neither authoring nor recalculation should fabricate a translation.
      for(const [i,a] of ['cat','dog','cat'].entries()){
        if(i)s.apply(set('A1',a));
        const roundtrip=round(s,file,options,[['D1',stored,cache],['D2',qualified(name,name+'(A1)'),null]],t=>{
          for(const ref of ['D1','D2']){
            links(t,ref);
            const c=read(t,ref);
            assert.equal(c.calculationIssue.code,'#BLOCKED!');
            assert.equal(c.calculationIssue.state,ref==='D1'?'cached':'pending');
            assert.deepEqual(c.providers,[{name,source:'blocked',status:'disabled',network:false}]);
          }
        });
        result.states.push({a,values:roundtrip.values,outputs:outputs(roundtrip)});
      }
      report.offline.push(result);
    }finally{s.close()}
  });
}

test('FORMATNUMBER retains numeric value, style precedence, referenced code and mixed array',()=>{
  const s=blank(file,{...options,preview:true});
  const runs=[];
  try{
    const data=[
      ['D1','_xlfn.FORMATNUMBER(A1,B1)',12.5],
      ['E1','_xlfn.FORMATNUMBER(D1)',12.5],
      ['F1','D1+1',13.5],['G1','ISNUMBER(D1)',true],['H1','SUM(D1,1)',13.5],
      ['I1','_xlfn.FORMATNUMBER(A1,B1)',12.5],
      ['J1','_xlfn.FORMATNUMBER(A1:A4,B1)',12.5],
      ['O1','_xlfn.FORMATNUMBER(A1:A2,{"0.00";"0%"})',12.5],['P1','_xlfn.FORMATNUMBER(A1:A2,B1:B2)',12.5],
      ['Q1','_xlfn.FORMATNUMBER(B7)',0],['R1','_xlfn.FORMATNUMBER(B7,"0.00")',0],
      ['L1','_xlfn.FORMATNUMBER(A1,"")',12.5],['M1','D1',12.5],['N1','M1',12.5],
      ['K1','_xlfn.FORMATNUMBER(DATE(2026,3,14),"yyyy-mm-dd")',46095],
    ];
    batch(s,range('A1',[[12.5],[2],['x'],[true]]),set('B1','0.00'),set('B2','0%'),
      ...data.map(([cell,text])=>formula(cell,text.replace('_xlfn.',''))),
      {kind:'sheet.setRangeStyle',sheetId:sheet,range:'I1',style:{numberFormat:'0%'}});
    for(const [i,[fmt,expected,second]] of [['0.00','12.50','2.00'],['0.0" kg"','12.5 kg','2.0 kg'],['0.00','12.50','2.00']].entries()){
      if(i)s.apply(set('B1',fmt));
      const result=roundMatrices(s,file,{...options,preview:true},data,{J1:[[12.5],[2],['x'],[true]],O1:[[12.5],[2]],P1:[[12.5],[2]]},t=>{
        for(const [ref,display] of [['D1',expected],['E1','12.5'],['F1','13.5'],['I1','1250%'],['J1',expected],['J2',second],['K1','2026-03-14'],['L1',''],['M1',expected],['N1',expected],['O1','12.50'],['O2','200%'],['P1',expected],['P2','200%'],['Q1','0'],['R1','0.00']]){
          assert.equal(read(t,ref).formattedValue,display,ref+' '+fmt);
        }
        for(const ref of ['D1','I1','J1','J2'])assert.equal(read(t,ref).preferredFormat,fmt,ref);
        for(const ref of ['E1','F1','G1','H1','J3','J4'])assert.equal(read(t,ref).preferredFormat,undefined,ref);
      });
      runs.push({fmt,expected,second,outputs:outputs(result)});
    }
    report.supplement.push({name:'FORMATNUMBER',data,runs});
  }finally{s.close()}
});

test('PHONETIC reads inline and shared furigana runs, upper left, and replacement',()=>{
  const s=blank(file,options),runs=[];
  try{
    const execute=tokyo=>{
      const item=tokyo?{kind:'rich',runs:[{text:'東'},{text:'京'}],phoneticRuns:[{start:0,end:1,text:'トウ'},{start:1,end:2,text:'キョウ'}]}
        :{kind:'rich',runs:[{text:'大'},{text:'阪'}],phoneticRuns:[{start:0,end:2,text:'オオサカ'}]};
      const expected=tokyo?'トウキョウ':'オオサカ';
      const checks=[['D1','PHONETIC(A1)',expected],['D2','PHONETIC(A2)',expected],['D3','PHONETIC(A1:A2)',expected]];
      batch(s,{kind:'sheet.setTypedCell',sheetId:sheet,cell:'A1',content:{kind:'inlineString',value:item}},
        {kind:'sheet.setSharedString',sheetId:sheet,cell:'A2',item},...(runs.length?[]:checks.map(([ref,text])=>formula(ref,text))));
      runs.push({checks,outputs:outputs(round(s,file,options,checks))});
    };
    execute(true);execute(false);execute(true);
    report.supplement.push({name:'PHONETIC',runs});
  }finally{s.close()}
});

test('localized display, strict escaping, typed error text and 32767 boundary',()=>{
  const runs=[];
  for(const locale of ['zh-CN','en-US','de-DE']){
    const env={...options,formulaEnvironment:{locale}},s=blank(file,env);
    const german=locale==='de-DE';
    const data=[
      ['D1','VALUE(A1)',1234.5],['D2','_xlfn.NUMBERVALUE(A1)',1234.5],
      ['D3','FIXED(1234.5)',german?'1.234,50':'1,234.50'],
      // The explicit workbook format uses the renderer's existing mask convention (K061 K066).
      ['D4','TEXT(1234.5,"#,##0.00")','1,234.50'],['D13','TEXT(12.5,"0.00")','12.50'],
      ['D5','LEN(_xlfn.CONCAT(REPT("a",32766),"b"))',32767],
      ['D6','LEN(_xlfn.TEXTJOIN("-",TRUE,REPT("a",32765),"b"))',32767],
      ['D7','LEN(CONCATENATE(REPT("a",32766),"b"))',32767],
      ['D8','LEN(_xlfn.VALUETOTEXT(REPT("a",32765),1))',32767],
      ['D9','LEN(_xlfn.ARRAYTOTEXT(REPT("a",32763),1))',32767],
      ['D10','LEN(_xlfn.VALUETOTEXT(1/0,1))',7],
      ['D11','LEN(_xlfn.ARRAYTOTEXT(1/0))',7],
    ];
    if(!german)data.push(['D12','DOLLAR(-1.005)',locale==='zh-CN'?'￥-1.01':'($1.01)']);
    try{
      batch(s,set('A1',german?'1.234,5':'1,234.5'),...data.map(([ref,text])=>formula(ref,text.replaceAll('_xlfn.',''))),
        formula('E1','VALUETOTEXT(1/0,1)'),formula('E2','ARRAYTOTEXT(1/0)'));
      const result=round(s,file,env,data,t=>{
        for(const ref of ['E1','E2']){
          assert.equal(read(t,ref).valueKind,'formulaString');
          assert.equal(read(t,ref).value,div);
        }
      });
      runs.push({locale,data,outputs:outputs(result)});
    }finally{s.close()}
  }
  report.supplement.push({name:'locales',runs});
});

test('source spellings survive both compilers, independent External copy and predecessor restoration',()=>{
  const s=blank(file,options);
  const rows=cases.filter(c=>extension.has(c.name)).map(c=>c.name==='ARRAYTOTEXT'?
    {...c,expr:'ARRAYTOTEXT(A1,1)',first:'{"甲"}',second:'{"é"}'}:c);
  let source;
  try{
    batch(s,range('B1',[['a'],['b']]),...rows.map(({start},i)=>set('A'+(i+1),start)),...rows.map(({expr},i)=>formula('D'+(i*4+1),expr.replaceAll('A1','A'+(i+1)))));
    recalc(s);
    const parts=unzipSync(s.compile({mode:'full'}).bytes);
    const xml=strFromU8(parts[part]);
    assert.equal(xml.match(/_xlfn\./gu)?.length,rows.length);
    parts[part]=strToU8(xml.replaceAll('_xlfn.',''));
    source=zipSync(parts,{mtime:new Date(2026,11,16)});
  }finally{s.close()}
  const original=sha(source),t=open(file,source,options),runs=[];
  try{
    for(const [index,changed] of [false,true,false].entries()){
      if(index)batch(t,...rows.map(({start,change},i)=>set('A'+(i+1),changed?change:start)));
      const matrices={};
      const checks=rows.map(({expr,first,second,name},i)=>{
        const ref='D'+(i*4+1),a=changed?second:first;
        if(Array.isArray(a))matrices[ref]=a;
        return [ref,expr.replaceAll('A1','A'+(i+1)),Array.isArray(a)?a[0][0]:a];
      });
      const result=roundMatrices(t,file,options,checks,matrices);
      const copies=[];
      for(const mode of ['incremental','full']){
        const exported=t.compile({mode,target:'compatible-copy',acceptFormulaTextChange:true});
        const copy=open(file,exported.bytes,options);
        try{
          recalc(copy);
          const targets=checks.map(([ref,,value])=>{
            assert.equal(read(copy,ref).value,value,ref);
            return read(copy,ref).formula.text;
          });
          copies.push({mode,targets,sha256:sha(exported.bytes)});
        }finally{copy.close()}
        for(const [ref,text] of checks)assert.equal(read(t,ref).formula.text,text);
      }
      runs.push({changed,checks,outputs:outputs(result),copies});
    }
    assert.equal(sha(source),original);
    report.supplement.push({name:'imported',original,runs});
  }finally{t.close()}
});
after(()=>{
  assert.equal(report.cases.length,56);
  assert.equal(report.offline.length,4);
  assert.equal(report.supplement.length,4);
  writeFileSync(checkFiles.output + '/report.json',JSON.stringify(report,null,2)+'\n');
});
