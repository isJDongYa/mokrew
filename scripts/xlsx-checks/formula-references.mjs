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
import { installed, documentCheck } from '../document-check.mjs';
import assert from 'node:assert/strict';
import {readFileSync} from 'node:fs';
import { join } from 'node:path';
import {test} from 'node:test';
import {strFromU8,strToU8,zipSync,unzipSync} from 'fflate';
import { xlsxPart, createXlsxDocumentSession as open, createEmptyXlsxDocumentSession as blank } from '../xlsx-session.mjs';

const checkFiles = documentCheck('xlsx', 'formula-references');
const fixtures=checkFiles.fixtures;
const {parseXlsxFormula:parse,serializeXlsxFormula:print,rewriteXlsxFormulaNames}=await installed('document/dist/xlsx/formula-language.js');
const {showR1C1Formula:show,readR1C1Formula:read}=await installed('growth.document.xlsx/dist/ui/sheet-reference-notation.js');
const {rewriteXlsxFormulaSheetReference:rewrite,translateXlsxFormulaA1References:translate}=await xlsxPart('spreadsheet/formulaReferences.js');
const {xlsxCommands:catalog}=await xlsxPart('ast/contract.js');
const id=i=>'workbook:sheet:'+i;
const wb=(book,kind,fields)=>book.apply({kind:'workbook.'+kind,...fields});
const add=(book,name)=>wb(book,'addSheet',{name});
const set=(i,cell,value)=>({kind:'sheet.setCell',sheet:id(i),cell,value});
const put=(i,cell,text)=>({...set(i,cell,null),formula:{kind:'normal',text}});
const batch=(book,...commands)=>book.apply({kind:'document.batch',commands});
const info=(book,i,scope,cell)=>book.readWorkbookView({view:'xlsx-agent-ast',selector:{scope,sheetId:id(i),cell}}).xlsx;
const get=(book,i,cell)=>info(book,i,'cell',cell).cell;
const vals=(book,i,refs)=>refs.split(' ').map(cell=>get(book,i,cell).value);
const xml=(bytes,path='xl/worksheets/sheet1.xml')=>strFromU8(unzipSync(bytes)[path]);
function copies(book,check) {
  for(const mode of ['incremental','full']) {
    const bytes=book.compile({mode}).bytes;
    const next=open('references.xlsx',bytes);
    try{check(next,bytes,mode);}finally{next.close()}
  }
}
const make=(t,profile)=>{
  const doc=blank();t.after(()=>doc.close());
  if (profile==='strict') doc.apply({kind:'document.setConformance',conformance:'strict'});
  return doc;
};
const name=(book,name,formula,scope)=>wb(book,'upsertDefinedName',{name,formula,...(scope?{scopeSheetId:id(scope)}:{})});
const rename=(book,name,newName,scope)=>wb(book,'renameDefinedName',{name,newName,...(scope?{scopeSheetId:id(scope)}:{}),
  argumentProfile:'name=string,newName=string'+(scope?',scopeSheetId=string':''),commandVersion:1});

test('S-40.1 Formula source, typed caches, entities, comparison and all eight standard error constants survive both profiles',t=>{
  const errors=['#DIV/0!','#N/A','#NAME?','#NULL!','#NUM!','#REF!','#VALUE!','#GETTING_DATA'];
  const sources=['  sUm( a1:a3   a2:b2 , 1e-02 )  ','" <a>  ""a"" & b " & "Z"','A1<>A2','A1>=100',...errors];
  for (const profile of ['transitional','strict']) {
    const book=make(t,profile);
    batch(book,set(1,'A1',2),set(1,'A2',4),set(1,'A3',8),...sources.map((text,i)=>put(1,'D'+(i+1),text)));
    const check=(active,bytes)=>{
      for(const [i,text] of sources.entries()){
        const cell='D'+(i+1), descriptor=info(active,1,'syntax',cell);
        assert.equal(descriptor.source,text);
        assert.deepEqual(parse(print(parse(text))),parse(text));
        assert.deepEqual(descriptor.expression,parse(text));
      }
      assert.deepEqual(vals(active,1,'D1 D2 D3 D4'),[4.01,' <a>  "a" & b Z',true,false]);
      assert.deepEqual(errors.map((_,i)=>get(active,1,'D'+(i+5)).value),errors);
      if (bytes) {
        const text=xml(bytes);
        assert.ok(text.includes('<f xml:space="preserve">'+sources[0]+'</f><v>4.01</v>'));
        assert.match(text,/<c r="D2" t="str"><f>" &lt;a&gt;  ""a"" &amp; b " &amp; "Z"<\/f>/u);
        assert.ok(text.includes('<c r="D3" t="b"><f>A1&lt;&gt;A2</f><v>1</v>'));
        assert.ok(text.includes('<c r="D4" t="b"><f>A1&gt;=100</f><v>0</v>'));
        for(const [i,error] of errors.entries())assert.ok(text.includes('<c r="D'+(i+5)+'" t="e"><f>'+error+'</f><v>'+error+'</v>'));
      }
    };
    check(book);copies(book,check);
  }
});

test('S-40.2 / C-061.1 R1C1 display and INDIRECT, A1 storage, mixed anchors, axes, strings and quoted sheets',t=>{
  const at={row:5,column:4};
  for (const [a1,r] of [
    ["='O''Brien'!$A1+A$1+$B$2+A1","='O''Brien'!R[-4]C1+R1C[-3]+R2C2+R[-4]C[-3]"],
    ['=SUM(1:1,$B:$C,B:$C)','=SUM(R[-4]:R[-4],C2:C3,C[-2]:C3)'],
    ["=SUM('Q1:Q3'!A1:B1)","=SUM('Q1:Q3'!R[-4]C[-3]:R[-4]C[-2])"],
    ['=SUM(Table1[RC],A1,"RC[-2]")','=SUM(Table1[RC],R[-4]C[-3],"RC[-2]")'],
    ['=SUM(($A1:B$3,$B1:C2))','=SUM((R[-4]C1:R3C[-2],R[-4]C2:R[-3]C[-1]))'],
  ]){assert.equal(show(a1,at),r);assert.equal(read(r,at),a1)}
  assert.equal(read('=R[-5]C',at),'=#REF!');
  assert.equal(translate('$A1+A$1+$B$2+A1+"A1"',2,1),'$A3+B$1+$B$2+B3+"A1"');
  const book=make(t);wb(book,'setCalculation',{referenceMode:'R1C1'});
  batch(book,set(1,'A1',2),set(1,'B2',5),put(1,'D5',read('=R[-4]C1+R1C[-3]+R2C2+R[-4]C[-3]',at).slice(1)),
    put(1,'D6','INDIRECT("R[-4]C[-2]",FALSE)'),put(1,'D7','INDIRECT("R[-8]C1",FALSE)'));
  const check=(active,bytes)=>{
    assert.deepEqual(vals(active,1,'D5 D6 D7'),[11,5,'#REF!']);
    assert.equal(active.ast().workbook.calculation.referenceMode,'R1C1');
    if (bytes){
      assert.match(xml(bytes,'xl/workbook.xml'),/refMode="R1C1"/u);
      assert.ok(xml(bytes).includes('<f>$A1+A$1+$B$2+A1</f>'));
    }
  };
  check(book);copies(book,check);
});

function spanBook(t){
  const book=make(t);
  for(const label of ['East','Center','West','Other'])add(book,label);
  name(book,'Through','SUM(East:West!$A$1)');
  const forms=['SUM(East:West!A1)','SUM(East:West!A1:A3)','SUM(East:West!A:A)','SUM(East:West!1:1)',
    'SUM(West:East!A1)','SUM(East:West!$A$1:$B$2)','Through','SUM((East!A1,West!A1))','East!A1','"East:West!A1"'];
  batch(book,...[2,3,4,5].map(i=>set(i,'A1',i*10)),...forms.map((text,i)=>put(1,'D'+(i+1),text)));
  return book;
}
const span=(book,n,union=60,first=20)=>{
  assert.deepEqual(vals(book,1,'D1 D2 D3 D4 D5 D6 D7 D8 D9 D10'),[n,n,n,n,n,n,n,union,first,'East:West!A1']);
};
test('C-061.2 Reorder, insert, copy and delete members of an interval, then edit a newly included sheet',t=>{
  const b=spanBook(t);span(b,90);
  wb(b,'moveSheet',{sheetId:id(3),position:3});span(b,60);copies(b,active=>span(active,60));
  assert.ok(b.undo());span(b,90);assert.ok(b.redo());span(b,60);
  wb(b,'moveSheet',{sheetId:id(5),position:2});span(b,110);
  b.apply(set(5,'A1',80));span(b,140);
  wb(b,'deleteSheet',{sheetId:id(5)});span(b,60);
  wb(b,'copySheet',{sheetId:id(3),name:'Extra',position:2});span(b,90);
  copies(b,active=>span(active,90));
});
test('C-061.3 Reverse either endpoint, delete endpoints or direct targets, and keep unrelated references unchanged',t=>{
  for(const [target,position,total] of [[2,3,70],[4,1,50]]) {
    const b=spanBook(t);
    wb(b,'moveSheet',{sheetId:id(target),position});span(b,total);copies(b,active=>span(active,total));
    assert.ok(b.undo());span(b,90);
  }
  const b=spanBook(t);
  wb(b,'renameSheet',{sheetId:id(2),name:"East '26"});
  assert.equal(get(b,1,'D1').formula.text,"SUM('East ''26:West'!A1)");
  wb(b,'deleteSheet',{sheetId:id(2)});span(b,70,'#REF!','#REF!');
  assert.equal(get(b,1,'D1').formula.text,"SUM('Center:West'!A1)");
  wb(b,'deleteSheet',{sheetId:id(4)});span(b,30,'#REF!','#REF!');
  assert.equal(get(b,1,'D1').formula.text,"SUM('Center'!A1)");
  wb(b,'deleteSheet',{sheetId:id(3)});span(b,'#REF!','#REF!','#REF!');
  copies(b,active=>span(active,'#REF!','#REF!','#REF!'));
  for(const [error,sheet] of [['#DIV/0!','0'],['#REF!','REF'],['#VALUE!','VALUE'],['#NUM!','NUM'],['#NULL!','NULL']])
    assert.equal(rewrite('IFERROR('+error+','+sheet+'!A1)',sheet,'New'),"IFERROR("+error+",'New'!A1)");
  assert.equal(rewrite('[2]East!A1+East!A1+"East!A1"','East','New'),"[2]East!A1+'New'!A1+\"East!A1\"");
});

for (const strict of [false,true]) test('S-40.3 / C-062.1 '+(strict?'Strict':'Transitional')+
    ' names, calculated columns and totals preserve whitespace and scope across name and sheet renames',t=>{
  const file=join(fixtures,'xlsx-04-tables-validation-review.xlsx');
  const s=strict?make(t,'strict'):open(file,readFileSync(file));
  if(strict) s.apply({kind:'sheet.addTable',sheetId:id(1),name:'ReviewRecords',range:'C1:E3',columns:['Remarks','Severity','Status']});
  else t.after(()=>s.close());
  const qualified=text=>strict?text.replaceAll('x:',''):text;
  const table='xl/tables/table1.xml', wbPath='xl/workbook.xml';
  const [first]=s.ast().workbook.sheets;
  const quoted="'"+first.name.replaceAll("'","''")+"'!";
  for (const [key,scope] of [['PrimaryRate',undefined],['LocalRate',1],['PlainRate',undefined]])
    name(s,key,'  '+quoted+'$C$4   ',scope);
  const parts=unzipSync(s.save());
  let raw=strFromU8(parts[wbPath]);
  raw=raw.replace(/(<[^<>]*definedName\b[^<>]*name="LocalRate"[^<>]*)xml:space="preserve"/u,'$1xml:space="default"')
    .replace(/(<[^<>]*definedName\b[^<>]*name="PlainRate"[^<>]*) xml:space="preserve"/u,'$1');
  parts[wbPath]=strToU8(raw);
  const spaces=[' xml:space="preserve"',' xml:space="default"',''];
  let original=strFromU8(parts[table]);
  for(const [i,key] of ['Remarks','Severity','Status'].entries()) {
    const field='name="'+key+'"'+(strict?' totalsRowFunction="none"/>':' />');
    assert.ok(original.includes(field));
    original=original.replace(field,qualified('name="'+key+'" totalsRowFunction="custom"><x:calculatedColumnFormula'+spaces[i]+
      '>  PrimaryRate  +  1  </x:calculatedColumnFormula><x:totalsRowFormula'+spaces[i]+
      '>  SUM(PrimaryRate)  </x:totalsRowFormula></x:tableColumn>'));
  }
  parts[table]=strToU8(original);
  for(const [path,tag] of [[table,'calculatedColumnFormula'],[table,'totalsRowFormula'],[wbPath,'definedName']]){
    const data=strFromU8(parts[path]);
    const bad=data.replace(new RegExp('(<[^<>]*'+tag+'\\b[^<>]*xml:space=)"preserve"','u'),'$1"trim"');
    assert.notEqual(data,bad);
    assert.throws(()=>{
      const broken=open(file,Buffer.from(zipSync({...parts,[path]:strToU8(bad)})));
      try{rename(broken,'PrimaryRate','NewRate');broken.compile({mode:'full'})}finally{broken.close()}
    },/xml:space/u,tag);
  }
  const input=Buffer.from(zipSync(parts)),loaded=open(file,input);t.after(()=>loaded.close());
  assert.deepEqual(loaded.save(),input);
  rename(loaded,'PrimaryRate','NewRate');
  wb(loaded,'renameSheet',{sheetId:first.id,name:"New ' Sheet"});
  const check=(b,bytes)=>{
    const names=b.ast().workbook.definedNames;
    for(const [i,key] of ['NewRate','LocalRate','PlainRate'].entries()) {
      const item=names.find(n=>n.name===key);
      assert.equal(item.formula,"  'New '' Sheet'!$C$4   ");
      assert.equal(item.scope.sheetId,i===1?first.id:undefined);
      assert.equal(item.xmlSpace,['preserve','default',undefined][i]);
      if(bytes) {
        const attr=xml(bytes,wbPath).match(new RegExp('<[^<>]*definedName\\b[^<>]*name="'+key+'"([^<>]*)>','u'))[1];
        assert.equal(attr.match(/ xml:space="[^"]+"/u)?.[0]??'',spaces[i]);
        assert.ok(xml(bytes,table).includes(qualified('<x:calculatedColumnFormula'+spaces[i]+'>  NewRate  +  1  </x:calculatedColumnFormula>')));
        assert.ok(xml(bytes,table).includes(qualified('<x:totalsRowFormula'+spaces[i]+'>  SUM(NewRate)  </x:totalsRowFormula>')));
      }
    }
    const native=[...b.ast().worksheets.values()].flatMap(sheet=>sheet.tables).find(x=>x?.name==='ReviewRecords');
    assert.deepEqual(native.columns.slice(-3).map(c=>c.calculatedColumnFormula.text),Array(3).fill('  NewRate  +  1  '));
    assert.deepEqual(native.columns.slice(-3).map(c=>c.totalsRowFormula.text),Array(3).fill('  SUM(NewRate)  '));
    for(const key of ['calculatedColumnFormula','totalsRowFormula'])
      assert.deepEqual(['Remarks','Severity','Status'].map(column=>native.columns.find(c=>c.name===column)[key].xmlSpace),['preserve','default',undefined]);
  };
  check(loaded);copies(loaded,check);
});

test('C-062.2 Global and worksheet-local names resolve independently across LET initializers, LAMBDA bindings and captured values',t=>{
  const b=make(t);add(b,"Q2's Lab");add(b,'West');
  name(b,'Price','10');name(b,'Price','20',2);name(b,'TaxDue','Price*2');
  name(b,'MarkUp','LAMBDA(x,x+Price)');
  const texts=['Price','TaxDue',"'Q2''s Lab'!Price",'LET(Price,7,Price+1)','LAMBDA(Price,Price*2)(3)',
    'LET(mult,LAMBDA(x,x*Price),mult(3))','LET(Price,Price+1,LAMBDA(x,x+Price)(2))','"Price"&Price','MarkUp(5)'];
  batch(b,...texts.map((text,i)=>put(1,'D'+(i+1),text)),put(2,'D1','Price'),put(3,'D1','Price'));
  const expected=[10,20,20,8,6,30,13,'Price10',15];
  const refs='D1 D2 D3 D4 D5 D6 D7 D8 D9';
  assert.deepEqual(vals(b,1,refs),expected);
  rename(b,'pRiCe','Cost');
  assert.equal(get(b,2,'D1').formula.text,'Price');assert.equal(get(b,3,'D1').formula.text,'Cost');
  assert.ok(b.undo());assert.equal(get(b,1,'D1').formula.text,'Price');
  assert.ok(b.redo());assert.equal(get(b,1,'D1').formula.text,'Cost');
  rename(b,'Price','LocalCost',2);
  rename(b,'MarkUp','AddCost');
  const check=book=>{
    assert.deepEqual(vals(book,1,refs),expected);
    assert.equal(get(book,2,'D1').formula.text,'LocalCost');
    assert.equal(get(book,3,'D1').formula.text,'Cost');
    assert.deepEqual(refs.split(' ').map(ref=>get(book,1,ref).formula.text),[
      'Cost','TaxDue',"'Q2''s Lab'!LocalCost",'_xlfn.LET(_xlpm.Price,7,_xlpm.Price+1)','_xlfn.LAMBDA(_xlpm.Price,_xlpm.Price*2)(3)',
      '_xlfn.LET(_xlpm.mult,_xlfn.LAMBDA(_xlpm.x,_xlpm.x*Cost),_xlpm.mult(3))',
      '_xlfn.LET(_xlpm.Price,Cost+1,_xlfn.LAMBDA(_xlpm.x,_xlpm.x+_xlpm.Price)(2))','"Price"&Cost','AddCost(5)',
    ]);
    assert.equal(book.ast().workbook.definedNames.find(n=>n.name==='TaxDue').formula,'Cost*2');
  };
  check(b);copies(b,check);
  wb(b,'deleteDefinedName',{name:'Cost'});
  assert.deepEqual(vals(b,1,'D1 D2 D3 D4 D5 D6 D7'),['#NAME?','#NAME?',20,8,6,'#NAME?','#NAME?']);
  assert.equal(rewriteXlsxFormulaNames('LET(_xlpm.Price,1,_xlpm.Price)+Price+"Price"+[1]Sheet!Price',n=>n==='Price'?'Cost':n),
    'LET(_xlpm.Price,1,_xlpm.Price)+Cost+"Price"+[1]Sheet!Price');
});

test('C-062.3 Scoped moves, shadowing and deletion rebind only visible definitions and retain metadata',t=>{
  const b=make(t);add(b,'Source');add(b,'Target');
  name(b,'Amount','10');
  wb(b,'upsertDefinedName',{name:'Amount',formula:'20',scopeSheetId:id(2),comment:'local',hidden:true});
  batch(b,...[1,2,3].map(i=>put(i,'D1','Amount')),put(1,'E1','Source!Amount'));
  const check=(book,want)=>assert.deepEqual([...([1,2,3].map(i=>get(book,i,'D1').value)),get(book,1,'E1').value],want);
  check(b,[10,20,10,20]);
  wb(b,'moveDefinedNameScope',{name:'Amount',scopeSheetId:id(2),destinationScopeSheetId:id(3),commandVersion:1,
    argumentProfile:'destinationScopeSheetId=string,name=string,scopeSheetId=string'});
  check(b,[10,10,20,'#NAME?']);
  const verify=book=>{
    check(book,[10,10,20,'#NAME?']);
    const n=book.ast().workbook.definedNames.find(n=>n.scope.sheetId===id(3));
    assert.equal(n.comment,'local');assert.equal(n.hidden,true);
  };
  copies(b,verify);
  assert.throws(()=>wb(b,'moveDefinedNameScope',{name:'Amount',scopeSheetId:id(3)}),/已有名称/u);
  wb(b,'deleteDefinedName',{name:'Amount'});
  check(b,['#NAME?','#NAME?',20,'#NAME?']);
  wb(b,'moveDefinedNameScope',{name:'Amount',scopeSheetId:id(3),commandVersion:1,argumentProfile:'name=string,scopeSheetId=string'});
  check(b,[20,20,20,'#NAME?']);
  wb(b,'moveDefinedNameScope',{name:'Amount',destinationScopeSheetId:id(2),commandVersion:1,argumentProfile:'destinationScopeSheetId=string,name=string'});
  check(b,['#NAME?',20,'#NAME?',20]);
  wb(b,'deleteDefinedName',{name:'Amount',scopeSheetId:id(2)});
  copies(b,book=>check(book,Array(4).fill('#NAME?')));
});

test('C-062.4 Bad names, collisions, shadow capture and incomplete explicit profiles leave the source unchanged',t=>{
  const b=make(t);name(b,'Price','3');name(b,'Other','7');name(b,'Local','6',1);
  b.apply(put(1,'B1','LET(Shadow,8,Price+Shadow)'));
  const previous=b.ast(),saved=b.save();
  for(const dest of ['Other','TRUE','A1','R1C1','invalid name','_xlnm.Print_Area','Shadow','Local']){
    assert.throws(()=>rename(b,'Price',dest));
    assert.strictEqual(b.ast(),previous);assert.deepEqual(b.save(),saved);
  }
  assert.throws(()=>wb(b,'renameDefinedName',{name:'Price',commandVersion:1,argumentProfile:'name=string,newName=string'}),{code:'XLSX_INVALID_ARGUMENT'});
  const entry=catalog.find(x=>x.kind==='workbook.renameDefinedName');
  assert.deepEqual([entry.permission,entry.readPolicy,entry.agent,entry.human,entry.headless],['write','checkpoint',true,true,true]);
  assert.equal(entry.profiles.length,2);
});
