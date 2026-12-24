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
import { tree } from './document-check.mjs';
import assert from 'node:assert/strict';
import { readFileSync, readdirSync } from 'node:fs';
import { join, resolve } from 'node:path';
import { test } from 'node:test';
import { pathToFileURL } from 'node:url';
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate';

const fixtures=resolve(process.argv[2]??process.env.MOKREW_XLSX_FIXTURES??'../../test_echo_code/test1/__echoink_document_fixtures__/xlsx');
const load=name=>import(pathToFileURL(join(tree,'node_modules/@mokrew',name)));
const runtime='growth.document.xlsx/dist/engine/xlsxRuntime/';
const {createXlsxDocumentSession:open,createEmptyXlsxDocumentSession:blank}=await load(runtime+'session.js');
const {parseXlsxFormula:parse,serializeXlsxFormula:print,diagnoseXlsxFormula:diagnose,inspectXlsxFormula:inspect,visitXlsxFormula:walk}=await load('document/dist/xlsx/formula-language.js');
const {readXlsxCellFormulaSyntax:readSyntax}=await load(runtime+'ast/formulaSyntax.js');
const {parseOoxmlXml,findOoxmlElements}=await load('document/dist/opc/ooxml/xmlAst.js');
const sheet='workbook:sheet:1', part='xl/worksheets/sheet1.xml';
const set=(cell,value)=>({kind:'sheet.setCell',sheet,cell,value});
const put=(cell,text)=>({...set(cell,null),formula:{kind:'normal',text}});
const batch=(book,...commands)=>book.apply({kind:'document.batch',commands});
const query=(book,scope,cell,extra={})=>book.readWorkbookView({view:'xlsx-agent-ast',selector:{sheetId:sheet,scope,cell,...extra}}).xlsx;
const syntax=(book,cell,options)=>query(book,'syntax',cell,options);
const audit=(book,cell)=>book.readWorkbookView({view:'formulaAudit',sheet,direction:'precedents',cell});
const grid=book=>new Map(book.readWorkbookView({view:'grid',sheet,rowStart:1,rowCount:16,columnStart:1,columnCount:12})
  .rows.flatMap(row=>row.cells).map(cell=>[cell.ref,cell]));
const xml=bytes=>strFromU8(unzipSync(bytes)[part]);
const changeXml=(bytes,edit)=>{
  const parts=unzipSync(bytes);
  const old=strFromU8(parts[part]), text=edit(old);assert.notEqual(text,old);
  parts[part]=strToU8(text);
  return Buffer.from(zipSync(parts));
};
function reopens(book,verify) {
  for (const mode of ['incremental','full']) {
    const bytes=book.compile({mode}).bytes;
    const reopened=open('formula-syntax.xlsx',bytes);
    try {verify(reopened,xml(bytes),mode);}
    finally {reopened.close()}
  }
}
function roundtrip(text) {
  const first=parse(text);
  assert.deepEqual(parse(print(first)),first,text);
  assert.equal(print(first,{preserveSource:true}),text);
  return first;
}

test('C-060.1 Precedence, comparisons, literals, argument holes and reference operators retain structure and lexical text',()=>{
  const expressions=[
    '=  sUm( a1:a3   A2:a2 , +2 , -3 )  ','((2+3)*4)^2','1--3+-2%','2^3^2','2^(3^2)','10/5/2','-2^2','25%%',
    '1+2&"x"="3x"','"语言 ""引号""  " & "💡"','1<>2','A1<=B2','A1>=B2','1<2=TRUE','7>4',
    'if(, ,)','IF(FALSE,,"")','COUNT(1,,3,)','{1,-2,TRUE;1.e-3,"x""y",#DIV/0!}',
    'SUM((A1:A4,C1:C4) A3:C3)','NameRange   (a1:b2)','INDEX(A1:C3,,1) A1:B3',
    'LAMBDA(x,x+1)(2)',"'Q2 data'!a1  'Q2 data'!a1:b2",'=@$a$2:$a$8','a1#', 'A1 #REF!',
    'fOo("x+y", "+", "%", "#", ":", ",", "(", ")" )','_XLFN._XLWS.Filter( a1:a4 , a1:a4>=1 )',
  ];
  for (const text of expressions) roundtrip(text);
  assert.equal(parse('2^3^2').left.operator,'^');
  assert.equal(parse('2^(3^2)').right.kind,'group');
  assert.equal(parse('1+2&"x"="3x"').left.left.operator,'+');
  assert.deepEqual(parse('IF(FALSE,,"")').arguments.map(item=>item.kind),['boolean','missing','text']);
  assert.equal(parse('NameRange   (a1:b2)').kind,'intersection');
  assert.equal(parse('INDEX(A1:C3,,1) A1:B3').left.kind,'call');
  const source=parse('=  Sum(1, 2) ');
  assert.equal(print(source),'SUM(1,2)');
  assert.equal(print({...source,name:'PRODUCT'},{preserveSource:true}),'PRODUCT(1,2)');
});

test('C-060.2 A division after an error constant is not part of its spelling, with or without spaces',()=>{
  for (const error of ['#N/A','#DIV/0!','#GETTING_DATA','#REF!','#NAME?','#VALUE!','#SPILL!']) {
    for (const rhs of ['2','A1','SUM(A1:A2)','-3']) {
      const node=roundtrip(error+' / '+rhs);
      assert.equal(node.operator,'/');assert.equal(node.left.code,error);
      assert.deepEqual(parse(error+'/'+rhs),node);
    }
  }
});

test('C-060.3 Invalid tokens, wrong array widths, Unicode and EOF have consistent UTF-16 spans and leave no partial edits',t=>{
  const book=blank();t.after(()=>book.close());
  const state=book.ast(), initial=book.save();
  const errors=[
    ['',0,0],['1+',2,2],['(',1,1],['SUM(1, 2',8,8],['A1+*3',3,4],['"unterminated',0,1],
    ['{1,2;3}',6,7],['{1;2,3}',5,6],['{1,2;3;4,5}',6,7],['{1,A2}',3,4],['{1,{2}}',3,4],
    ['"😀"&💡',5,7],['"ab""c" + )',10,11],['A1##',3,4],['9'.repeat(8193),8192,8193],
    ...['+','-','/','*','%','^','&','>','<','>=','<=','=','<>'].map(op=>['1"'+op+'"2',1,2]),
    ['A1":"A3',2,3],['A1","A3',2,3],['A1"#"',2,3],['(A1)"("2)',4,5],
  ];
  for (const [body,start,end] of errors) {
    for (const marker of ['','=']) {
      const text=marker+body;
      const issue=diagnose(text).diagnostics[0];
      assert.ok(issue,text);assert.deepEqual([issue.offset,issue.endOffset],[start+marker.length,end+marker.length],text.slice(0,32));
      assert.throws(()=>parse(text),e=>e.offset===issue.offset && e.message===issue.message);
    }
    assert.throws(()=>batch(book,set('A1',7),put('B2',body)),e=>e.code==='XLSX_FORMULA_SYNTAX' &&
      e.commandIndex===1&&e.cell==='B2'&&e.offset===start&&e.endOffset===end,body.slice(0,32));
    assert.strictEqual(book.ast(),state);assert.deepEqual(book.save(),initial);
  }
});

test('C-060.4 AST tokenizer, Agent syntax, worksheet audit and formula bar agree before save and after undo, redo and reopen',t=>{
  const book=blank();t.after(()=>book.close());
  const sources=['  sUm( a1:a3  A2:a2 , +2, -3 )  ','"a  ""b" & " & < > "','if( , 2 , )','1 + 2 * 3 >= 7','#N/A / 2'];
  batch(book,set('A1',4),set('A2',9),set('A3',12),...sources.map((text,i)=>put('D'+(i+1),text)));
  const check=(active,texts=sources)=>{
    const ui=grid(active);
    for(const [i,source] of texts.entries()){
      const cell='D'+(i+1), agent=syntax(active,cell,{limit:2});
      const model=active.ast().worksheets.get(sheet).cells.find(c=>c.reference===cell);
      const shared=readSyntax(model,source);
      assert.strictEqual(readSyntax(model,source),shared);
      assert.deepEqual(shared.syntax,inspect(source));
      const workbench=audit(active,cell);
      assert.deepEqual(workbench.syntax,shared.syntax);
      assert.deepEqual(agent.expression,shared.syntax.expression);
      assert.equal(agent.source,source);assert.equal(agent.root,agent.expression.kind);
      assert.equal(ui.get(cell).formulaBarValue,'='+source);
      const all=[...agent.items];let next=agent.nextOffset;
      while (next!==undefined) {
        const page=syntax(active,cell,{offset:next,limit:2});
        assert.equal(page.expression,undefined);all.push(...page.items);next=page.nextOffset;
      }
      assert.deepEqual(all,shared.syntax.tokens);
      assert.equal(all.at(-1).start,source.length);
      assert.equal(print(shared.syntax.expression,{preserveSource:true}),source);
    }
  };
  check(book);
  assert.equal(query(book,'cell','D1').cell.value,8);
  const edited=[...sources];edited[0]='  SuM( A1:a3   a3:B3, -2 )  ';
  book.apply(put('D1',edited[0]));check(book,edited);
  assert.equal(query(book,'cell','D1').cell.value,10);
  assert.ok(book.undo());check(book);assert.ok(book.redo());check(book,edited);
  reopens(book,(copy,text)=>{
    check(copy,edited);
    assert.ok(text.includes('<f xml:space="preserve">'+edited[0]+'</f>'));
    assert.ok(text.includes('<f>"a  ""b" &amp; " &amp; &lt; &gt; "</f>'));
  });
});

test('C-060.5 Incremental and full saves keep authored whitespace, explicit xml:space and absent xml:space separate',t=>{
  for (const profile of ['transitional','strict']) {
    const book=blank();t.after(()=>book.close());
    if(profile==='strict')book.apply({kind:'document.setConformance',conformance:'strict'});
    const exact='  sUm( a1:a3    A2:a2 , 1e-02 )  ';
    batch(book,set('A1',5),set('A2',7),set('A3',8),put('D1',exact),put('D2','"  内  部 "" "'),put('D3','true'));
    const input=changeXml(book.save(),text=>text.replace('<f>"  内','<f xml:space="default">"  内').replace('<f>true</f>','<f>  true   </f>'));
    const loaded=open('spaces.xlsx',input);t.after(()=>loaded.close());
    const expected=[exact,'"  内  部 "" "','  true   '];
    function verify(active,document) {
      assert.ok(document.includes('<f xml:space="preserve">'+exact+'</f>'));
      assert.ok(document.includes('<f xml:space="default">'+expected[1]+'</f>'));
      assert.ok(document.includes('<f>'+expected[2]+'</f>'));
      const original=active.ast().worksheets.get(sheet).cells.filter(c=>c.formula);
      assert.deepEqual(original.map(c=>c.formula.preserveSpace),[true,false,false]);
      assert.deepEqual(original.map(c=>c.formula.text),expected);
      for (const [i,value] of expected.entries()) assert.equal(syntax(active,'D'+(i+1)).source,value);
    }
    verify(loaded,xml(input));
    assert.deepEqual(loaded.save(),input);
    loaded.apply(set('C1',3));reopens(loaded,verify);
    loaded.apply(set('A2',11));
    assert.equal(query(loaded,'cell','D1').cell.value,11.01);
    reopens(loaded,verify);
  }
});

test('C-060.6 Invalid imported syntax keeps exact source and cache on an unrelated edit, and reports the same offset to both readers',t=>{
  const book=blank();t.after(()=>book.close());
  batch(book,put('B1','3+4'),put('B2','4+4'),put('B3','5+4'));
  const invalid=['  {1,2;3}','"😀"&💡','1"+"2'];
  const input=changeXml(book.save(),text=>invalid.reduce((s,v,i)=>s.replace('<f>'+(i+3)+'+4</f>','<f>'+v.replace('&','&amp;')+'</f>'),text));
  const loaded=open('bad-formula.xlsx',input);t.after(()=>loaded.close());
  function verify(active) {
    for(const [i,text] of invalid.entries()){
      const cell='B'+(i+1);
      const agent=syntax(active,cell),workbench=audit(active,cell),issue=diagnose(text).diagnostics[0];
      assert.equal(agent.source,text);assert.equal(agent.diagnostic,issue.message);
      assert.deepEqual([agent.offset,agent.endOffset],[issue.offset,issue.endOffset]);
      assert.deepEqual([workbench.diagnostic.offset,workbench.diagnostic.endOffset],[issue.offset,issue.endOffset]);
      assert.equal(workbench.diagnostic.message,issue.message);
      assert.equal(query(active,'cell',cell).cell.value,7+i);
    }
  }
  verify(loaded);loaded.apply(set('G7',92));verify(loaded);reopens(loaded,verify);
  loaded.apply(put('B3','2+3'));assert.equal(syntax(loaded,'B3').root,'binary');
  assert.ok(loaded.undo());verify(loaded);
});

test('C-060.7 Storage prefixes do not change function spelling, spaces, string literals or displayed formulas',t=>{
  const book=blank();t.after(()=>book.close());
  const cases=[
    ['xLookup(1,A1:A2,B1:B2,0)','_xlfn.xLookup(1,A1:A2,B1:B2,0)'],
    ['Filter( A1:A2 , B1:B2 , "" )','_xlfn._xlws.Filter( A1:A2 , B1:B2 , "" )'],
    ['@A2:A4','_xlfn.SINGLE(A2:A4)'],['@Sheet1!$A$2:A4','_xlfn.SINGLE(Sheet1!$A$2:A4)'],
    ['a1#','_xlfn.ANCHORARRAY(a1)'],['@a1','_xlfn.SINGLE(a1)'],
    ['" _xlfn.FILTER( ) " & "@"','" _xlfn.FILTER( ) " & "@"'],
  ];
  batch(book,...cases.map(([text],i)=>put('H'+(i+1),text)));
  function verify(active){
    const ui=grid(active);
    for(const [i,[editor,storage]] of cases.entries()){
      const cell='H'+(i+1);
      assert.equal(syntax(active,cell).source,storage);
      assert.equal(ui.get(cell).formulaBarValue,'='+editor);
    }
  }
  verify(book);reopens(book,verify);
});

test('C-060.8 All XML workbook fixtures round-trip each worksheet formula and x14 expression structurally and lexically',t=>{
  const namespaces=[
    'http://schemas.openxmlformats.org/spreadsheetml/2006/main',
    'http://purl.oclc.org/ooxml/spreadsheetml/main',
    'http://schemas.microsoft.com/office/excel/2006/main',
  ];
  const counts=[0,0,0],unique=new Set(),ole=[];
  let archives=0;
  for(const name of readdirSync(fixtures).filter(file=>file.endsWith('.xlsx')).sort()){
    const bytes=readFileSync(join(fixtures,name));
    if (bytes.subarray(0,8).toString('hex')==='d0cf11e0a1b11ae1'){ole.push(name);continue}
    const parts=unzipSync(bytes,{filter:entry=>/^xl\/worksheets\/[^/]+\.xml$/u.test(entry.name)});
    archives++;
    for(const data of Object.values(parts)){
      const root=parseOoxmlXml(strFromU8(data));
      for(const [i,ns] of namespaces.entries()) for(const node of findOoxmlElements(root,ns,'f')){
        const text=node.children.filter(x=>x.kind==='text'||x.kind==='cdata').map(item=>item.value).join('');
        if(!text)continue;
        counts[i]++;unique.add(text);roundtrip(text);
      }
    }
  }
  assert.ok(archives>=167 && unique.size>=2224);
  assert.deepEqual(ole,['xlsx-37-agile-intake-vault.xlsx','xlsx-37-standard-intake-vault.xlsx']);
  t.diagnostic(JSON.stringify({archives,ole,transitional:counts[0],strict:counts[1],xm:counts[2],unique:unique.size}));
});

test('C-060.9 Long operator chains and redundant parentheses stay within the 8192-unit formula budget',()=>{
  for(const [text,kind,count] of [
    ['-'.repeat(8191)+'1','unary',8191],
    ['1'+'%'.repeat(8191),'percent',8191],
    ['('.repeat(4095)+'1'+')'.repeat(4095),'group',4095],
  ]){
    const first=parse(text);
    assert.equal(print(first),text);
    const second=parse(print(first));
    let visited=0;
    walk(second,node=>{assert.equal(node.kind,visited===count?'number':kind);visited++;return true});
    assert.equal(visited,count+1);
  }
  const broken='('.repeat(4095)+'1';
  assert.equal(diagnose(broken).diagnostics[0].offset,broken.length);
  for(const text of ['((1)+2)','((1+2)*(4-3))','(((A1:B2)) C1:D2)','((LAMBDA(x,x)(1)))','-+--@A1%','(("-")&(")"))']) roundtrip(text);
});
