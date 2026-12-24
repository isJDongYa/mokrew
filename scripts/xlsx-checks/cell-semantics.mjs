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
import { createXlsxDocumentSession, createEmptyXlsxDocumentSession, xlsxPart, xlsxSchemaCheck } from '../xlsx-session.mjs';
import { installed } from '../document-check.mjs';
import assert from 'node:assert/strict';
import { readdirSync, readFileSync } from 'node:fs';
import { test } from 'node:test';
import { resolve } from 'node:path';
import { unzipSync, zipSync } from 'fflate';

const runFiles=xlsxSchemaCheck('cell-semantics');
const { openXlsxPackage } = await xlsxPart('parser/package.js');
const { parseOoxmlXml, childOoxmlElements, firstOoxmlElement, getOoxmlAttribute } = await installed('document/dist/opc/ooxml/xmlAst.js');
const { formatXlsxCellReference } = await installed('document/dist/xlsx/cell-reference.js');
const sheetId = 'workbook:sheet:1', page = 'xl/worksheets/sheet1.xml', table = 'xl/sharedStrings.xml';
const blank = () => createEmptyXlsxDocumentSession('Cells.xlsx', {preview:false});
const open = bytes => createXlsxDocumentSession('Cells.xlsx', bytes, {preview:false});
const set = (cell,value) => ({kind:'sheet.setCell',sheet:sheetId,cell,value});
const range = (startCell,values) => ({kind:'sheet.setRange',sheet:sheetId,startCell,values});
const typed = (cell,content) => ({kind:'sheet.setTypedCell',sheetId,cell,content});
const shared = (cell,text) => ({kind:'sheet.setSharedString',sheetId,cell,item:{kind:'plain',text}});
const all = (cell,text) => ({...shared(cell,text),scope:'allReferences'});
const style = (range,numberFormat) => ({kind:'sheet.setRangeStyle',sheetId,range,style:{numberFormat,font:{bold:true}}});
const compact = {kind:'workbook.compactSharedStrings'};
const read = (book,cell,id=sheetId) =>
  book.readWorkbookView({view:'xlsx-agent-ast',selector:{scope:'cell',sheetId:id,cell}}).xlsx.cell;
const cell = (book,address,id=sheetId) => book.ast().worksheets.get(id).cells.find(entry => entry.reference===address);
const value = (book,addr,id) => read(book,addr,id).value;
const str = bytes => Buffer.from(bytes).toString('utf8');
const xml = (book,path) => str(unzipSync(book.serialize())[path]);
const counts = book => book.ast().sharedStrings.map(item=>item.referenceCount);
const patch = (book,path,edit) => {
  const parts = unzipSync(book.serialize());
  const before = str(parts[path]), after = edit(before);
  assert.notEqual(after,before);
  return Buffer.from(zipSync({...parts,[path]:Buffer.from(after)}));
};
function persisted(book,inspect) {
  inspect(book);
  for (const mode of ['incremental','full']) {
    const saved = open(book.compile({mode}).bytes);
    try { inspect(saved); } finally { saved.close(); }
  }
}
function rejected(book,command,expected) {
  const ast = book.ast(), state = book.state(), history = book.auditTrail(), bytes = book.serialize();
  assert.throws(()=>book.apply(command),expected);
  assert.equal(book.ast(),ast);
  assert.deepEqual(book.state(),state);
  assert.deepEqual(book.auditTrail(),history);
  assert.deepEqual(book.serialize(),bytes);
}

test('C-038 type transitions preserve style, underlying value, literal text and formula ownership',()=>{
  const s = blank();
  s.apply({...set('A1',null),formula:{kind:'normal',text:'1+2'}});
  s.apply(style('A1','0.00'));
  const index = read(s,'A1').styleIndex;
  assert.ok(index > 0);
  assert.equal(read(s,'A1').formula.text,'1+2');
  for (const [command,storage,kind,raw,formatted] of [
    [set('A1','001'),'inlineStr','inlineString','001','001'],
    [set('A1','=1+2'),'inlineStr','inlineString','=1+2','=1+2'],
    [set('A1',2.5),'n','number',2.5,'2.50'],
    [set('A1',false),'b','boolean',false,'FALSE'],
    [typed('A1',{kind:'error',code:'#DIV/0!'}),'e','error','#DIV/0!','#DIV/0!'],
    [typed('A1',{kind:'date',iso:'2024-02-29'}),'n','date','2024-02-29','2024-02-29'],
    [typed('A1',{kind:'inlineString',value:{kind:'rich',runs:[{text:' 甲'},{text:'乙🌕 ',properties:{bold:true}}]}}),
      'inlineStr','inlineString',' 甲乙🌕 ',' 甲乙🌕 '],
    [set('A1',''),'inlineStr','inlineString','',''],
    [set('A1',null),'n','blank',null,''],
  ]) {
    s.apply(command);
    persisted(s,b=>{
      const v = read(b,'A1');
      assert.deepEqual([v.present,v.storageType,v.valueKind,v.value,v.formattedValue,v.formula,v.styleIndex],
        [true,storage,kind,raw,formatted,undefined,index]);
    });
  }
  s.apply({kind:'sheet.setCellProperties',sheetId,cell:'B1',styleIndex:index});
  s.apply(set('B1',8));
  persisted(s,b=>assert.equal(read(b,'B1').formattedValue,'8.00'));
  for (const invalid of [{kind:'date',iso:'2023-02-29'},{kind:'date',iso:'2026-01-01T00:00:00+14:01'},
    {kind:'error',code:'DIV/0'},{kind:'formulaString',value:'data'},{kind:'number',value:NaN}])
    rejected(s,typed('A1',invalid));
  s.close();
});

test('C-038 typed calendar, time and elapsed hours have the same scalar before and after save',()=>{
  const s = blank();
  for (const [address,code,content,serial,display] of [
    ['A1','yyyy-mm-dd hh:mm',{kind:'serialDateTime',value:{year:2026,month:1,day:1,hour:12}},46023.5,'2026-01-01 12:00'],
    ['B1','hh:mm',{kind:'time',value:{hour:6}},0.25,'06:00'],
    ['C1','[h]:mm',{kind:'duration',value:{days:1,hours:6}},1.25,'30:00'],
  ]) {
    s.apply(style(address,code));
    s.apply(typed(address,content));
    persisted(s,b=>assert.deepEqual([read(b,address).valueKind,value(b,address),read(b,address).formattedValue],
      ['number',serial,display]));
  }
  s.close();
});

test('C-039 rectangles are atomic across styled blanks, merged cells, invalid entries and XFD1048576',()=>{
  const s = blank();
  s.apply(range('B2',[[1,null,'001'],[false,0,'=A1']]));
  s.apply(style('C2:D3','0.00'));
  s.apply(range('C2',[[2.5,null],['',4]]));
  s.apply({kind:'sheet.mergeCells',sheetId,range:'E5:F6'});
  s.apply(range('XFC1048575',[[true,2],[null,3]]));
  for (const invalid of [range('A1',[]),range('A1',[[]]),range('B2',[[1,2],[3]]),range('B2',[[1],[2,3]]),
    range('B2',[[1,2],[3,NaN]]),range('B2',[[1,2],[3,undefined]]),range('B2',[[1,2],[3,'\ud800']]),
    range('XFD1048576',[[4,5]]),range('XFD1048576',[[4],[5]]),range('D5',[[3,4,5]]),
    {kind:'document.batch',commands:[set('B2',333),range('D4',[[1,2],[3,4],[5,6]])]}]) rejected(s,invalid);
  persisted(s,b=>{
    assert.deepEqual(['B2','C2','D2','B3','C3','D3','XFC1048575','XFD1048575','XFC1048576','XFD1048576']
      .map(addr=>value(b,addr)),[1,2.5,null,false,'',4,true,2,null,3]);
    assert.equal(read(b,'C2').formattedValue,'2.50');
    assert.equal(read(b,'D2').styleIndex,read(b,'D3').styleIndex);
    assert.equal(read(b,'XFC1048576').present,false);
    assert.ok(b.ast().worksheets.get(sheetId).cells.length < 12);
  });
  assert.ok(s.undo());
  assert.equal(read(s,'XFD1048576').present,false);
  assert.ok(s.redo());
  assert.equal(value(s,'XFD1048576'),3);
  s.close();
});

test('C-038/039 implicit row and cell addresses survive erasure of their preceding coordinate',()=>{
  const seed = blank();
  seed.apply(range('A1',[[1,2,3],[4,null,null],[5,6,7]]));
  const bytes = patch(seed,page,x=>x.replace(/(<(?:row|c)) r="[^"]+"/gu,'$1'));
  seed.close();
  for (const method of ['range','typed']) {
    const s = open(bytes);
    for (const a of ['A1','A2']) s.apply(method==='range'?range(a,[[null]]):typed(a,{kind:'blank'}));
    persisted(s,b=>assert.deepEqual(['A1','B1','C1','A2','A3','B3','C3'].map(a=>value(b,a)),[null,2,3,null,5,6,7]));
    s.close();
  }
});

test('C-040/S-P15 retarget one index, edit the referenced item, recompute, compact and remove the last reference',()=>{
  const s = blank();
  s.apply({kind:'workbook.addSheet',name:'Data'});
  const other = s.ast().workbook.sheets[1].id;
  s.apply({kind:'document.batch',commands:[shared('A1','hi'),shared('B1','hi'),shared('D1','drop'),
    {...shared('A1','hi'),sheetId:other},{...set('C1',null),formula:{kind:'normal',text:'LEN(A1)+LEN(B1)+LEN(Data!A1)'}}]});
  assert.deepEqual(counts(s),[3,1]);
  assert.equal(value(s,'C1'),6);
  s.apply(typed('B1',{kind:'sharedString',index:1}));
  persisted(s,b=>{
    assert.deepEqual(counts(b),[2,2]);
    assert.deepEqual(read(b,'A1').sharedString,{index:0,referenceCount:2});
    assert.equal(value(b,'C1'),8);
  });
  s.apply(all('A1','longer'));
  persisted(s,b=>{
    assert.deepEqual(counts(b),[2,2]);
    assert.deepEqual(read(b,'A1').sharedString,{index:0,referenceCount:2});
    assert.equal(value(b,'C1'),16);
    assert.equal(value(b,'A1',other),'longer');
    assert.equal(cell(b,'A1',other).content.index,0);
    assert.equal(value(b,'B1'),'drop');
  });
  assert.ok(s.undo());
  assert.equal(value(s,'C1'),8);
  assert.ok(s.redo());
  assert.equal(value(s,'C1'),16);
  s.apply(shared('A1','solo'));
  assert.equal(value(s,'C1'),14);
  s.apply(range('B1',[[null,null,null]]));
  persisted(s,b=>{
    assert.deepEqual(counts(b),[1,0,1]);
    assert.match(xml(b,table),/ count="2" uniqueCount="3"/u);
  });
  s.apply(all('A1','longer'));
  s.apply(compact);
  persisted(s,b=>{
    assert.deepEqual(counts(b),[2]);
    assert.equal(cell(b,'A1').content.index,0);
    assert.equal(value(b,'A1',other),'longer');
    assert.match(xml(b,table),/ count="2" uniqueCount="1"/u);
  });
  s.apply({kind:'sheet.setProtection',sheetId:other,protection:{sheet:true}});
  rejected(s,all('A1','blocked'),{code:'XLSX_PROTECTED'});
  s.undo();
  rejected(s,all('C1','missing'));
  rejected(s,{...shared('A1','typo'),scope:'all'});
  rejected(s,typed('A1',{kind:'sharedString',index:1}));
  s.apply({kind:'document.batch',commands:[set('A1',null),{...set('A1',null),sheet:other},compact]});
  persisted(s,b=>{
    assert.deepEqual(counts(b),[]);
    assert.match(xml(b,table),/ count="0" uniqueCount="0"/u);
  });
  s.close();
});

test('C-040/S-P15 rich text, phonetics, Unicode, controls, escaped literals and whitespace remain distinct',()=>{
  const s = blank(), suffix = ' 甲🌗\0\x03\t\r\n_x0003_ _x005F_ ';
  const text = '東京'+suffix;
  const item = {kind:'rich',runs:[{text:'東京',properties:{bold:true}},{text:suffix}],
    phoneticRuns:[{start:0,end:2,text:'トウキョウ'}],phoneticProperties:{fontId:0,alignment:'left'}};
  s.apply(shared('A1',text));
  s.apply({...shared('B1',text),item});
  s.apply({...shared('C1',text),item});
  s.apply({...shared('D1',text),item:{...item,phoneticRuns:[{start:0,end:2,text:'とうきょう'}]}});
  s.apply(compact);
  persisted(s,b=>{
    assert.deepEqual(counts(b),[1,2,1]);
    for (const addr of ['A1','B1','C1','D1']) assert.equal(value(b,addr),text);
    const rich = b.ast().sharedStrings[1];
    assert.equal(rich.runs[0].properties.bold,true);
    assert.equal(rich.runs[1].preserveSpace,true);
    assert.equal(rich.phoneticProperties.fontId,0);
    assert.equal(rich.phoneticRuns[0].text,'トウキョウ');
    assert.match(xml(b,table),/xml:space="preserve"/u);
    assert.match(xml(b,table),/_x0000__x0003_\t_x000D_\n_x005F_x0003_ _x005F_x005F_/u);
  });
  rejected(s,{...all('B1',''),item:{...item,phoneticRuns:[{start:1,end:9999,text:'a'}]}});
  rejected(s,shared('C1','\ud800'));
  s.close();
});

test('S-P15 malformed indices and malformed sst children are diagnosed without mutating the source',()=>{
  const s = blank();
  s.apply(shared('A1','one'));
  for (const [part,find,replacement,diagnostic] of [
    [page,'<v>0</v>','<v>1</v>',/outside the shared string table/u],
    [page,'<v>0</v>','<v>-1</v>',/index is invalid/u],
    [table,'<si>','<extLst/><si>',/after extLst/u],
    [table,'<si>','<si><t>extra</t>',/order/u],
    [table,'uniqueCount="1"','uniqueCount="-2"',/unsigned integer/u],
  ]) {
    const bytes = patch(s,part,x=>x.replace(find,replacement));
    const b = open(bytes);
    assert.match(b.ast().parseDiagnostics.map(d=>d.message).join(' '),diagnostic);
    assert.deepEqual(b.serialize(),bytes);
    b.close();
  }
  s.close();
});

// Optional external corpus. Traverse sheetData independently from the engine's
// reference counter, and compare each resolved address, item text and index.
const fixtures = runFiles.fixtures;
if (fixtures) test('S-P15 external Strict and Transitional workbook corpus',t=>{
  const stats = {files:0,nonZip:0,absent:0,strict:0,transitional:0,items:0,references:0,unused:0};
  const attr = (node,key)=>getOoxmlAttribute(node,'',key);
  const plain = node => node?.children.map(n=>['text','cdata'].includes(n.kind)?n.value:'').join('') ?? '';
  const decode = text => text.replace(/_x([\da-f]{4})_/giu,(_,hex)=>String.fromCharCode(parseInt(hex,16)));
  const root = (parts,key)=>parseOoxmlXml(str(parts[key]),key).children.find(n=>n.kind==='element');
  for (const name of readdirSync(fixtures).filter(n=>n.endsWith('.xlsx')).sort()) {
    stats.files++;
    const bytes = readFileSync(resolve(fixtures,name));
    if (bytes.readUInt32LE(0) !== 0x04034b50) { stats.nonZip++; continue; }
    const parts = Object.fromEntries(openXlsxPackage(bytes).entries), b = open(bytes), ast = b.ast();
    try {
      const sstPath = ast.source.parts.find(part=>part.contentType?.endsWith('.sharedStrings+xml'))?.path;
      if (!sstPath) {
        stats.absent++;
        assert.equal(ast.sharedStrings.length,0,name);
        assert.equal(ast.parseDiagnostics.some(d=>d.partPath==='sharedStrings'),false,name);
        continue;
      }
      const sst = root(parts,sstPath), ns = sst.name.namespaceUri;
      assert.equal(sst.name.localName,'sst',name);
      assert.ok(ast.source.relationships.some(r=>r.type.endsWith('/sharedStrings') && r.source===ast.source.workbookPart
        && r.resolved?.replace(/^\//u,'')===sstPath),name);
      assert.equal(ns,ast.workbook.conformance==='strict'?'http://purl.oclc.org/ooxml/spreadsheetml/main':
        'http://schemas.openxmlformats.org/spreadsheetml/2006/main',name);
      stats[ast.workbook.conformance]++;
      const items = childOoxmlElements(sst,ns,'si').map(item=>{
        const runs = childOoxmlElements(item,ns,'r');
        return (runs.length ? runs : [item]).map(r=>decode(plain(firstOoxmlElement(r,ns,'t')))).join('');
      });
      stats.items+=items.length;
      assert.deepEqual(ast.sharedStrings.map(v=>v.text),items,name);
      const references = items.map(()=>0);
      for (const meta of ast.workbook.sheets) {
        if (meta.kind!=='worksheet') continue;
        const data = firstOoxmlElement(root(parts,meta.partPath),ns,'sheetData');
        if (!data) continue;
        let row=0;
        for (const line of childOoxmlElements(data,ns,'row')) {
          row = Number(attr(line,'r') ?? row+1);
          let column=0;
          for (const c of childOoxmlElements(line,ns,'c')) {
            const addr = attr(c,'r') ?? formatXlsxCellReference({row,column:column+1});
            column = Array.from(addr.match(/^[A-Z]+/u)[0]).reduce((n,l)=>n*26+l.charCodeAt(0)-64,0);
            if (attr(c,'t')!=='s') continue;
            const v = firstOoxmlElement(c,ns,'v');
            if (!v) continue;
            assert.match(plain(v),/^\d+$/u,name);
            const i = Number(plain(v)), path = name+'!'+meta.name+'!'+addr;
            assert.ok(i<items.length,path);
            references[i]++;
            assert.equal(cell(b,addr,meta.id)?.content?.index,i,path);
            assert.equal(value(b,addr,meta.id),items[i],path);
          }
        }
      }
      const total = references.reduce((n,count)=>n+count,0);
      assert.deepEqual(counts(b),references,name);
      if (attr(sst,'count')!==undefined || attr(sst,'uniqueCount')!==undefined) {
        assert.equal(Number(attr(sst,'count')),total,name);
        assert.equal(Number(attr(sst,'uniqueCount')),items.length,name);
      }
      stats.references+=total;
      stats.unused+=references.filter(n=>!n).length;
    } finally { b.close(); }
  }
  assert.ok(stats.strict && stats.transitional && stats.references);
  t.diagnostic(JSON.stringify(stats));
});

test('S-P15 / CT_Sst stale and unpaired counts leave valid references readable until explicit repair',()=>{
  const seed = blank();
  seed.apply(shared('A1','one'));
  for (const [find,replacement] of [['count="1"','count="2"'],[' count="1"',''],[' uniqueCount="1"','']]) {
    const bytes = patch(seed,table,x=>x.replace(find,replacement));
    const b = open(bytes);
    assert.equal(value(b,'A1'),'one');
    assert.equal(b.ast().parseDiagnostics.filter(d=>d.code==='XLSX_SHARED_STRING_COUNT').length,1);
    assert.deepEqual(b.serialize(),bytes);
    b.apply(compact);
    persisted(b,repaired=>{
      assert.equal(value(repaired,'A1'),'one');
      assert.equal(repaired.ast().parseDiagnostics.some(d=>d.code==='XLSX_SHARED_STRING_COUNT'),false);
    });
    b.close();
  }
  const none = open(patch(seed,table,x=>x.replace(' count="1" uniqueCount="1"','')));
  assert.equal(none.ast().parseDiagnostics.some(d=>d.code==='XLSX_SHARED_STRING_COUNT'),false);
  assert.equal(value(none,'A1'),'one');
  none.close();
  seed.close();
});

test('S-P15 Strict table relationship and sst namespace are retained across indexed and shared edits',()=>{
  const seed = blank();
  const parts = Object.fromEntries(Object.entries(unzipSync(seed.serialize())).map(([key,data])=>[key,
    Buffer.from(str(data).replaceAll('http://schemas.openxmlformats.org/spreadsheetml/2006/main','http://purl.oclc.org/ooxml/spreadsheetml/main')
      .replaceAll('http://schemas.openxmlformats.org/officeDocument/2006/relationships','http://purl.oclc.org/ooxml/officeDocument/relationships')
      .replace('<workbook ','<workbook conformance="strict" '))]));
  seed.close();
  const strict = open(Buffer.from(zipSync(parts)));
  strict.apply(shared('A1','一'));
  strict.apply(typed('C1',{kind:'sharedString',index:0}));
  strict.apply(all('C1','二'));
  persisted(strict,b=>{
    assert.equal(b.ast().source.family,'strict');
    assert.ok(xml(b,table).includes('http://purl.oclc.org/ooxml/spreadsheetml/main'));
    assert.ok(b.ast().source.relationships.some(r=>r.type==='http://purl.oclc.org/ooxml/officeDocument/relationships/sharedStrings'));
    assert.deepEqual(counts(b),[2]);
    assert.equal(value(b,'A1'),'二');
    assert.equal(value(b,'C1'),'二');
  });
  strict.close();
});

test('C-039/040 a single validation violation cancels a rectangle or an all-reference edit',()=>{
  const s = blank();
  s.apply(shared('A1','ok'));
  s.apply(shared('B2','ok'));
  s.apply({kind:'sheet.setDataValidation',sheetId,source:'base',type:'list',ranges:['B2'],formula1:'"ok,allowed"',
    showDropDown:false,allowBlank:false,showErrorMessage:true,errorStyle:'stop'});
  rejected(s,range('A1',[[1,2],[3,'other']]));
  rejected(s,all('A1','other'));
  s.apply(all('A1','allowed'));
  persisted(s,b=>assert.deepEqual([value(b,'A1'),value(b,'B2')],['allowed','allowed']));
  s.close();
});

test('S-P15 a new book owns one empty table, a legacy missing table needs an explicit repair',()=>{
  const seed = blank(), parts = unzipSync(seed.serialize());
  const rels = 'xl/_rels/workbook.xml.rels', types = '[Content_Types].xml';
  assert.deepEqual(counts(seed),[]);
  assert.match(str(parts[table]),/<sst [^>]*count="0" uniqueCount="0"/u);
  delete parts[table];
  parts[rels] = Buffer.from(str(parts[rels]).replace(/<Relationship [^>]+\/sharedStrings"[^>]+\/>/u,''));
  parts[types] = Buffer.from(str(parts[types]).replace(/<Override [^>]+\/sharedStrings\.xml"[^>]+\/>/u,''));
  const bytes = Buffer.from(zipSync(parts));
  const b = open(bytes);
  const missing = s=>s.readWorkbookView({view:'xlsx-agent-ast',selector:{scope:'diagnostics'}}).xlsx.items
    .some(d=>d.code==='XLSX_MISSING_SHARED_STRINGS');
  assert.ok(missing(b));
  assert.deepEqual(b.serialize(),bytes);
  b.apply(set('A2',42));
  assert.equal(unzipSync(b.serialize())[table],undefined);
  b.apply(compact);
  persisted(b,s=>{
    assert.equal(missing(s),false);
    assert.equal(value(s,'A2'),42);
    assert.match(xml(s,table),/ count="0" uniqueCount="0"/u);
  });
  seed.close();
  b.close();
});

test('S-P15 / CT_Sst cardinality, content type, namespace, internal source and outbound relationships',async()=>{
  const {validateXlsxPackageForSave} = await xlsxPart('spreadsheet/validation.js');
  const seed = blank(), base = unzipSync(seed.serialize());
  const rels = 'xl/_rels/workbook.xml.rels', types = '[Content_Types].xml';
  const check = (parts={})=>validateXlsxPackageForSave(new Map(Object.entries({...base,...parts})));
  const replace = (part,a,b)=>({[part]:Buffer.from(str(base[part]).replace(a,b))});
  const link = str(base[rels]).match(/<Relationship [^>]+\/sharedStrings"[^>]+\/>/u)[0];
  const set = edge=>Buffer.from('<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'+edge+'</Relationships>');
  check();
  assert.throws(()=>check(replace(rels,'</Relationships>',link.replace('rIdSharedStrings','rOther')+'</Relationships>')),/multiple sharedStrings/u);
  assert.throws(()=>check(replace(rels,link,link.replace('Target=','TargetMode="External" Target='))),/internal/iu);
  assert.throws(()=>check(replace(table,'<sst ','<notStrings ')),/sst/u);
  assert.throws(()=>check(replace(table,'/2006/main','/2007/main')),/namespace/iu);
  assert.throws(()=>check(replace(table,'<sst ','<sst count="1" ')),/duplicate/iu);
  assert.throws(()=>check(replace(types,'sharedStrings+xml','styles+xml')),/content type/iu);
  assert.throws(()=>check({...replace(types,'</Types>',str(base[types]).match(/<Override [^>]+\/sharedStrings\.xml"[^>]+\/>/u)[0]
    .replace('sharedStrings.xml','other.xml')+'</Types>'),'xl/other.xml':base[table]}),/unreferenced|duplicate/iu);
  assert.throws(()=>check({'xl/_rels/sharedStrings.xml.rels':set(link.replace('/sharedStrings"','/worksheet"')
    .replace('Target="sharedStrings.xml"','Target="worksheets/sheet1.xml"'))}),/must not reference/u);
  assert.throws(()=>check({'xl/worksheets/_rels/sheet1.xml.rels':set(link.replace('Target="','Target="../'))}),/originate at workbook/u);
  const ext = '<extLst><ext uri="local"><x:test xmlns:x="urn:mokrew:test" value="keep"/></ext></extLst>';
  const s = open(patch(seed,table,x=>x.replace('/>', '>'+ext+'</sst>')));
  s.apply(shared('D4','test'));
  s.apply(compact);
  persisted(s,b=>{
    const text = xml(b,table);
    assert.ok(text.indexOf('</si>')<text.indexOf('<extLst>'));
    assert.match(text,/value="keep"/u);
  });
  s.close();
  seed.close();
});

test('CT_Sst unsignedInt boundaries and extension order in Strict and Transitional',async()=>{
  const {spawnSync} = await import('node:child_process');
  const schemaRoot = runFiles.schema;
  const base = blank();
  base.apply(shared('A1','one'));
  const seed = unzipSync(base.serialize());
  base.close();
  for (const strict of [false,true]) {
    const parts = strict ? Object.fromEntries(Object.entries(seed).map(([key,data])=>[key,
      Buffer.from(str(data).replaceAll('http://schemas.openxmlformats.org/spreadsheetml/2006/main','http://purl.oclc.org/ooxml/spreadsheetml/main')
        .replaceAll('http://schemas.openxmlformats.org/officeDocument/2006/relationships','http://purl.oclc.org/ooxml/officeDocument/relationships'))])) : seed;
    const source = str(parts[table]);
    const check = (xml,valid)=>{
      if (!schemaRoot) return;
      const schema = resolve(schemaRoot,strict?'schema1':'schema4','sml.xsd');
      const result = spawnSync('xmllint',['--nonet','--noout','--schema',schema,'-'],{input:xml});
      assert.equal(result.status,valid?0:3,str(result.stderr));
    };
    check(source,true);
    check(source.replace('<si><t>one</t></si>',''),true);
    check(source.replace('</sst>','<extLst/></sst>'),true);
    for (const [from,to] of [['</sst>','<extLst/><extLst/></sst>'],['<si>','<extLst/><si>']]) {
      const xml = source.replace(from,to);
      check(xml,false);
      const b = open(Buffer.from(zipSync({...parts,[table]:Buffer.from(xml)})));
      assert.ok(b.ast().parseDiagnostics.some(d=>/extLst/u.test(d.message)));
      b.close();
    }
    for (const key of ['count','uniqueCount']) for (const raw of ['0','4294967295','4294967296','-1','1.5']) {
      const valid = raw==='0'||raw==='4294967295';
      const xml = source.replace(key+'="1"',key+'="'+raw+'"');
      check(xml,valid);
      const bytes = Buffer.from(zipSync({...parts,[table]:Buffer.from(xml)}));
      const b = open(bytes);
      if (valid) {
        // A stale unsignedInt is still well-formed. Never size an array from
        // the declared count or discard real worksheet data because of it.
        assert.equal(value(b,'A1'),'one');
        assert.ok(b.ast().parseDiagnostics.some(d=>d.code==='XLSX_SHARED_STRING_COUNT'));
      } else assert.ok(b.ast().parseDiagnostics.some(d=>/unsigned/iu.test(d.message)));
      assert.deepEqual(b.serialize(),bytes);
      b.close();
    }
  }
});

test('C-039 whole-array replacements check all cells before writing and refresh references on success',()=>{
  const s = blank();
  s.apply({kind:'sheet.mergeCells',sheetId,range:'D1:E2'});
  s.apply({...set('A1',null),formula:{kind:'array',text:'TRANSPOSE({1,2})',range:'A1:A2'}});
  s.apply(shared('B1','first'));
  s.apply({...set('G1',null),formula:{kind:'normal',text:'SUM(A1:B2)'}});
  rejected(s,range('A1',[[1,2,3,4,5],[6,7,8,9,10]]),/merged range/u);
  rejected(s,range('A1',[[1,2]]));
  s.apply(range('A1',[[1,2],[3,4]]));
  persisted(s,b=>{
    assert.equal(value(b,'G1'),10);
    assert.deepEqual(counts(b),[0]);
    assert.match(xml(b,table),/ count="0" uniqueCount="1"/u);
  });
  s.close();
});
