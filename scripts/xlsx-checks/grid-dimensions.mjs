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
import { createEmptyXlsxDocumentSession as blank, createXlsxDocumentSession as open, xlsxPart, xlsxSchemaCheck } from '../xlsx-session.mjs';
import assert from 'node:assert/strict';
import {test} from 'node:test';
import {spawnSync} from 'node:child_process';
import {join} from 'node:path';
import {unzipSync,zipSync,strToU8,strFromU8} from 'fflate';

const runFiles=xlsxSchemaCheck('grid-dimensions');
const { previewCellStyle } = await xlsxPart('spreadsheet/cellPresentation.js');

const schemaRoot=runFiles.schema;
const opts={preview:false},sheetId='workbook:sheet:1',path='xl/worksheets/sheet1.xml';
const seed=blank('grid.xlsx',opts);
seed.apply({kind:'sheet.setRangeStyle',sheetId,range:'A1',style:{font:{bold:true}}});
const base=unzipSync(seed.serialize());
seed.close();
const groups='<cols><col min="1" max="2" width="17" customWidth="true"/></cols>'
  +'<cols><col min="4" max="6" width="24" style="1" hidden="1" outlineLevel="2" phonetic="1" bestFit="1" collapsed="1"/></cols>';
const grid='<sheetData><row><c/><c><v>2</v></c><c r="D1"><v>4</v></c></row>'
  +'<row r="5"><c><v>5</v></c></row><row><c><v>6</v></c></row></sheetData>';
const sample=(strict,contents=groups+grid,dimension='ref="A1:XFD1048576"')=>{
  const parts={...base};
  const source=strFromU8(parts[path]).replace(/<dimension [^>]*\/>/u,'<dimension '+dimension+'/>')
    .replace(/<sheetData>[\s\S]*?<\/sheetData>/u,contents);
  parts[path]=strToU8(source);
  if (strict) for(const key of Object.keys(parts)) parts[key]=strToU8(strFromU8(parts[key])
    .replaceAll('http://schemas.openxmlformats.org/spreadsheetml/2006/main','http://purl.oclc.org/ooxml/spreadsheetml/main')
    .replaceAll('http://schemas.openxmlformats.org/officeDocument/2006/relationships','http://purl.oclc.org/ooxml/officeDocument/relationships'));
  return zipSync(parts);
};
function validate(bytes,strict,valid=true) {
  if(!schemaRoot) return;
  const xsd=join(schemaRoot,strict?'schema1':'schema4','sml.xsd');
  const check=spawnSync('xmllint',['--nonet','--noout','--schema',xsd,'-'],{input:unzipSync(bytes)[path]});
  assert.equal(check.status,valid?0:3,check.stderr.toString());
}
const read=(s,cell)=>s.readWorkbookView({view:'xlsx-agent-ast',selector:{scope:'cell',sheetId,cell}}).xlsx.cell;
const model=s=>s.ast().worksheets.get(sheetId);
const column=(s,col)=>model(s).columnRanges.find(c=>c.min<=col && c.max>=col);
const again=(s,strict,inspect)=>{
  for (const mode of ['incremental','full']) {
    const {bytes}=s.compile({mode});
    validate(bytes,strict);
    const copy=open('out.xlsx',bytes,opts);
    inspect(copy,strFromU8(unzipSync(bytes)[path]));
    copy.close();
  }
};
for (const strict of [true,false]) {
  const family=strict?'Strict':'Transitional';
  test(family+' S-25 CT_Cols CT_Col CT_SheetDimension repeated sections, sparse addresses and inherited format',()=>{
    const input=sample(strict);
    validate(input,strict);
    const s=open('sparse.xlsx',input,opts);
    assert.equal(model(s).opaqueSource,undefined,JSON.stringify(s.ast().parseDiagnostics));
    assert.equal(model(s).dimension.reference,'A1:XFD1048576');
    assert.equal(model(s).cells.length,5);
    assert.equal(read(s,'A1').present,true);
    assert.equal(read(s,'A1').valueKind,'blank');
    assert.equal(read(s,'C1').present,false);
    assert.equal(read(s,'XFD1048576').present,false);
    assert.deepEqual(['B1','D1','A5','A6'].map(cell=>read(s,cell).value),[2,4,5,6]);
    assert.equal(model(s).cellPresentations.get('D1').effectiveStyleIndex,1);
    for (const key of ['hidden','collapsed','bestFit','phonetic']) assert.equal(column(s,5)[key],true,key);
    assert.equal(column(s,5).customWidth,false);
    assert.equal(column(s,1).outlineLevel,0);
    assert.equal(column(s,1).hidden,false);
    assert.equal(column(s,1).customWidth,true);
    s.apply({kind:'sheet.setColumnProperties',sheetId,min:5,max:5,width:36});
    again(s,strict,(copy,xml)=>{
      assert.equal(xml.match(/<cols>/gu).length,2);
      assert.deepEqual([1,2,4,5,6].map(col=>column(copy,col).width),[17,17,24,36,24]);
      assert.deepEqual([4,5,6].map(col=>column(copy,col).styleIndex),[1,1,1]);
      assert.equal(column(copy,5).hidden,true);
      assert.equal(model(copy).format.outlineLevelColumn,2);
    });
    s.apply({kind:'sheet.insertColumns',sheetId,beforeColumn:3,count:1});
    again(s,strict,copy=>{
      assert.equal(read(copy,'E1').value,4);
      assert.equal(column(copy,6).width,36);
      assert.equal(column(copy,6).styleIndex,1);
    });
    s.apply({kind:'sheet.deleteColumns',sheetId,startColumn:3,count:1});
    again(s,strict,copy=>{
      assert.equal(read(copy,'D1').value,4);
      assert.equal(column(copy,5).width,36);
      assert.equal(column(copy,5).styleIndex,1);
    });
    s.close();
  });
  test(family+' S-25 malformed row, column, address and dimension are localized, no source rewrite',()=>{
    for (const [xml,reason,xsdValid,dimension] of [
      ['<cols/>'+grid,/cols/u,false],
      ['<cols><col min="1"/></cols>'+grid,/max/u,false],
      ['<cols><col max="2"/></cols>'+grid,/min/u,false],
      ['<cols><col min="1" max="2" hidden="maybe"/></cols>'+grid,/hidden/u,false],
      ['<cols><col min="2" max="1"/></cols>'+grid,/range/u,true],
      ['<cols><col min="1" max="16385"/></cols>'+grid,/max/u,true],
      ['<sheetData><row r="3"/><row r="3"/></sheetData>',/row index: 3/u,true],
      ['<sheetData><row><c r="D1"/><c r="D1"/></row></sheetData>',/address: D1/u,true],
      ['<sheetData><row r="2"><c r="C1"/></row></sheetData>',/C1/u,true],
      [grid,/dimension/u,false,''],
      [grid,/XFE1|column|range/iu,true,'ref="A1:XFE1"'],
    ]) {
      const input=sample(strict,xml,dimension);
      validate(input,strict,xsdValid);
      const s=open('malformed.xlsx',input,opts);
      assert.ok(s.ast().parseDiagnostics.some(d=>d.partPath===path && reason.test(d.message)),JSON.stringify(s.ast().parseDiagnostics));
      assert.deepEqual(Buffer.from(s.serialize()),Buffer.from(input));
      assert.throws(()=>s.compile({mode:'full'}));
      s.close();
    }
  });
}

const borders=['none','thin','medium','dashed','dotted','thick','double','hair','mediumDashed','dashDot','mediumDashDot',
  'dashDotDot','mediumDashDotDot','slantDashDot'];
const stylesPath='xl/styles.xml';
const style=(range,border,readingOrder=1)=>({kind:'sheet.setRangeStyle',sheetId,range,style:{border,alignment:{readingOrder}}});
const paint=(s,ref)=>previewCellStyle(model(s).cellPresentations.get(ref).resolvedStyle);
const checkStyles=(strict,styleXml,valid=true)=>{
  if (!schemaRoot) return;
  const xsd=join(schemaRoot,strict?'schema1':'schema4','sml.xsd');
  const r=spawnSync('xmllint',['--nonet','--noout','--schema',xsd,'-'],{input:styleXml});
  assert.equal(r.status,valid?0:3,String(r.stderr));
};
for (const strict of [true,false]) {
  test((strict?'Strict':'Transitional')+' S-21 leading/trailing edges, borders and directional layout',()=>{
    const s=open('edges.xlsx',sample(strict,grid),opts);
    const leading={style:'thin',color:{kind:'rgb',rgb:'FFFF0000'}};
    const trailing={style:'double',color:{kind:'rgb',rgb:'FF0000FF'}};
    const edges={left:leading,right:trailing,top:{style:'medium'},bottom:{style:'thin'},diagonal:{style:'dashed'},
      vertical:{style:'medium'},horizontal:{style:'thin'},diagonalUp:true,diagonalDown:true,outline:false};
    s.apply(style('A1',edges,1));
    s.apply(style('B1',edges,2));
    s.apply(style('C1',{start:leading,end:trailing,top:edges.top},2));
    s.apply(style('A1',{start:{style:'medium'}}));
    const check=doc=>{
      const a=paint(doc,'A1'),b=paint(doc,'B1'),c=paint(doc,'C1');
      assert.match(a.borderLeft,/#FF0000/iu);
      assert.match(a.borderRight,/#0000FF/iu);
      assert.match(b.borderLeft,/#0000FF/iu);
      assert.match(b.borderRight,/#FF0000/iu);
      assert.equal(c.borderLeft,b.borderLeft);
      assert.equal(c.borderRight,b.borderRight);
      const border=model(doc).cellPresentations.get('A1').resolvedStyle.border;
      assert.deepEqual([border.start.style,border.diagonalUp,border.diagonalDown,border.outline],['medium',true,true,false]);
    };
    check(s);
    const before=s.serialize();
    for(const bad of [{left:{style:'bold'}},{left:leading,start:trailing},{end:{style:'Thin'}}]) {
      assert.throws(()=>s.apply(style('D1',bad)));
      assert.deepEqual(s.serialize(),before);
    }
    s.apply({kind:'document.batch',commands:borders.map((value,i)=>style('G'+(i+1),{top:{style:value}}))});
    for(const mode of ['incremental','full']) {
      const {bytes}=s.compile({mode});
      const xml=strFromU8(unzipSync(bytes)[stylesPath]);
      checkStyles(strict,xml);
      if(strict) assert.doesNotMatch(xml,/<(?:left|right)\b/u);
      else assert.match(xml,/<left\b/u);
      const copy=open('roundtrip.xlsx',bytes,opts);
      check(copy);
      borders.forEach((value,i)=>assert.equal(model(copy).cellPresentations.get('G'+(i+1)).resolvedStyle.border.top.style,value));
      copy.close();
      const prefix=xml.match(/<styleSheet[^>]*>/u)[0]+'<borders count="1"><border>';
      const sample=body=>prefix+body+'</border></borders></styleSheet>';
      checkStyles(strict,sample(''));
      checkStyles(strict,sample('<start/><end/><top/><bottom/><diagonal/><vertical/><horizontal/>'));
      checkStyles(strict,sample('<left/><right/>'),!strict);
      for(const edge of ['start','end','top','bottom','diagonal','vertical','horizontal',...(strict?[]:['left','right'])]) {
        const child='<'+edge+'><color rgb="FF001122"/></'+edge+'>';
        checkStyles(strict,sample(child));
        checkStyles(strict,sample(child+child),false);
        checkStyles(strict,sample('<'+edge+' style="extra"/>'),false);
        checkStyles(strict,sample('<'+edge+'><color/><color/></'+edge+'>'),false);
      }
      checkStyles(strict,sample('<top/><start/>'),false);
      checkStyles(strict,sample('<horizontal/><vertical/>'),false);
    }
    s.close();
  });
}
