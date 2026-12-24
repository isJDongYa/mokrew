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
import { createEmptyXlsxDocumentSession as blank, createXlsxDocumentSession as open, xlsxSchemaCheck } from '../xlsx-session.mjs';
import assert from 'node:assert/strict';
import {test} from 'node:test';
import {spawnSync} from 'node:child_process';
import {join} from 'node:path';
import {readdirSync,readFileSync} from 'node:fs';
import {unzipSync,zipSync,strToU8,strFromU8} from 'fflate';

const runFiles=xlsxSchemaCheck('date-storage');
const {fixtures,schema}=runFiles;
const sheetId='workbook:sheet:1',path='xl/worksheets/sheet1.xml';
const typed=(cell,iso,id=sheetId)=>({kind:'sheet.setTypedCell',sheetId:id,cell,content:{kind:'date',iso}});
const get=(s,cell,id=sheetId)=>s.readWorkbookView({view:'xlsx-agent-ast',selector:{scope:'cell',sheetId:id,cell}}).xlsx.cell;
const diagnostics=s=>s.readWorkbookView({view:'xlsx-agent-ast',selector:{scope:'diagnostics',limit:100}}).xlsx.items
  .filter(d=>d.code==='XLSX_TRANSITIONAL_ISO_DATE');
const validate=(xml,strict,valid=true)=>{
  const xsd=join(schema,strict?'schema1':'schema4','sml.xsd');
  const check=spawnSync('xmllint',['--nonet','--noout','--schema',xsd,'-'],{input:xml});
  assert.equal(check.status,valid?0:3,check.stderr.toString());
  return check.stderr.toString().split('\n').filter(line=>line.includes('Schemas validity error'))
    .map(line=>line.split('Schemas validity error : ').at(-1));
};
function seed(strict,system) {
  const original=blank('seed.xlsx');
  const parts=unzipSync(original.serialize());
  original.close();
  if (system==='1904') parts['xl/workbook.xml']=strToU8(strFromU8(parts['xl/workbook.xml'])
    .replace('<bookViews>','<workbookPr date1904="1"/><bookViews>'));
  if (strict) for (const key of Object.keys(parts)) parts[key]=strToU8(strFromU8(parts[key])
    .replaceAll('http://schemas.openxmlformats.org/spreadsheetml/2006/main','http://purl.oclc.org/ooxml/spreadsheetml/main')
    .replaceAll('http://schemas.openxmlformats.org/officeDocument/2006/relationships','http://purl.oclc.org/ooxml/officeDocument/relationships'));
  return open('dates.xlsx',zipSync(parts));
}
for(const strict of [true,false]) for(const system of ['1900','1904']) {
  test('S-21/26/43 '+(strict?'Strict':'Transitional')+' '+system+' typed ISO, precise serial and formula',()=>{
    const s=seed(strict,system);
    const iso=['2024-02-29','2026-01-01T12:00:00','2026-01-01T20:00:00+08:00','2026-01-01T12:00:00.000123456Z'];
    const shift=system==='1904'?1462:0;
    const expected=[45351-shift,46023.5-shift,46023.5-shift,46023.5-shift+123456/86400e9];
    if (!shift) {
      iso.push('1900-02-28','1900-03-01T12:00:00','1900-03-01T01:00:00+02:00');
      // P1 §18.17.4.1 dates start on 1899-12-30. The compatibility gap
      // for 1900-02-29 only applies to the Transitional 1900 system.
      const feb28=59;
      expected.push(feb28,61.5,feb28+23/24);
    } else {
      iso.push('1904-01-01');
      expected.push(0);
    }
    s.apply({kind:'document.batch',commands:iso.flatMap((value,i)=>[typed('A'+(i+1),value),
      {kind:'sheet.setCell',sheet:sheetId,cell:'B'+(i+1),value:null,formula:{kind:'normal',text:'A'+(i+1)+'+0'}}])});
    function verify(doc,physical) {
      assert.equal(doc.ast().workbook.properties.dateSystem,system);
      for (const [i,value] of iso.entries()) {
        const v=get(doc,'A'+(i+1));
        assert.deepEqual([v.storageType,v.valueKind,v.value],[physical?'d':'n','date',value]);
        const serial=expected[i]+Number(physical && !shift && (i===4||i===6));
        assert.ok(Math.abs(get(doc,'B'+(i+1)).value-serial)<1e-11,'calendar '+value);
      }
      assert.deepEqual(diagnostics(doc),[]);
    }
    verify(s,strict);
    for (const mode of ['incremental','full']) {
      const bytes=s.compile({mode}).bytes;
      const parts=unzipSync(bytes);
      validate(parts[path],strict);
      const copy=open('read.xlsx',bytes);
      verify(copy,strict);
      if (!strict) {
        const xml=strFromU8(parts[path]);
        assert.doesNotMatch(xml,/ t="d"/u);
        assert.match(xml,/<v>\d+(?:\.\d+)?<\/v><extLst>/u);
        validate(parts['xl/styles.xml'],false);
        assert.equal(copy.ast().worksheets.get(sheetId).cellPresentations.get('A1').resolvedStyle.numberFormat.code,'yyyy-mm-dd');
        const changed=xml.replace(/<v>[^<]+<\/v>/u,'<v>7</v>');
        const other=open('changed.xlsx',zipSync({...parts,[path]:strToU8(changed)}));
        assert.equal(get(other,'A1').value,7);
        other.close();
        copy.apply({kind:'sheet.setCell',sheet:sheetId,cell:'A1',value:12});
        assert.ok(!strFromU8(unzipSync(copy.serialize())[path]).includes(iso[0]));
      }
      copy.close();
    }
    if(strict) {
      s.apply({kind:'document.setConformance',conformance:'transitional'});
      verify(s,false);
      const bytes=s.serialize();
      validate(unzipSync(bytes)[path],false);
      const again=open('converted.xlsx',bytes);
      verify(again,false);
      again.close();
    } else {
      if (shift) {
        // P4 §15.3.4 explicitly permits negative 1904 serials.
        s.apply(typed('E2','1898-01-02'));
        assert.equal(get(s,'E2').value,'1898-01-02');
        assert.match(strFromU8(unzipSync(s.serialize())[path]),/<c r="E2"[^>]*><v>-2189<\/v>/u);
        assert.ok(s.undo());
      }
      const state=s.state();
      assert.throws(()=>s.apply(typed('E2',shift?'0001-01-01T00:00:00+01:00':'1898-01-02')),/outside|invalid|date year/iu);
      assert.deepEqual(s.state(),state);
    }
    s.close();
  });
}
test('ST_CellType accepted vocabulary for actual cells, empty caches, invalid literals and shared indices',()=>{
  for (const strict of [true,false]) {
    const doc=seed(strict,'1900');
    const parts=unzipSync(doc.serialize());
    doc.close();
    const cells=['<c t="n"><v>0</v></c>','<c t="b"><v>0</v></c>','<c t="e"><v>#N/A</v></c>',
      '<c t="str"><f>""</f><v/></c>','<c t="inlineStr"><is><t>=1+2</t></is></c>','<c t="s"><v>0</v></c>'];
    const date='<c t="d"><v>2024-01-01</v></c>';
    const xml=content=>strToU8(strFromU8(parts[path]).replace('<sheetData/>','<sheetData><row>'+content+'</row></sheetData>'));
    validate(xml(cells.join('')),strict);
    validate(xml(date),strict,strict);
    validate(xml('<c t="invalid"/>'),strict,false);
    const shared='xl/sharedStrings.xml';
    parts[shared]=strToU8(strFromU8(parts[shared]).replace(/<sst([^>]*?)\s*\/>/u,'<sst$1><si><t>alpha</t></si></sst>'));
    const copy=open('types.xlsx',zipSync({...parts,[path]:xml(cells.join(''))}));
    assert.deepEqual(['A1','B1','C1','D1','E1','F1'].map(ref=>get(copy,ref).value),[0,false,'#N/A','','=1+2','alpha']);
    assert.equal(get(copy,'E1').formula,undefined);
    copy.close();
  }
});
test('20 preserved legacy ISO dates in 5 worksheets convert only on explicit write',()=>{
  let count=0;
  for(const name of readdirSync(fixtures).filter(n=>/^xlsx-(18|19|20|45|61)-.*\.xlsx$/u.test(n))) {
    const bytes=readFileSync(join(fixtures,name)),doc=open(name,bytes,{preview:false});
    assert.deepEqual(Buffer.from(doc.serialize()),bytes);
    const issues=diagnostics(doc);
    assert.ok(issues.length,name);
    const cells=issues.map(({sheetId,cell,partPath})=>({id:sheetId,cell,partPath,iso:get(doc,cell,sheetId).value}));
    count+=cells.length;
    const part=cells[0].partPath;
    const errors=validate(unzipSync(bytes)[part],false,false);
    const others=errors.filter(item=>!item.includes("attribute 't'") || !item.includes("value 'd'"));
    assert.equal(errors.length-others.length,cells.length);
    assert.equal(others.length,name.startsWith('xlsx-45-')?2:0);
    for (const issue of others) assert.match(issue,/namespace\}space/u);
    doc.apply({kind:'document.batch',commands:cells.map(v=>typed(v.cell,v.iso,v.id))});
    assert.deepEqual(diagnostics(doc),[]);
    for(const mode of ['incremental','full']) {
      const repaired=doc.compile({mode}).bytes;
      assert.deepEqual(validate(unzipSync(repaired)[part],false,others.length===0),others);
      const copy=open(name,repaired,{preview:false});
      for (const v of cells) {
        const read=get(copy,v.cell,v.id);
        assert.deepEqual([read.storageType,read.valueKind,read.value],['n','date',v.iso]);
      }
      copy.close();
    }
    doc.undo();
    assert.deepEqual(Buffer.from(doc.serialize()),bytes);
    doc.close();
  }
  assert.equal(count,20);
});
