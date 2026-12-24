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
import assert from 'node:assert/strict';
import { mkdirSync,readFileSync,writeFileSync } from 'node:fs';
import { join,resolve } from 'node:path';
import { pathToFileURL } from 'node:url';
import { test } from 'node:test';
import { strFromU8,unzipSync } from 'fflate';

export const rtdFixture='xlsx-127-native-realtime-quotes.xlsx';
export const rtdFeedFile='xlsx-127-local-realtime-topics.json';
export const rtdSheet='Real-time quotes';
export const singleRtd='RTD("stockprice.rtd","NASD","MSFT")';
export const tripleRtd='RTD("stockprice.rtd","NASD","MSFT","GOOG","AMZN")';
export const firstValues=[412.75,178.5,183.25];
export const updatedValues=[419.5,181,180.75];
export const feedFor=values=>JSON.stringify({program:'stockprice.rtd',server:'NASD',topics:[
  {arguments:['MSFT'],value:values[0]}, {arguments:['MSFT','GOOG','AMZN'],value:[values]},
]},null,2)+'\n';

export function testRtdPackage(bytes) {
  const entries=unzipSync(bytes), sheet=strFromU8(entries['xl/worksheets/sheet1.xml']);
  assert.match(sheet,/<(?:\w+:)?f\b[^>]*>RTD\("stockprice\.rtd","NASD","MSFT"\)<\//u);
  assert.match(sheet,/<(?:\w+:)?f\b(?=[^>]*t="array")(?=[^>]*ref="D5:F5")[^>]*>RTD\("stockprice\.rtd","NASD","MSFT","GOOG","AMZN"\)<\//u);
  assert.ok(!sheet.includes('_xlfn.RTD'));
  const cached=(reference,value)=>assert.match(sheet, new RegExp(`<(?:(\\w+):)?c\\b[^>]*r="${reference}"[^>]*>(?:(?!<\\/(?:(?:\\w+):)?c>).)*<(?:(?:\\w+):)?v>${String(value).replace('.','\\.')}<`, 'su'));
  cached('D4',updatedValues[0]);
  updatedValues.forEach((value,index)=>cached('DEF'[index]+'5',value));
  cached('D6',updatedValues.reduce((a,b)=>a+b,0));
  cached('D7','#N/A');
  const metadata = Object.keys(entries).find(part=>part.startsWith('xl/') && part.endsWith('.xml') && strFromU8(entries[part]).includes('XLDAPR'));
  assert.ok(metadata);
}

if (process.argv[1] && import.meta.url===pathToFileURL(resolve(process.argv[1])).href) {
  const fixtures=resolve(process.argv[2]??'../../test_echo_code/test1/__echoink_document_fixtures__/xlsx');
  const output=resolve(process.argv[3]??'dist/test-results/xlsx-rtd');
  const tree=resolve(process.env.MOKREW_DOCUMENT_TREE??'dist/tree');
  const {createXlsxDocumentSession:open}=await import(pathToFileURL(join(tree,'node_modules/@mokrew/growth.document.xlsx/dist/engine/xlsxRuntime/session.js')));
  const path=join(fixtures,rtdFixture),original=readFileSync(path),doc=open(path,original);
  const sheet=doc.ast().workbook.sheets[0].id;
  const initial=readFileSync(join(fixtures,rtdFeedFile),'utf8');
  const updated=feedFor(updatedValues);
  const setFeed=payload=>doc.readWorkbookView({view:'rtd-feed',connection:'local-test',payload});
  const at=(session,reference)=>session.readWorkbookView({view:'grid',sheet,rowStart:4,rowCount:5,columnStart:4,columnCount:3})
    .rows.flatMap(row=>row.cells).find(cell=>cell.ref===reference)?.value;
  const write={kind:'sheet.setCell',sheet,cell:'D5',value:null,formula:{kind:'normal',text:tripleRtd}};
  const result=(session,values)=> {
    assert.equal(Number(at(session,'D4')),values[0]);
    assert.deepEqual(['D5','E5','F5'].map(ref=>Number(at(session,ref))),values);
    assert.equal(Number(at(session,'D6')),values.reduce((a,b)=>a+b,0));
  };

  test('XLSX-V312 RTD returns the scalar and multiple-value results of §18.17.7.284 and updates dependent cells',()=>{
    assert.equal(setFeed(initial).connected,true);
    doc.apply(write);
    result(doc,firstValues);
    assert.equal(at(doc,'D7'),'#N/A');
    assert.notEqual(at(doc,'D8'),'#N/A','an unconnected provider keeps original cached status');
    assert.throws(()=>setFeed('{broken JSON'),SyntaxError);
    result(doc,firstValues);
    assert.equal(setFeed(updated).connected,true);
    result(doc,updatedValues);
    assert.equal(doc.readWorkbookView({view:'rtd-feed',connection:'other-client',payload:null}).connected,true);
    const capture={kind:'workbook.captureRtd',payload:updated};
    const applied=doc.apply(capture);
    assert.ok(applied.structuralChanges.some(change=>change.property==='formulaCache'));
    const saved=doc.save();
    testRtdPackage(saved);
    assert.equal(setFeed(null).connected,false);
    result(open(path,saved),updatedValues);
    const replay=open(path,original);
    replay.apply(write);
    replay.apply(capture);
    result(replay,updatedValues);
    mkdirSync(output,{recursive:true});
    writeFileSync(join(output,rtdFixture),saved);
  });
}
