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
import { documentCheck } from '../document-check.mjs';
import assert from 'node:assert/strict';
import { readFileSync } from 'node:fs';
import { resolve } from 'node:path';
import { test } from 'node:test';
import { zipSync, unzipSync } from 'fflate';
import { createXlsxDocumentSession } from '../xlsx-session.mjs';

const checkFiles = documentCheck('xlsx', 'special-sheets');

const fixtures = checkFiles.fixtures;
const filename = 'xlsx-44-retention-workbook-structure.xlsx';
const bytes = readFileSync(resolve(fixtures, filename));
const chart = 'xl/chartsheets/sheet1.xml', chartLinks = 'xl/chartsheets/_rels/sheet1.xml.rels';
const dialog = 'xl/dialogsheets/sheet1.xml', dialogLinks = 'xl/dialogsheets/_rels/sheet1.xml.rels';
const office = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const main = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
const drawing = 'http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing';
const packageRel = 'http://schemas.openxmlformats.org/package/2006/relationships';
const types = '[Content_Types].xml';
const txt = data => Buffer.from(data).toString();
const replace = (parts, part, from, to) => {
  const original = txt(parts[part]);
  assert.ok(original.includes(from), from);
  parts[part] = Buffer.from(original.replace(from, to));
};
const open = parts => createXlsxDocumentSession(filename, Buffer.from(zipSync(parts)), { preview:false });
const id = n => 'workbook:sheet:' + n;
const read = (session, n, extra = {}) => session.readWorkbookView({ view:'xlsx-agent-ast',
  selector: { scope:'sheet', sheetId:id(n), ...extra } }).xlsx;
const attachments = [
  ['drawing', 'drawings/dialog.xml', 'application/vnd.openxmlformats-officedocument.drawing+xml', Buffer.from(`<xdr:wsDr xmlns:xdr="${drawing}"/>`)],
  ['control','controls/retention.bin','application/octet-stream',Buffer.from([0,1,2,225])],
  ['oleObject','embeddings/retention.bin','application/vnd.openxmlformats-officedocument.oleObject',Buffer.from([255,128,0])],
  ['printerSettings','printerSettings/dialog.bin','application/vnd.openxmlformats-officedocument.spreadsheetml.printerSettings',Buffer.from([2,19,0])],
];
function sample(strict = false) {
  const parts = unzipSync(bytes);
  replace(parts, chart, 'workbookViewId="0"', 'workbookViewId="0" zoomScale="141" zoomToFit="1" tabSelected="1"');
  replace(parts, chart, '<x:drawing ', '<x:sheetProtection content="1" objects="true"/><x:drawing ');
  parts[dialog] = Buffer.from(`<dialogsheet xmlns="${main}" xmlns:r="${office}">
    <sheetViews><sheetView workbookViewId="0" zoomScale="85"/></sheetViews>
    <sheetProtection sheet="1" objects="1"/>
    <printOptions horizontalCentered="1"/>
    <pageMargins left="0.6" right="0.4" top="1" bottom="1" header="0.2" footer="0.2"/>
    <pageSetup paperSize="9" orientation="landscape" r:id="printerSettings"/>
    <headerFooter><oddHeader>Inspection</oddHeader></headerFooter>
    <drawing r:id="drawing"/>
    <oleObjects><oleObject shapeId="1032" progId="Package" r:id="oleObject"/></oleObjects>
    <controls><control shapeId="1029" name="Check" r:id="control"/></controls>
  </dialogsheet>`);
  parts[dialogLinks] = Buffer.from(`<Relationships xmlns="${packageRel}">` +
    attachments.map(([role, target]) => `<Relationship Id="${role}" Type="${office}/${role}" Target="../${target}"/>`).join('') +
    '</Relationships>');
  for (const [,target,type,data] of attachments) {
    parts['xl/' + target] = data;
    replace(parts, types, '</ct:Types>', `<ct:Override PartName="/xl/${target}" ContentType="${type}"/></ct:Types>`);
  }
  if (strict) for (const [part, data] of Object.entries(parts)) {
    if (!part.endsWith('.xml') && !part.endsWith('.rels')) continue;
    parts[part] = Buffer.from(txt(data).replaceAll(main,'http://purl.oclc.org/ooxml/spreadsheetml/main')
      .replaceAll(office,'http://purl.oclc.org/ooxml/officeDocument/relationships')
      .replaceAll('http://schemas.openxmlformats.org/drawingml/2006/','http://purl.oclc.org/ooxml/drawingml/'));
  }
  return parts;
}
test('S-P02/P07 original sheet identities, default views and grid isolation', () => {
  const session = open(unzipSync(bytes));
  assert.deepEqual(read(session,2).views,[{workbookViewId:0,zoomScale:100,zoomToFit:false,tabSelected:false}]);
  assert.equal(read(session,3).total,0);
  for (const [n, kind] of [[2,'chartSheet'],[3,'dialogSheet']]) {
    const page = read(session,n);
    assert.equal(page.sheet.kind,kind);
    assert.equal(page.sheet.grid,'unavailable');
    assert.equal(session.ast().worksheets.has(id(n)),false);
    assert.throws(() => session.apply({kind:'sheet.setCell',sheet:id(n),cell:'A1',value:8}));
    assert.equal(session.state().revision,0);
  }
});
for (const strict of [false,true]) test('S-P02/P07 dedicated views, protection, page and opaque bindings after full compile ' +
  (strict ? 'Strict' : 'Transitional'), async () => {
  const parts = sample(strict);
  const session = open(parts);
  session.apply({kind:'sheet.setCell',sheet:id(1),cell:'L9',value:78});
  const compiled = session.compile({mode:'full'}).bytes;
  const again = createXlsxDocumentSession(filename, compiled, {preview:false});
  for (const doc of [session,again]) {
    assert.equal(doc.ast().source.family, strict ? 'strict' : 'transitional');
    const a = read(doc,2), b = read(doc,3);
    assert.deepEqual(a.views,[{workbookViewId:0,zoomScale:141,zoomToFit:true,tabSelected:true}]);
    assert.equal(a.protection.content,true);
    assert.equal(a.protection.objects,true);
    assert.equal(a.items[0].target,'xl/drawings/drawing1.xml');
    assert.equal(b.views[0].zoomScale,85);
    assert.equal(b.protection.sheet,true);
    assert.equal(b.printSettings.printOptions.horizontalCentered,true);
    assert.equal(b.printSettings.margins.left,0.6);
    assert.equal(b.printSettings.pageSetup.orientation,'landscape');
    assert.equal(b.printSettings.pageSetup.printerSettingsPartPath,'xl/printerSettings/dialog.bin');
    assert.equal(b.items.find(item=>item.role==='control').shapeId,1029);
    assert.equal(b.items.find(item=>item.role==='oleObject').name,'Package');
    assert.equal(read(doc,3,{limit:1}).nextOffset,1);
    assert.deepEqual(b.items.map(item=>item.target).sort(),attachments.map(([,target])=>'xl/'+target).sort());
  }
  const saved = unzipSync(compiled);
  for (const [,target] of attachments.slice(1)) assert.ok(Buffer.from(saved['xl/' + target]).equals(parts['xl/'+target]));
  for (const part of [chart,dialog]) {
    const report = await again.validateSchema({part});
    assert.equal(report.checkedParts,1);
    assert.equal(report.invalidParts,0,JSON.stringify(report.issues));
  }
});
test('S-P02/P07 malformed metadata and broken bindings are diagnosed at the source sheet', () => {
  for (const [part, from, to, reason] of [
    [chart,'zoomScale="141"','zoomScale="401"',/zoomScale/],
    [chart,'workbookViewId="0"','workbookViewId="8"',/workbookViewId/],
    [chart,'content="1"','content="wrong"',/content/],
    [chart,'content="1"','sheet="1"',/worksheet protection/],
    [chart,'<x:drawing r:id="R43a821b6d64544e4" />','',/Missing chartsheet drawing/],
    [chartLinks,'</Relationships>',`<Relationship Id="extra" Type="${office}/styles" Target="../styles.xml"/></Relationships>`,/Unexpected chartsheet/],
    [chart,'<x:drawing ', '<x:sheetData/><x:drawing ',/grid/],
    [chart,'<x:sheetView ', '<x:sheetView workbookViewId="0"/><x:sheetView ',/workbookViewId/],
    [chartLinks,office+'/drawing',office+'/worksheet',/drawing/],
    [dialog,'r:id="drawing"','r:id="control"',/drawing/],
    [dialog,'r:id="control"','r:id="missing"',/control/],
    [dialog,'shapeId="1032"','shapeId="-1"',/shapeId/],
    [dialog,'r:id="printerSettings"','r:id="oleObject"',/printer settings/],
    [dialogLinks,'Id="control"','Id="control" TargetMode="External"',/control/],
    [types,'spreadsheetml.printerSettings','spreadsheetml.other',/printerSettings/],
    [dialogLinks,'../controls/retention.bin','../controls/absent.bin',/Missing control/],
    [dialogLinks,'../drawings/dialog.xml','../workbook.xml',/drawing part/],
    [types,'spreadsheetml.dialogsheet+xml','spreadsheetml.worksheet+xml',/dialogsheet/],
  ]) {
    const parts = sample();
    replace(parts,part,from,to);
    assert.throws(()=>open(parts),reason);
  }
});
