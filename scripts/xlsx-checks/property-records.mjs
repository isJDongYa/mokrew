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
import { documentCheck, installed } from '../document-check.mjs';
import assert from 'node:assert/strict';
import { test } from 'node:test';
import { readFileSync } from 'node:fs';
import { join } from 'node:path';
import { unzipSync, zipSync } from 'fflate';
import { createEmptyXlsxDocumentSession as blank, createXlsxDocumentSession as open } from '../xlsx-session.mjs';

const checkFiles = documentCheck('xlsx', 'property-records');

const sheetId = 'workbook:sheet:1', sheetPart = 'xl/worksheets/sheet1.xml', bookPart = 'xl/workbook.xml';
const sheetRels = 'xl/worksheets/_rels/sheet1.xml.rels';
const sheet = s => s.ast().worksheets.get(sheetId);
const command = (name, options) => ({ kind: 'sheet.' + name, sheetId, ...options });
const reopen = s => open('reopened.xlsx', s.serialize());
const xml = (files, path) => Buffer.from(files[path]).toString();
const edit = (files, path, before, after) => {
  const source = xml(files, path);
  assert.ok(source.includes(before), before);
  files[path] = Buffer.from(source.replace(before, after));
};
const contents = (name, contentType, value) => ({ name, contentType, dataBase64: Buffer.from(value).toString('base64') });

test('C-036 table defaults, tab colour, phonetic properties, smart tags preserve siblings', () => {
  const s = blank();
  const apply = (name, options) => s.apply(command(name, options));
  apply('setProperties', { codeName: 'Local_1', syncHorizontal: true });
  apply('setTabColor', { rgb: 'FFFEDDCC' });
  apply('setFormatProperties', { defaultColumnWidth: 22, defaultRowHeight: 21, customHeight: true });
  apply('setPhoneticProperties', { properties: { fontId: 0, type: 'Hiragana', alignment: 'left' } });
  s.apply({ kind: 'workbook.setSmartTagRegistry', registry: { types: [{ namespaceUri: 'urn:revenue', name: 'Region' }] } });
  const tags = [{ typeIndex: 0, xmlBased: true, properties: [{ key: 'ID', value: '007' }, { key: '地区', value: '上海' }] }];
  apply('setSmartTags', { cells: [{ reference: 'A1', tags }, { reference: 'C1', tags }] });
  apply('setProperties', { codeName: 'Updated' });
  apply('setFormatProperties', { defaultRowHeight: 30 });
  apply('setTabColor', { rgb: 'FF002244' });
  apply('setPhoneticProperties', { patch: true, properties: { alignment: 'center' } });
  const cells = structuredClone(sheet(s).smartTags);
  cells[0].tags[0].properties[1].value = '成都';
  apply('setSmartTags', { cells });
  const w = sheet(reopen(s));
  assert.equal(w.properties.codeName, 'Updated');
  assert.equal(w.properties.syncHorizontal, true);
  assert.equal(w.properties.tabColor.rgb, 'FF002244');
  assert.equal(w.format.defaultColumnWidth, 22);
  assert.equal(w.format.defaultRowHeight, 30);
  assert.equal(w.format.customHeight, true);
  assert.deepEqual(w.phoneticProperties, { fontId: 0, type: 'Hiragana', alignment: 'center' });
  assert.deepEqual(w.smartTags, cells);
  const before = s.ast();
  assert.throws(() => apply('setPhoneticProperties', { patch: true, properties: { alignment: 'bad' } }), /alignment/);
  assert.throws(() => apply('setSmartTags', { cells: [{ reference: 'A1', tags: [{ typeIndex: 99 }] }] }), /registry/);
  assert.equal(s.ast(), before);
});

test('C-036 S-P05 opaque XML and binary parts, targeted update, rejection and undo', () => {
  const s = blank();
  const save = (properties, patch = false) => s.apply(command('setCustomProperties', { properties, patch }));
  const source = '<data xmlns="urn:record">颜色 &amp; 果実</data>';
  save([contents('纳入', 'application/xml', source), contents('opaque', 'application/octet-stream', [255, 0, 1])]);
  const [doc, bin] = sheet(s).customProperties;
  assert.equal(doc.storage, 'opaque-xml');
  assert.equal(bin.storage, 'opaque-binary');
  assert.equal(doc.execution, 'inert-never-execute');
  const before = s.ast(), original = unzipSync(s.serialize());
  assert.throws(() => save([{ name: 'bad', dataBase64: 'AAAA' }], true), /Unknown/);
  assert.throws(() => save([{ name: '纳入', dataBase64: 'xx' }], true), /base64/);
  assert.equal(s.ast(), before);
  save([{ name: 'opaque', dataBase64: 'YQ==' }], true);
  const after = reopen(s), [doc2, bin2] = sheet(after).customProperties;
  assert.deepEqual(doc2, doc);
  assert.equal(bin2.relationshipId, bin.relationshipId);
  assert.notEqual(bin2.sha256, bin.sha256);
  assert.equal(after.ast().workbook.documentProperties.custom.length, 0);
  const files = unzipSync(s.serialize());
  assert.equal(xml(files, doc.partPath), source);
  assert.equal(xml(files, bin.partPath), 'a');
  assert.deepEqual(files[sheetRels], original[sheetRels]);
  s.undo();
  assert.deepEqual(sheet(reopen(s)).customProperties, [doc, bin]);
  edit(files, sheetRels, '/customProperty"', '/invalidProperty"');
  const [issue] = open('wrong.xlsx', zipSync(files)).ast().parseDiagnostics;
  assert.equal(issue.partPath, sheetPart);
  assert.match(issue.message, /relationship type/);
});

test('C-037 edits existing workbook and sheet records locally, with stable ids and references', () => {
  const raw = unzipSync(blank().serialize());
  edit(raw, bookPart, '</workbook>',
    '<definedNames><definedName name="North">Sheet1!$A$1</definedName><definedName name="South">Sheet1!$B$2</definedName></definedNames>'
    + '<webPublishing allowPng="1" characterSet="UTF-8"/>'
    + '<webPublishObjects count="2"><webPublishObject id="00001" divId="whole" destinationFile="whole.html"/>'
    + '<webPublishObject id="2" divId="part" sourceObject="North" destinationFile="part.html" autoRepublish="1"/>'
    + '</webPublishObjects></workbook>');
  edit(raw, sheetPart, '</worksheet>',
    '<webPublishItems count="2"><webPublishItem id="3" sourceType="range" sourceRef="A1:B2" divId="rng" destinationFile="rng.html" title="图"/>'
    + '<webPublishItem id="4" divId="sheet" sourceType="sheet" destinationFile="local.html"/></webPublishItems></worksheet>');
  const s = open('publish.xlsx', zipSync(raw));
  const settings = s.ast().workbook.webPublishing;
  assert.deepEqual(settings, { css: true, thicket: true, longFileNames: true, vml: false, allowPng: true, targetScreenSize: '800x600', dpi: 96, characterSet: 'UTF-8' });
  const initial = s.ast();
  const book = objectChanges => s.apply({ kind: 'workbook.setWebPublishing', objectChanges, dpi: 144 });
  const item = items => s.apply(command('setWebPublishItems', { items, patch: true }));
  assert.throws(() => book([{ id: 5, sourceObject: 'South' }]), /Unknown/);
  assert.throws(() => item([{ id: 3, sourceReference: null }]), /sourceRef/);
  assert.throws(() => item([{ id: 3, divId: 'sheet' }]), /Duplicate/);
  assert.equal(s.ast(), initial);
  book([{ id: 2, sourceObject: 'South' }]);
  item([{ id: 3, sourceReference: 'B2:C3' }]);
  const post = reopen(s), wb = post.ast().workbook;
  assert.deepEqual(wb.webPublishing, { ...settings, dpi: 144 });
  assert.deepEqual(wb.webPublishObjects, [initial.workbook.webPublishObjects[0], { ...initial.workbook.webPublishObjects[1], sourceObject: 'South' }]);
  assert.equal(wb.webPublishObjects[1].publication, 'metadata-only-never-write');
  const original = initial.worksheets.get(sheetId).webPublishItems;
  assert.deepEqual(sheet(post).webPublishItems, [{ ...original[0], sourceReference: 'B2:C3' }, original[1]]);
  assert.deepEqual(wb.definedNames, initial.workbook.definedNames);
  const saved = unzipSync(s.serialize());
  for (const key of Object.keys(raw).filter(k => k.endsWith('.rels'))) assert.deepEqual(saved[key], raw[key]);
  assert.ok(xml(saved, bookPart).includes('id="00001"'));
  edit(raw, bookPart, 'count="2"', 'count="3"');
  assert.throws(() => open('bad-count.xlsx', zipSync(raw)), /count/);
});

test('S-P05 44 retention fixture keeps custom file and worksheet properties distinct', () => {
  const s = open('44.xlsx', readFileSync(join(checkFiles.fixtures, 'xlsx-44-retention-workbook-structure.xlsx')));
  const custom = s.ast().workbook.documentProperties.custom;
  assert.ok(custom.length);
  assert.equal(sheet(s).customProperties[0].name, 'GaugeCalibrationReceipt');
  s.apply(command('setCustomProperties', { patch: true, properties: [{ name: 'GaugeCalibrationReceipt', dataBase64: 'QQ==' }] }));
  const post = reopen(s);
  assert.deepEqual(post.ast().workbook.documentProperties.custom, custom);
  assert.equal(sheet(post).customProperties[0].byteLength, 1);
});

const { updateOoxmlPackageProperties } = await installed('document/dist/opc/ooxml/properties.js');
const docParts = ['docProps/core.xml', 'docProps/app.xml', 'docProps/custom.xml'];
const format = '{D5CDD505-2E9C-101B-9397-08002B2CF9AE}';
const property = (name, pid, value) => '<property fmtid="' + format + '" pid="' + pid + '" name="' + name + '">' + value + '</property>';
function withProperties() {
  const entries = new Map(Object.entries(unzipSync(blank().serialize())));
  updateOoxmlPackageProperties(entries, {
    core: { title: '中文 Titel', created: '2024-02-29T12:48:30+08:00', modified: '2024-03-01', description: '' },
    extended: { Pages: 2, AppVersion: '16.0000', Company: '001', SharedDoc: true },
    custom: { Reviewed: { type: 'bool', value: false }, 工作组: { type: 'lpwstr', value: '' } },
  });
  const files = Object.fromEntries(entries);
  edit(files, docParts[0], '<dc:title>', '<other:title xmlns:other="urn:custom">保留</other:title><dc:title>');
  edit(files, docParts[0], '</cp:coreProperties>', '<cp:keywords xml:lang="en-US">color<cp:value xml:lang="fr-FR">couleur</cp:value>'
    + '<cp:value xml:lang="zh-CN">颜色</cp:value></cp:keywords></cp:coreProperties>');
  edit(files, docParts[1], '<Properties xmlns=', '<Properties xmlns:vt="http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes" xmlns=');
  edit(files, docParts[1], '</Properties>', '<HeadingPairs><vt:vector baseType="variant" size="2">'
    + '<vt:variant><vt:lpstr>Sheets</vt:lpstr></vt:variant><vt:variant><vt:i4>1</vt:i4></vt:variant></vt:vector></HeadingPairs>'
    + '<TitlesOfParts><vt:vector baseType="lpstr" size="1"><vt:lpstr>Sheet1</vt:lpstr></vt:vector></TitlesOfParts></Properties>');
  edit(files, docParts[2], '</Properties>', property('多态', 4, '<vt:vector size="3" baseType="variant">'
    + '<vt:variant><vt:bool>0</vt:bool></vt:variant><vt:variant><vt:null/></vt:variant>'
    + '<vt:variant><vt:ui8>18446744073709551615</vt:ui8></vt:variant></vt:vector>')
    + property('空', 5, '<vt:empty/>') + '<other:property xmlns:other="urn:custom">保留</other:property></Properties>');
  return files;
}
const metadata = files => open('typed.xlsx', zipSync(files)).ast().workbook.documentProperties;

test('S-11 parsed document properties preserve scalar types, language tags, empty and unknown data', () => {
  const files = withProperties();
  const p = metadata(files);
  assert.equal(p.diagnostics.length, 1);
  assert.match(p.diagnostics[0].message, /namespace/);
  assert.equal(p.core.title, '中文 Titel');
  assert.equal(p.core.description, '');
  assert.equal(p.core.created, '2024-02-29T12:48:30+08:00');
  assert.deepEqual(p.core.keywords, [{ value: 'color', language: 'en-US' }, { value: 'couleur', language: 'fr-FR' }, { value: '颜色', language: 'zh-CN' }]);
  assert.equal(p.extended.AppVersion, '16.0000');
  assert.equal(p.extended.Company, '001');
  assert.equal(p.extended.Pages, 2);
  assert.equal(p.extended.SharedDoc, true);
  assert.deepEqual(p.extended.HeadingPairs.items, [{ valueType: 'lpstr', value: 'Sheets' }, { valueType: 'i4', value: 1 }]);
  assert.equal(p.extended.TitlesOfParts.items[0].value, 'Sheet1');
  assert.equal(p.custom.length, 4);
  assert.equal(p.custom[1].value, '');
  assert.equal(p.custom[2].propertyId, 4);
  assert.deepEqual(p.custom[2].value.items, [{ valueType: 'bool', value: false }, { valueType: 'null', value: null },
  { valueType: 'ui8', value: '18446744073709551615' }]);
  assert.equal(p.custom[3].valueType, 'empty');
  const entries = new Map(Object.entries(files));
  updateOoxmlPackageProperties(entries, { core: { title: '改名' }, custom: { Reviewed: { type: 'bool', value: true } }, extended: { Pages: 3 } });
  const changed = Object.fromEntries(entries);
  assert.match(xml(changed, docParts[0]), />保留<\/other:title>/);
  assert.match(xml(changed, docParts[2]), />保留<\/other:property>/);
  const s = open('props.xlsx', zipSync(changed));
  s.apply({ kind: 'sheet.setCell', sheet: sheetId, cell: 'A1', value: 'new' });
  const post = reopen(s).ast().workbook.documentProperties;
  assert.deepEqual(post, {
    ...p, core: { ...p.core, title: '改名' }, extended: { ...p.extended, Pages: 3 },
    custom: [{ ...p.custom[0], value: true }, ...p.custom.slice(1)]
  });
});

test('S-11 invalid typed metadata is diagnosed by field, invalid writes fail', () => {
  for (const [part, before, after, reason] of [
    [0, '2024-02-29', '2023-02-29', /date/],
    [0, 'dcterms:W3CDTF', 'dcterms:other', /xsi:type/],
    [1, '<Pages>2', '<Pages>1.1', /integer/],
    [1, 'size="2"', 'size="3"', /vector size/],
    [2, 'pid="4"', 'pid="3"', /duplicate pid/],
    [2, 'name="多态"', 'name="Reviewed"', /duplicate name/],
    [2, 'baseType="variant"', 'baseType="i4"', /baseType/],
    [2, '<vt:bool>0', '<vt:bool>bad', /boolean/],
    [2, '18446744073709551615', '18446744073709551616', /overflow/],
  ]) {
    const files = withProperties();
    edit(files, docParts[part], before, after);
    const issue = metadata(files).diagnostics.find(item => reason.test(item.message));
    assert.ok(issue, String(reason));
    assert.equal(issue.partPath, docParts[part]);
    assert.match(issue.message, reason);
  }
  const entries = new Map(Object.entries(withProperties()));
  const update = patch => updateOoxmlPackageProperties(entries, patch);
  assert.throws(() => update({ custom: { Duplicate: { type: 'i4', value: 3, propertyId: 2 } } }), /Duplicate/);
  assert.throws(() => update({ core: { modified: '2024-02-31' } }), /date/);
  assert.throws(() => update({ extended: { Pages: 1.4 } }), /integer/);
  assert.throws(() => update({ extended: { HeadingPairs: '1' } }), /structured/);
});

test('S-P05 distinct worksheets sharing one target separate on write', () => {
  const initial = blank();
  initial.apply(command('setCustomProperties', { properties: [contents('Shared', 'application/octet-stream', 'initial')] }));
  const files = unzipSync(initial.serialize());
  const sheet2 = 'xl/worksheets/sheet2.xml';
  files[sheet2] = files[sheetPart];
  files['xl/worksheets/_rels/sheet2.xml.rels'] = files[sheetRels];
  edit(files, bookPart, '</sheets>', '<sheet name="Sheet2" sheetId="2" r:id="rId2"/></sheets>');
  edit(files, 'xl/_rels/workbook.xml.rels', '</Relationships>',
    '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet2.xml"/></Relationships>');
  edit(files, '[Content_Types].xml', '</Types>',
    '<Override PartName="/xl/worksheets/sheet2.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/></Types>');
  const s = open('two.xlsx', zipSync(files));
  const shared = sheet(s).customProperties[0];
  s.apply(command('setCustomProperties', { patch: true, properties: [{ name: 'Shared', dataBase64: 'YQ==' }] }));
  const after = reopen(s);
  const second = after.ast().worksheets.get('workbook:sheet:2').customProperties[0];
  assert.equal(second.sha256, shared.sha256);
  assert.equal(second.partPath, shared.partPath);
  assert.notEqual(second.partPath, sheet(after).customProperties[0].partPath);
});

test('S-11 properties in a Strict package with locally declared prefixes', () => {
  const files = unzipSync(blank().serialize());
  for (const key of Object.keys(files)) {
    files[key] = Buffer.from(xml(files, key)
      .replaceAll('http://schemas.openxmlformats.org/officeDocument/2006/relationships', 'http://purl.oclc.org/ooxml/officeDocument/relationships')
      .replaceAll('http://schemas.openxmlformats.org/spreadsheetml/2006/main', 'http://purl.oclc.org/ooxml/spreadsheetml/main'));
  }
  const entries = new Map(Object.entries(files));
  updateOoxmlPackageProperties(entries, { core: { revision: '7' }, extended: { Company: 'One' }, custom: { Strict: { type: 'bool', value: true } } });
  const first = Object.fromEntries(entries);
  assert.match(xml(first, docParts[1]), /ooxml\/officeDocument\/extendedProperties/);
  assert.match(xml(first, docParts[2]), /ooxml\/officeDocument\/customProperties/);
  edit(first, docParts[0], ' xmlns:dc="http://purl.org/dc/elements/1.1/"', '');
  edit(first, docParts[0], ' xmlns:dcterms="http://purl.org/dc/terms/"', '');
  edit(first, docParts[0], ' xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance"', '');
  const next = new Map(Object.entries(first));
  updateOoxmlPackageProperties(next, { core: { title: '名前', created: '2024-03-01' }, extended: { Company: 'Two' } });
  const props = metadata(Object.fromEntries(next));
  assert.equal(props.diagnostics, undefined);
  assert.equal(props.core.title, '名前');
  assert.equal(props.core.created, '2024-03-01');
  assert.equal(props.extended.Company, 'Two');
  assert.equal(props.custom[0].value, true);
});
