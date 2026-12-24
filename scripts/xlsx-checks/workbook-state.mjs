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
import { test } from 'node:test';
import { join } from 'node:path';
import { readFileSync } from 'node:fs';
import { unzipSync, zipSync } from 'fflate';
import { createEmptyXlsxDocumentSession as blank, createXlsxDocumentSession as open } from '../xlsx-session.mjs';

const checkFiles = documentCheck('xlsx', 'workbook-state');
const path = 'xl/workbook.xml';
const book = s => s.ast().workbook;
const apply = (s, kind, options) => s.apply({ kind: 'workbook.' + kind, ...options });
const reopen = s => open('roundtrip.xlsx', s.serialize());
const xml = s => Buffer.from(unzipSync(s.serialize())[path]).toString();
const touch = s => s.apply({ kind: 'sheet.setCell', sheet: book(s).sheets[0].id, cell: 'X25', value: 'line' });
const make = (before = '', after = '') => {
  const entries = unzipSync(blank().serialize());
  const text = Buffer.from(entries[path]).toString();
  entries[path] = Buffer.from(text.replace('<bookViews>', before + '<bookViews>').replace('</workbook>', after + '</workbook>'));
  return open('records.xlsx', zipSync(entries));
};

const guid = '{5241598E-184F-4437-B5DC-C517FB50E760}';
const defaults = { autoRecover: true, crashSave: false, dataExtractLoad: false, repairLoad: false, explicit: [] };
const modern = { kind: 'modern', algorithm: 'SHA-256', hash: Buffer.alloc(32, 1).toString('base64'), salt: Buffer.alloc(16, 2).toString('base64'), spinCount: 100000 };
const legacy = { kind: 'legacy', hash: 'AFFE', characterSet: 'UTF-8' };
const properties = (s, options) => apply(s, 'setProperties', options);
const security = (s, options) => apply(s, 'setSecurity', options);

test('S-24 §18.2.11 repeated recovery hints retain authored and default flags independently', async () => {
  const s = make('', '<webPublishing/><fileRecoveryPr/><fileRecoveryPr crashSave="true" autoRecover="false"/>'
    + '<webPublishObjects count="1"><webPublishObject id="10" divId="data" destinationFile="local.htm"/></webPublishObjects>');
  assert.deepEqual(book(s).fileRecoveryProperties, [defaults, { ...defaults, autoRecover: false, crashSave: true, explicit: ['autoRecover', 'crashSave'] }]);
  const original = s.ast();
  properties(s, { fileRecoveryChanges: [{ index: 1, repairLoad: true }, { index: 2, dataExtractLoad: true }] });
  const flags = book(reopen(s)).fileRecoveryProperties;
  assert.deepEqual(flags[0], defaults);
  assert.deepEqual(flags[1], { autoRecover: false, crashSave: true, repairLoad: true, dataExtractLoad: false, explicit: ['autoRecover', 'crashSave', 'repairLoad'] });
  assert.deepEqual(flags[2], { ...defaults, dataExtractLoad: true, explicit: ['dataExtractLoad'] });
  assert.match(xml(s), /<fileRecoveryPr\s*\/>/u);
  assert.ok(xml(s).indexOf('<fileRecoveryPr') > xml(s).indexOf('<webPublishing'));
  assert.ok(xml(s).lastIndexOf('<fileRecoveryPr') < xml(s).indexOf('<webPublishObjects'));
  const report = await s.validateSchema({ part: path });
  assert.equal(report.invalidParts, 0);
  s.undo();
  assert.deepEqual(book(s).fileRecoveryProperties, original.workbook.fileRecoveryProperties);
  s.redo();
  properties(s, { fileRecoveryChanges: [{ index: 1, autoRecover: null }] });
  assert.equal(book(s).fileRecoveryProperties[1].autoRecover, true);
  assert.deepEqual(book(s).fileRecoveryProperties[1].explicit, ['crashSave', 'repairLoad']);
  properties(s, { fileRecoveryChanges: null });
  assert.deepEqual(book(reopen(s)).fileRecoveryProperties, []);
  assert.equal(book(s).webPublishObjects[0].divId, 'data');
});

test('S-24 §18.2.13–15 application-defined version strings and ordered group names', async () => {
  const s = make('<fileVersion appName="桌面" lastEdited="13.2-beta" lowestEdited="001" rupBuild="v5" codeName="' + guid + '"/>',
    '<functionGroups><functionGroup name="预算"/><functionGroup/><functionGroup name="Analysis"/></functionGroups>');
  const version = { applicationName: '桌面', lastEdited: '13.2-beta', lowestEdited: '001', build: 'v5', codeName: guid };
  assert.deepEqual(book(s).fileVersion, version);
  assert.deepEqual(book(s).functionGroups, { builtInGroupCount: 16, names: ['预算', null, 'Analysis'] });
  properties(s, { fileVersion: { build: 'Build & Test' }, functionGroups: { builtInGroupCount: 18 } });
  touch(s);
  const after = reopen(s);
  assert.deepEqual(book(after).fileVersion, { ...version, build: 'Build & Test' });
  assert.deepEqual(book(after).functionGroups, { builtInGroupCount: 18, names: ['预算', null, 'Analysis'] });
  properties(s, { fileVersion: { lastEdited: 15, codeName: null }, functionGroups: { names: ['Local', '二'] } });
  assert.deepEqual(book(reopen(s)).fileVersion, { applicationName: '桌面', lastEdited: '15', lowestEdited: '001', build: 'Build & Test' });
  assert.deepEqual(book(reopen(s)).functionGroups, { builtInGroupCount: 18, names: ['Local', '二'] });
  assert.equal((await s.validateSchema({ part: path })).invalidParts, 0);
  properties(s, { fileVersion: null, functionGroups: null });
  assert.equal(book(reopen(s)).fileVersion, undefined);
  assert.equal(book(reopen(s)).functionGroups, undefined);
});

test('S-24 §18.2.12/29 mixed sharing reservation, structure and revision protection survive unrelated edits', async () => {
  const s = blank();
  properties(s, { fileVersion: { lastEdited: '012.0' }, fileRecoveryChanges: [{ index: 0, crashSave: true }] });
  security(s, {
    readOnlyRecommended: true, userName: '核验', sharingVerifier: modern,
    lockStructure: true, lockWindows: true, lockRevision: true, workbookVerifier: legacy, revisionsVerifier: modern
  });
  const state = book(s).security;
  assert.equal(state.protectionIsNotEncryption, true);
  assert.deepEqual(state.sharing, { userName: '核验', readOnlyRecommended: true, verifier: modern });
  assert.deepEqual(state.protection, { lockStructure: true, lockWindows: true, lockRevision: true, workbookVerifier: legacy, revisionsVerifier: modern });
  touch(s);
  const after = reopen(s);
  assert.deepEqual(book(after).security, state);
  assert.equal(book(after).fileVersion.lastEdited, '012.0');
  assert.equal(book(after).fileRecoveryProperties[0].crashSave, true);
  assert.throws(() => security(after, { lockStructure: false }), /保护/);
  assert.throws(() => security(after, { lockRevision: false }), /保护/);
  assert.throws(() => apply(after, 'addSheet', { name: 'blocked' }), /保护/);
  assert.deepEqual(book(after).security, state);
  assert.equal((await after.validateSchema({ part: path })).invalidParts, 0);
});

test('S-24 §18.2.21–26 smart tags and publishing targets remain local records', async () => {
  const s = make('', '<smartTagPr/><smartTagTypes><smartTagType name="Region" namespaceUri="urn:tag" url="https://example.invalid/registry"/></smartTagTypes>'
    + '<webPublishing/><fileRecoveryPr repairLoad="true"/><webPublishObjects count="1"><webPublishObject id="3" divId="part" destinationFile="https://example.invalid/target" autoRepublish="1"/></webPublishObjects>');
  assert.deepEqual(book(s).smartTagProperties, { show: 'all', embed: false });
  apply(s, 'setSmartTagRegistry', { registry: { properties: { embed: true, show: 'noIndicator' }, types: book(s).smartTagTypes } });
  apply(s, 'setWebPublishing', { dpi: 123, objectChanges: [{ id: 3, title: '本地标题' }] });
  const after = reopen(s);
  assert.deepEqual(book(after).smartTagProperties, { show: 'noIndicator', embed: true });
  assert.equal(book(after).smartTagTypes[0].url, 'https://example.invalid/registry');
  assert.equal(book(after).webPublishObjects[0].destinationFile, 'https://example.invalid/target');
  assert.equal(book(after).webPublishObjects[0].title, '本地标题');
  assert.equal(book(after).webPublishObjects[0].publication, 'metadata-only-never-write');
  assert.equal(book(after).webPublishing.dpi, 123);
  assert.equal(book(after).fileRecoveryProperties[0].repairLoad, true);
  assert.equal((await after.validateSchema({ part: path })).invalidParts, 0);
});

test('S-24 malformed singleton, booleans, identifiers, enums and verifier parameters are rejected', () => {
  for (const [before, after, reason] of [
    ['<fileVersion/><fileVersion/>', '', /Duplicate/],
    ['<fileVersion codeName="bad"/>', '', /GUID/],
    ['', '<fileRecoveryPr crashSave="yes"/>', /crashSave/],
    ['', '<functionGroups builtInGroupCount="-1"/>', /builtInGroupCount/],
    ['', '<smartTagPr show="bad"/>', /show/],
    ['', '<webPublishing targetScreenSize="bad"/>', /screen size/],
    ['<fileSharing userName="Writer" reservationPassword="zzzz"/>', '', /legacy/],
    ['<workbookProtection lockStructure="yes"/>', '', /lockStructure/],
    ['<workbookProtection workbookPassword="FFFF" workbookAlgorithmName="SHA-256"/>', '', /ambiguous/],
    ['<workbookProtection revisionsAlgorithmName="SHA-256"/>', '', /incomplete/],
    ['<fileSharing userName="A" algorithmName="SHA-256" saltValue="QQ==" hashValue="Qg==" spinCount="1e3"/>', '', /spinCount/],
  ]) assert.throws(() => make(before, after), reason);
  const s = blank(), initial = s.ast();
  for (const opts of [
    { fileVersion: { codeName: 'bad' } }, { fileRecoveryChanges: [{ index: 2 }] }, { fileRecoveryChanges: [{ index: 0, repairLoad: 2 }] },
    { fileRecoveryChanges: [{ index: 0 }, { index: 0 }] }, { functionGroups: { builtInGroupCount: 4294967296 } },
  ]) assert.throws(() => properties(s, opts));
  assert.throws(() => security(s, { workbookVerifier: { ...modern, salt: 'x' } }), /base64/);
  assert.throws(() => security(s, { revisionsVerifier: { ...modern, spinCount: -1 } }), /spin/);
  assert.equal(s.ast(), initial);
});

test('S-24 §18.18.71 and §18.18.79 smart tag and screen enums, missing names remain absent', async () => {
  const s = make('', '<smartTagTypes><smartTagType namespaceUri="urn:legacy"/></smartTagTypes>');
  assert.equal(book(s).smartTagTypes[0].name, undefined);
  assert.equal(book(s).smartTagTypes[0].activation, 'inert-never-invoke-provider');
  assert.equal((await s.validateSchema({ part: path })).invalidParts, 0);
  touch(s);
  assert.equal(book(reopen(s)).smartTagTypes[0].name, undefined);
  for (const show of ['all', 'none', 'noIndicator']) {
    apply(s, 'setSmartTagRegistry', { registry: { properties: { show }, types: [{ name: 'Legacy', namespaceUri: 'urn:legacy' }] } });
    assert.equal(book(reopen(s)).smartTagProperties.show, show);
  }
  for (const targetScreenSize of ['544x376', '640x480', '720x512', '800x600', '1024x768', '1152x882', '1152x900', '1280x1024', '1600x1200', '1800x1440', '1920x1200']) {
    apply(s, 'setWebPublishing', { targetScreenSize, codePage: 65001, characterSet: 'utf-8' });
    const settings = book(reopen(s)).webPublishing;
    assert.equal(settings.targetScreenSize, targetScreenSize);
    assert.equal(settings.codePage, 65001);
  }
  assert.throws(() => apply(s, 'setWebPublishing', { targetScreenSize: '1x1' }), /screen size/);
  assert.equal((await s.validateSchema({ part: path })).invalidParts, 0);
});

const fixtures = checkFiles.fixtures;
test('S-24 P4 §15.3.1–3 Strict and Transitional real packages retain their own fields', async () => {
  for (const family of ['strict', 'transitional']) {
    for (const name of ['39-' + family + '-calibration-schema', '90-' + family + '-calendar-lexicals']) {
      const file = 'xlsx-' + name + '.xlsx';
      const s = open(file, readFileSync(join(fixtures, file)));
      const original = book(s).security;
      assert.equal(book(s).conformance, family);
      if (family === 'strict') {
        assert.throws(() => security(s, { workbookVerifier: legacy }), /Strict|保护/);
        assert.throws(() => apply(s, 'setWebPublishing', { codePage: 65001 }), /Transitional/);
      }
      properties(s, { fileRecoveryChanges: [{ index: 0, crashSave: true }], fileVersion: { lastEdited: 'v12-beta' } });
      const post = reopen(s);
      assert.deepEqual(book(post).security, original);
      assert.equal(book(post).fileRecoveryProperties[0].crashSave, true);
      assert.equal(book(post).fileVersion.lastEdited, 'v12-beta');
      const report = await post.validateSchema({ part: path });
      assert.equal(report.invalidParts, 0, file);
    }
  }
});
