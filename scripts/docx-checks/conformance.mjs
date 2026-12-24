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
const checkFiles = documentCheck('docx', 'conformance');
import assert from 'node:assert/strict';
import { copyFileSync, existsSync, mkdirSync, mkdtempSync, readFileSync, realpathSync, rmSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { test } from 'node:test';
import { unzipSync } from 'fflate';

const fixtures = checkFiles.fixtures;
const output = checkFiles.output;
const { RunningTree } = await installed('tree/dist/startup.js');
const transitional = 'docx-67-intake-transitional.docx';
const strict = 'docx-67-calibration-strict.docx';
const overlay = 'docx-67-overlay-vml.docx';
const change = 'Bay 67 passed the native instrument handover.';
const transitionalBase = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const strictBase = 'http://purl.oclc.org/ooxml/officeDocument/relationships';
mkdirSync(output, { recursive:true });

async function withDocument(name, run) {
  const root = realpathSync(mkdtempSync(join(tmpdir(),'mokrew-docx-67-')));
  const path = join(root, name);
  copyFileSync(join(fixtures, name), path);
  process.env.MOKREW_DEFAULT_WORKSPACE_DIR = join(root, 'default');
  const runtime = new RunningTree(join(root,'state'));
  try {
    const workspace = await runtime.dispatch('workspace.add', { path:root, name:'Conformance fixtures' });
    const context = { workspace:workspace.id, homeWorkspace:workspace.id };
    const call = (action, args = {}) => runtime.dispatch(action, { ...context, ...args });
    const { id } = await call('document.open', { path });
    const preview = async (doc, args) => (await call('document.preview', { id:doc, ...args })).content;
    const report = (doc, target) => preview(doc, { view:'word-conformance-conversion', target });
    const validate = doc => preview(doc, { view:'word-schema-validation' });
    const write = (doc, target, conformance, revision) =>
      call('document.save', { id:doc, path:target, copy:'word-conformance', conformance, revision });
    await run({ call, id, preview, report, validate, write, path, root });
  } finally {
    await runtime.close();
    rmSync(root, { recursive:true, force:true });
  }
}

test('DOCX-E293 previews and converts a Transitional DOCX to Strict, preserving its native edit, image and relationship target', () => withDocument(transitional, async (
  { call, id, preview, report, validate, write, path, root }) => {
  const opening = await validate(id);
  assert.equal(opening.invalidParts, 0, JSON.stringify(opening));
  const original = readFileSync(path);
  await call('document.mode', { id, edit:true });
  await call('document.command', { id, command:{ kind:'word.insertParagraph', text:change } });
  const state = await call('document.status', { id });
  const result = await report(id, 'strict');
  assert.equal(result.ready, true, JSON.stringify(result));
  assert.deepEqual([result.source, result.target, result.issueCount], ['transitional','strict',0]);
  assert.ok(result.changes.some(item => item.part === 'brief.xml' && item.namespaces && item.onOff === 2));
  assert.ok(result.changes.some(item => item.part === '_rels/brief.xml.rels' && item.relationships === 2));
  assert.equal(Object.hasOwn(result, 'output'), false);
  const target = join(root, 'docx-67-desktop-converted-strict.docx');
  await assert.rejects(write(id,target,'strict',state.revision - 1), /已变更/u);
  await write(id,target,'strict',state.revision);
  await assert.rejects(write(id,target,'strict',state.revision), /EEXIST/u);
  assert.deepEqual(readFileSync(path), original);
  assert.ok((await call('document.status', { id })).dirty);
  const artifacts = unzipSync(readFileSync(target));
  const originalArtifacts = unzipSync(original);
  assert.deepEqual(artifacts['media/calibration.png'], originalArtifacts['media/calibration.png']);
  assert.match(Buffer.from(artifacts['brief.xml']).toString(), /w:conformance="strict"/u);
  assert.match(Buffer.from(artifacts['brief.xml']).toString(), /<w:b w:val="true"\/>/u);
  assert.match(Buffer.from(artifacts['brief.xml']).toString(), /<w:textInput>.*?<w:default w:val="on"\/><\/w:textInput>/u);
  assert.match(Buffer.from(artifacts['brief.xml']).toString(), /<w:checkBox>.*?<w:default w:val="true"\/><\/w:checkBox>/u);
  assert.match(Buffer.from(artifacts['brief.xml']).toString(), /uri="http:\/\/purl\.oclc\.org\/ooxml\/drawingml\/picture"/u);
  assert.ok(Buffer.from(artifacts['_rels/brief.xml.rels']).toString().includes(strictBase + '/hyperlink'));
  assert.ok(Buffer.from(artifacts['_rels/brief.xml.rels']).toString().includes('https://example.org/canal#service'));
  const reopened = (await call('document.open', { path:target })).id;
  const rendered = await preview(reopened);
  assert.equal(rendered.wordPackage.schemaFamily, 'strict');
  assert.ok(rendered.word.blocks.some(block => block.text === change));
  const inspected = await validate(reopened);
  assert.equal(inspected.invalidParts, 0, JSON.stringify(inspected));
  copyFileSync(target, join(output, 'docx-67-native-converted-strict.docx'));
}));

test('DOCX-E293 converts a Strict DOCX to Transitional and keeps hyperlinks, body and source intact', () => withDocument(strict, async (
  { call, id, preview, report, validate, write, path, root }) => {
  const original = readFileSync(path);
  const result = await report(id, 'transitional');
  assert.equal(result.ready, true, JSON.stringify(result));
  assert.equal(result.source, 'strict');
  assert.equal(result.changes.filter(item => item.relationships).length, 2);
  const target = join(root, 'docx-67-desktop-converted-transitional.docx');
  await write(id,target,'transitional',(await call('document.status', { id })).revision);
  assert.deepEqual(readFileSync(path), original);
  const converted = unzipSync(readFileSync(target));
  assert.match(Buffer.from(converted['brief.xml']).toString(), /w:conformance="transitional"/u);
  assert.ok(Buffer.from(converted['_rels/brief.xml.rels']).toString().includes(transitionalBase + '/hyperlink'));
  const reopened = (await call('document.open', { path:target })).id;
  const rendered = await preview(reopened);
  assert.equal(rendered.wordPackage.schemaFamily, 'transitional');
  assert.ok(rendered.word.blocks.some(block => block.text === 'Bay 67 Calibration Notice'));
  const inspected = await validate(reopened);
  assert.equal(inspected.invalidParts, 0, JSON.stringify(inspected));
  copyFileSync(target, join(output, 'docx-67-native-converted-transitional.docx'));
}));

test('DOCX-E293 reports an actual VML branch and refuses to silently remove it from a Strict output', () => withDocument(overlay, async (
  { call, id, report, validate, write, path, root }) => {
  const original = readFileSync(path);
  const existing = await validate(id);
  assert.equal(existing.invalidParts, 0, JSON.stringify(existing));
  const result = await report(id, 'strict');
  assert.equal(result.ready, false);
  assert.ok(result.issues.some(item => item.part === 'brief.xml' && item.reason === 'legacy-markup' && item.detail.includes('v:rect')));
  const target = join(root, 'docx-67-blocked-strict.docx');
  await assert.rejects(write(id,target,'strict',(await call('document.status', { id })).revision), /无法转换/u);
  assert.equal(existsSync(target), false);
  assert.deepEqual(readFileSync(path), original);
}));

test('DOCX-E293 converts an encrypted source only to another password-protected native copy', () => withDocument(strict, async (
  { call, id, preview, report, write, root }) => {
  const password = 'Fixture Bay 67 permit';
  const original = join(root, 'docx-67-native-protected.docx');
  await call('document.save', { id, path:original, password });
  const opened = (await call('document.open', { path:original, password })).id;
  const result = await report(opened,'transitional');
  assert.equal(result.ready,true,JSON.stringify(result));
  const encrypted = readFileSync(original);
  const target = join(root,'docx-67-native-protected-transitional.docx');
  await write(opened,target,'transitional',(await call('document.status',{ id:opened })).revision);
  const bytes = readFileSync(target);
  assert.equal(bytes.subarray(0,8).toString('hex'),'d0cf11e0a1b11ae1');
  assert.deepEqual(readFileSync(original),encrypted);
  await assert.rejects(call('document.open',{ path:target }), { code:'office-password-required' });
  const converted = (await call('document.open',{ path:target,password })).id;
  assert.equal((await preview(converted)).wordPackage.schemaFamily,'transitional');
}));

test('DOCX-E293 previews the protected signature part and never writes a silently unsigned copy', () => withDocument('docx-41-signed-ledger.docx', async (
  { call, id, report, write, path, root }) => {
  const original = readFileSync(path);
  const target = join(root,'docx-67-unchanged-signature.docx');
  const result = await report(id,'strict');
  assert.equal(result.ready,false);
  assert.ok(result.issues.some(item => item.reason === 'signature' && item.part.endsWith('.xml')));
  await assert.rejects(write(id,target,'strict',(await call('document.status',{ id })).revision), /无法转换/u);
  assert.equal(existsSync(target),false);
  assert.deepEqual(readFileSync(path),original);
}));
