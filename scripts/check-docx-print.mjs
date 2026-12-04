import assert from 'node:assert/strict';
import { mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { join, resolve } from 'node:path';
import { test } from 'node:test';
import { createDocxDocumentSession as open } from '../dist/tree/node_modules/@mokrew/growth.document.docx/dist/engine/docxRuntime/session.js';
import { wordPrintOptions } from '../dist/tree/node_modules/@mokrew/growth.desktop/dist/word-print.js';

const fixtures = resolve(process.argv[2] ?? '../../test_echo_code/test1', '__echoink_document_fixtures__', 'docx');
const output = process.argv[3] && resolve(process.argv[3]);
const file = 'docx-63-rivergate-print-dispatch.docx';
const input = readFileSync(join(fixtures, file));

test('native print settings use the system device id, copies, collation and duplex mode', () => {
  const devices = [{ name: 'Local_Test_Queue', displayName: 'Local virtual printer' }];
  const settings = { deviceName: devices[0].name, copies: 3, collate: false, duplex: 'longEdge', background: true };
  assert.deepEqual(wordPrintOptions(settings, devices), {
    deviceName: 'Local_Test_Queue', silent: true, copies: 3, collate: false, duplexMode: 'longEdge',
    printBackground: true, margins: { marginType: 'none' },
  });
  assert.equal(wordPrintOptions({ ...settings, deviceName: '' }, []).silent, false);
  assert.throws(() => wordPrintOptions({ ...settings, deviceName: devices[0].displayName }, devices), /no longer available/u);
  assert.throws(() => wordPrintOptions({ ...settings, copies: 1.25 }, devices), /valid Word print settings/u);
});

test('native printed paper fixture retains mixed source orientation, comments, revisions and the background asset after editing', () => {
  const session = open(file, input);
  const part = 'word/media/print-ledger.png';
  const image = session.readPart(part);
  assert.equal(Buffer.from(image.subarray(1, 4)).toString(), 'PNG');
  const native = session.ast().word;
  assert.equal(native.sections.length, 2);
  assert.ok(native.sections[0].pageLayout.width < native.sections[0].pageLayout.height);
  assert.ok(native.sections[1].pageLayout.width > native.sections[1].pageLayout.height);
  assert.equal(native.pageBackgroundImage.tile, true);
  assert.ok(native.comments.length && native.revisions.length);
  assert.ok(session.apply({ kind: 'word.insertParagraph', text: 'Checked by the print desk' }).changed);
  assert.equal(session.state().legacyFallbackCount, 0);
  const saved = session.serialize();
  const reopened = open(file, saved);
  assert.equal(reopened.ast().word.pageBackgroundImage.resourceId, native.pageBackgroundImage.resourceId);
  assert.deepEqual(reopened.readPart(part), image);
  assert.ok(reopened.ast().word.blocks.some(block => block.text === 'Checked by the print desk'));
  assert.ok(reopened.ast().word.revisions.length);
  if (output) {
    mkdirSync(output, { recursive: true });
    writeFileSync(join(output, file), saved);
  }
});
