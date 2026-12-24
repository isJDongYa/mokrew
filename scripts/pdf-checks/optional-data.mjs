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
import { execFileSync } from 'node:child_process';
import { readFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import test from 'node:test';
import { out, parse, read, sample, save, setup, sha, verifier } from './support/runtime.mjs';

test('Passive form controls do not acquire calculation or action properties', () => {
  const file = 'arch07-input-ba7b2d2b1be5.pdf', bytes = sample(file);
  const fields = read(parse(bytes), { scope: 'fields', limit: 10 }).items;
  assert.deepEqual(fields.map(field => field.name), ['Amount', 'Approved']);
  for (const field of fields) {
    assert.equal(field.calculation, undefined);
    assert.equal(field.additionalActions, undefined);
  }
  save('passive', { file, sha: sha(bytes), fields });
});

function inspect(path) {
  const code = [
    'import pikepdf,sys,hashlib,json',
    'p=pikepdf.open(sys.argv[1],attempt_recovery=False)',
    'assert not p.check_pdf_syntax()',
    'files={name:hashlib.sha256(item.get_file().read_bytes()).hexdigest() for name,item in p.attachments.items()}',
    'notes=[[str(a.Subtype),str(a.get("/Contents",""))] for page in p.pages for a in page.get("/Annots",[])]',
    'print(json.dumps(dict(files=files,notes=notes,info={str(k):str(v) for k,v in p.docinfo.items()})))',
  ].join('\n');
  return JSON.parse(execFileSync(verifier, ['-c', code, path], { encoding: 'utf8', timeout: 10000 }));
}

test('Clean copies remove the selected author, attachment or discussion without changing the open source', () =>
  setup(async ({ open, send }) => {
    const file = 'pdf-04-annotations-and-attachment.pdf';
    const { id, path } = await open(file);
    const preview = async (view, options = {}) => (await send('document.preview', { id, view, ...options })).content;
    const inventory = await preview('clean-copy-options');
    assert.equal(inventory.attachments.length, 1);
    assert.ok(inventory.metadataKeys.length > 1 && inventory.metadataKeys.includes('Author'));
    assert.equal(inventory.scopes.discussion, 2);
    const original = inspect(path);
    assert.deepEqual(Object.keys(original.files), ['fixture-reading.csv']);
    assert.deepEqual(original.notes.map(row => row[0]), ['/Highlight', '/Text']);
    assert.ok(original.info['/Author']);
    const attachment = ['embeddedFiles', 'attachmentReferences'];
    const all = ['metadata', ...attachment, 'discussion'];
    const outputs = [];
    for (const [label, options, removed] of [
      ['keep', {}, []],
      ['author', { metadataKeys: ['Author'] }, ['metadata']],
      ['attachment', { attachmentIds: [inventory.attachments[0].id] }, attachment],
      ['notes', { scopes: ['discussion'] }, ['discussion']],
    ]) {
      const { base64, coverage } = await preview('clean-copy', options);
      assert.equal(coverage.verified, true);
      assert.deepEqual(coverage.handled, ['history', ...removed]);
      assert.deepEqual(coverage.retained, all.filter(key => key === 'metadata' || !removed.includes(key)));
      assert.equal(coverage.remainingAttachments, Number(label !== 'attachment'));
      assert.equal(coverage.remaining.discussion, label === 'notes' ? 0 : 2);
      const output = join(out, label + '.pdf');
      writeFileSync(output, Buffer.from(base64, 'base64'), { flag: 'wx' });
      const bytes = readFileSync(output);
      assert.equal(parse(bytes).model.xref.revisions.length, 1);
      const expected = structuredClone(original);
      if (label === 'author') delete expected.info['/Author'];
      if (label === 'notes') expected.notes = [];
      if (label === 'attachment') expected.files = {};
      const witness = inspect(output);
      assert.deepEqual(witness, expected);
      outputs.push({ label, options, sha: sha(bytes), coverage, witness });
    }
    assert.deepEqual(readFileSync(path), sample(file));
    assert.deepEqual(await preview('clean-copy-options'), inventory);
    save('selection', { file, sha: sha(sample(file)), inventory, outputs });
  }));

test('Reading order includes the confirmed OCR layer exactly once on page two', async () => {
  const input = process.env.MOKREW_PDF_OCR_LAYER;
  const path = input || join(out, 'confirmed.pdf');
  if (!input) await setup(async ({ open, send, tool }) => {
    const source = await open('pdf-24-editable-scan-register.pdf');
    const { id } = source;
    const { content } = await send('document.preview', {
      id, view: 'ocr', page: 2, languages: ['zh-Hans'], region: [130, 40, 182, 166],
    });
    assert.deepEqual(content.runs.map(line => line.text), ['箱号归零']);
    const { revision } = await send('document.status', { id });
    await tool('document_edit', { id, revision, edit: { operation: 'writeOcrTextLayer', pages: [content] } });
    await send('document.save', { id });
    writeFileSync(path, readFileSync(source.path), { flag: 'wx' });
  });
  const bytes = readFileSync(path);
  const text = read(parse(bytes), { scope: 'text', page: 2, lastPage: 2, order: 'reading' });
  assert.deepEqual(text.items.map(line => line.text), ['箱号归零']);
  save('reading-order', { sha: sha(bytes), text });
});
