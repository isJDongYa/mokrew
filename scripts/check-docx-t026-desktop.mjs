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
import { createHash } from 'node:crypto';
import { constants, copyFileSync, readFileSync } from 'node:fs';
import { join } from 'node:path';
import { localDocxDriver } from './check-docx-visual-desktop.mjs';
import { installMemoryClipboard } from './docx-memory-clipboard.mjs';
import { assertTestCopy, copyMixedParagraphs, paragraphView, styleByChar } from './check-docx-t021-desktop.mjs';

export const t026Fixtures = ['docx-04-multilingual-formatting.docx'];
const ribbon = '.document-ribbon:not([hidden])';
const action = name => ribbon + ' button[aria-label="' + name + '"]';
const hash = file => createHash('sha256').update(readFileSync(file)).digest('hex');

export async function checkDocxT026(context) {
  const { call, evaluate, mouseClick, passed, project, reopenSavedOffice, resize, saveDocument, shot, toggleMax, until } = context;
  const driver = localDocxDriver(context);
  const { scenario, observe, line, select, record, roundtrip, status, word } = driver;
  const name = t026Fixtures[0], receiver = 'docx-04-t026-receiver.docx';
  const copy = assertTestCopy(project, name), target = join(project, receiver);
  copyFileSync(join(project, name), target, constants.COPYFILE_EXCL);
  assert.equal(hash(target), copy.hash);
  const clipboard = await installMemoryClipboard(context);
  const click = async selector => { await observe(selector); await mouseClick(selector) };
  const href = 'https://example.invalid/t026';
  try {
    await resize(1760, 980);
    await scenario(name);
    const first = line('E0000003');
    const initial = await word(), start = initial.blocks[3].text.indexOf('Bold');
    assert.ok(start > 0);
    assert.equal(await select(first, first, start, start + 4), 'Bold');
    await click(ribbon + ' [data-office-tab=insert]');
    await click(action('链接') + ':enabled');
    const form = 'dialog.word-link-dialog[open]';
    await click(form + ' input[aria-label="网址"]');
    await call('Input.insertText', { text:href });
    await click(form + ' button[type=submit]:enabled');
    const linked = w => w.blocks[3].runs.filter(r => r.href === href).map(r => r.text).join('') === 'Bold';
    await until(async () => linked(await word()), 'prepare a real hyperlink on the disposable source');
    await roundtrip(w => !linked(w), linked);
    await saveDocument();
    await reopenSavedOffice(name, first);
    assert.ok(linked(await word()));
    await click('button.document-mode[aria-label="编辑"]');
    await observe(ribbon);
    const preparedHash = copy.check();
    const copied = await copyMixedParagraphs(context, driver, clipboard, 't026', href);
    assert.equal(copy.check(), preparedHash);
    assert.equal((await status()).dirty, false);
    record('t026-source', name, { preparedHash, ...copied });

    await toggleMax(false);
    await scenario(receiver);
    await click(ribbon + ' [data-office-tab=home]');
    const fresh = await word(), baseline = await status();
    assert.equal(fresh.blocks.some(block => block.runs?.some(run => run.href === href)), false);
    const { left, right } = copied;
    const destination = line('E0000001'), plainDestination = line('E0000002');
    const shape = w => w.blocks.slice(1, 5).map(paragraphView);
    const same = (a, b) => JSON.stringify(shape(a)) === JSON.stringify(shape(b));
    const a = fresh.blocks[1], b = fresh.blocks[2];
    assert.equal(await select(destination, destination, 2, 6), '混排文字');
    await click(action('粘贴') + ':enabled');
    await until(async () => (await status()).cursor === baseline.cursor + 1, 'single rich paste on receiver');
    const rich = await word(), richPair = rich.blocks.slice(1, 3);
    assert.deepEqual(richPair.map(p => p.text), [a.text.slice(0, 2) + left, right + a.text.slice(6)]);
    assert.equal(richPair[0].runs.filter(r => r.href === href).map(r => r.text).join(''), 'Bold');
    assert.deepEqual(styleByChar(richPair[0]).slice(2), copied.leftStyles);
    assert.deepEqual(styleByChar(richPair[1]).slice(0, right.length), copied.rightStyles);
    const link = destination + ' a[data-word-direct-link="' + href + '"]';
    await observe(link);
    await shot('t026-rich');
    await roundtrip(w => same(w, fresh), w => same(w, rich));
    assert.deepEqual(await clipboard.read(), copied.data);

    await select(plainDestination, plainDestination, 2, 4);
    await click(action('粘贴选项') + ':enabled');
    await click('[role=menuitem][aria-label="仅保留文本"]:enabled');
    await until(async () => (await status()).cursor === baseline.cursor + 2, 'single plain paste on receiver');
    const plain = await word(), plainPair = plain.blocks.slice(3, 5);
    assert.deepEqual(plainPair.map(p => p.text), [b.text.slice(0, 2) + left, right + b.text.slice(4)]);
    for (const p of plainPair) {
      assert.equal(p.runs.some(r => r.href || r.color === '#17685F'), false);
      assert.deepEqual(styleByChar(p), p.text.split('').map(() => styleByChar(b)[0]));
    }
    assert.deepEqual(plain.blocks.slice(1, 3).map(paragraphView), richPair.map(paragraphView));
    await shot('t026-plain');
    await roundtrip(w => same(w, rich), w => same(w, plain));
    assert.deepEqual(await clipboard.read(), copied.data);
    assert.equal(hash(target), copy.hash);
    await saveDocument();
    await reopenSavedOffice(receiver, destination);
    const saved = await word();
    assert.deepEqual(shape(saved), shape(plain));
    assert.notEqual(hash(target), copy.hash);
    assert.equal(copy.check(), preparedHash);
    await evaluate('document.querySelector(' + JSON.stringify(plainDestination) + ').scrollIntoView({block:"center"})');
    await shot('t026-reopened');
    record('t026-destination', receiver, { source: name, original: copy.hash, saved:hash(target), href, richAndPlain:shape(saved) });
    passed('DOCX-T-026 copy linked, colored paragraphs without revision changes, rich and plain paste on a second 04 copy, undo/redo and reopen');
  } finally { await clipboard.dispose() }
}
