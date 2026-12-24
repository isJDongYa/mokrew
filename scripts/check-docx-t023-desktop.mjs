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
import { readFileSync } from 'node:fs';
import { join } from 'node:path';
import { strFromU8, unzipSync } from 'fflate';
import { localDocxDriver } from './check-docx-visual-desktop.mjs';
import { installMemoryClipboard } from './docx-memory-clipboard.mjs';

export const t023Fixtures = ['docx-46-cedar-well-input-clipboard.docx'];

export async function checkDocxT023(context) {
  const { evaluate, mouseClick, resize, shot, passed, project, saveDocument, reopenSavedOffice, until } = context;
  const { clickGlyph, line, observe, press, record, roundtrip, scenario, select, status, word } = localDocxDriver(context);
  const clipboard = await installMemoryClipboard(context);
  const arrow = '.document-ribbon:not([hidden]) .word-paste-split button[aria-label="粘贴选项"]';
  const menu = '.overlay-layer [role=menu]';
  const item = label => menu + ' [role=menuitem][aria-label="' + label + '"]:enabled';
  const [name] = t023Fixtures;
  const rich = '带格式文本（HTML）', plain = '无格式文本';
  const data = {
    'text/plain':'北湾复核\r\n交接完成',
    'text/html':'<p><b style="color:#8b1266">北湾复核</b><span hidden>隐藏节点</span>' +
      '<object>隐藏对象</object><span aria-hidden="true">隐藏标签</span><span style="display:none">隐藏显示</span>' +
      '<i style="visibility:hidden">隐藏内容</i></p><p><i>交接完成</i></p>',
  };
  const open = async () => {
    assert.deepEqual(await clipboard.read(), data);
    await mouseClick(arrow);
    await observe(item('选择性粘贴'));
    await mouseClick(item('选择性粘贴'));
    await observe(item(rich));
    const formats = await evaluate(`[...document.querySelectorAll('${menu} [role=menuitem]')].map(b=>b.ariaLabel)`);
    assert.deepEqual(formats, [rich, '匹配目标格式', plain]);
    return formats;
  };
  const results = [];
  const locate = (doc, id) => doc.blocks.findIndex(b => b.id === 'word:para:' + id);
  const verify = (doc, row) => {
    const index = locate(doc, row.id);
    assert.ok(index >= 0);
    const pair = doc.blocks.slice(index, index + 2);
    assert.deepEqual(pair.map(p => p.text), row.expected);
    const first = pair[0].runs.find(r => r.text?.includes('北湾复核'));
    const last = pair[1].runs.find(r => r.text?.includes('交接完成'));
    assert.ok(first && last);
    assert.equal(Boolean(first.bold), row.format === rich);
    assert.equal(JSON.stringify(first).toLowerCase().includes('8b1266'), row.format === rich);
    assert.equal(Boolean(last.italic), row.format === rich);
    assert.ok(pair.every(p => p.runs.every(r => !r.image && !r.object && !r.drawing)));
    return pair;
  };
  try {
    await resize(1440, 980);
    await scenario(name);
    const initial = await word(), baseline = await status();
    await clipboard.write(data);
    for (const [format, id, start, end] of [[rich, '00004602', 6, 11], [plain, '00004610', 0, 5]]) {
      const p = line(id), source = await word();
      const block = source.blocks[locate(source, id)];
      const row = { format, id, expected:[block.text.slice(0, start) + '北湾复核', '交接完成' + block.text.slice(end)] };
      const before = await status();
      await clickGlyph(p, start + 1);
      row.selection = await select(p, p, start, end, true);
      assert.equal(row.selection, block.text.slice(start, end));
      row.formats = await open();
      await shot('t023-' + id + '-formats');
      await press('Escape', 'Escape', 27);
      await until(() => evaluate(`!document.querySelector('${menu}') && getSelection().toString()===${JSON.stringify(row.selection)}`),
        'cancel restores selection');
      row.direction = await evaluate('getSelection().direction');
      assert.equal(row.direction, 'backward');
      assert.equal((await status()).cursor, before.cursor);
      assert.deepEqual((await word()).blocks, source.blocks);
      assert.deepEqual(await clipboard.read(), data);
      await shot('t023-' + id + '-cancelled');
      await open();
      await mouseClick(item(format));
      await until(async () => (await status()).cursor === before.cursor + 1, 'one paste transaction');
      const changed = await word();
      assert.equal(changed.blocks.length, source.blocks.length + 1);
      const pair = verify(changed, row);
      row.runs = pair.map(b => b.runs.map(r => ({ text:r.text, bold:r.bold, italic:r.italic, color:r.color })));
      await shot('t023-' + id + '-applied');
      await roundtrip(w => { assert.deepEqual(w.blocks, source.blocks); return true },
        w => w.blocks.length === changed.blocks.length && w.blocks[locate(w, id)].text === row.expected[0]);
      verify(await word(), row);
      assert.deepEqual(await clipboard.read(), data);
      results.push(row);
    }
    assert.equal((await status()).cursor, baseline.cursor + 2);
    await saveDocument();
    const xml = strFromU8(unzipSync(readFileSync(join(project, name)))['word/document.xml']);
    assert.doesNotMatch(xml, /隐藏(?:节点|对象|标签|显示|内容)/u);
    for (const text of ['北湾复核', '交接完成']) assert.equal(xml.split(text).length, 3);
    await reopenSavedOffice(name, line('00004602'));
    const reopened = await word();
    assert.equal(reopened.blocks.length, initial.blocks.length + 2);
    for (const row of results) {
      const pair = verify(reopened, row);
      const selector = line(row.id);
      await evaluate(`document.querySelector('${selector}').scrollIntoView({block:'center'})`);
      await until(() => evaluate(`document.querySelector('${selector}').textContent.includes('北湾复核')`), 'reprised text');
      const tail = '.document-body p[data-paragraph="' + pair[1].id + '"]';
      assert.ok(await evaluate(`document.querySelector('${tail}').textContent.includes('交接完成')`));
      await shot('t023-' + row.id + '-reopened');
    }
    record('t023-special', name, { results, blockCount:reopened.blocks.length, before:initial.blocks.length });
    passed('DOCX-T-023');
  } finally { await clipboard.dispose() }
}
