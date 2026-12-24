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
import { readFileSync } from 'node:fs';
import { join } from 'node:path';
import { unzipSync } from 'fflate';
import { localDocxDriver } from './check-docx-visual-desktop.mjs';

export const t029Fixtures = ['docx-04-multilingual-formatting.docx', 'docx-14-embedded-font-and-paragraph-flow.docx'];
const sha = data => createHash('sha256').update(data).digest('hex');
const font = '.document-ribbon:not([hidden]) input[aria-label="字体"]';
const pane = '.word-font-combo-menu', query = pane + ' input[aria-label="筛选字体"]';
const families = p => p.runs.flatMap(run => run.text.split('').map(() => run.fontFamily));
const emphasis = p => p.runs.flatMap(run => run.text.split('').map(() =>
  [run.fontSize, run.color, !!run.bold, !!run.italic, run.underlineStyle ?? 'none']));

export async function checkDocxT029(context) {
  const { evaluate, mouseClick, passed, project, reopenSavedOffice, resize, saveDocument, shot, toggleMax, until } = context;
  const { scenario, observe, line, select, clickGlyph, record, roundtrip, status, word, typing, press, history } = localDocxDriver(context);
  const read = (selector, expression) => evaluate('document.querySelector(' + JSON.stringify(selector) + ')?.' + expression);
  const show = async () => {
    await mouseClick(font);
    await observe(pane + ' [data-word-font-ready]');
    await observe(query);
  };
  const hide = async text => {
    await press('Escape', 'Escape', 27);
    await until(() => evaluate('!document.querySelector(".word-font-combo-menu,.word-font-hover-preview") && ' +
      'getSelection().toString()===' + JSON.stringify(text)), 'Escape restores the paper selection');
  };
  await resize(1760, 980);
  for (const [i, name] of t029Fixtures.entries()) {
    if (i) await toggleMax(false);
    const code = i ? '14' : '04', file = join(project, name), bytes = readFileSync(file);
    await scenario(name);
    const original = await word(), baseline = await status();
    const declared = i ? 3 : 0, at = i ? 6 : 3, p = original.blocks[at], declaredFamily = original.blocks[declared].runs[0].fontFamily;
    const focus = line(original.blocks[declared].id.split(':').at(-1)), target = line(p.id.split(':').at(-1));
    const kind = i ? 'embedded' : 'eastAsia';
    let hint, preview;
    if (!i) {
      await clickGlyph(focus, 2);
      const east = original.blocks[declared].runs[0].eastAsiaFont;
      assert.notEqual(east, declaredFamily);
      await until(async() => (await read(font, 'value')) === east, 'Chinese title uses its East Asian family');
      hint = east;
      await shot('t029-04-east-asia');
    } else {
      for (const [block, source] of [[original.blocks[0], 'missing'], [original.blocks[declared], 'embedded']]) {
        const family = block.runs[0].fontFamily;
        await clickGlyph(line(block.id.split(':').at(-1)), 2);
        await observe(font + '[data-word-font-source="' + source + '"]');
        assert.equal(await read(font, 'value'), family);
        await show();
        hint = await read(pane + ' .word-font-source', 'textContent');
        preview = await read(pane + ' .word-font-combo-preview', 'style.fontFamily');
        assert.ok((await read(pane+' [aria-selected=true]','ariaLabel')).startsWith(family));
        assert.ok(hint.includes(family));
        assert.match(hint, source === 'embedded' ? /内嵌/ : /本机缺失.*→/);
        if (source === 'embedded') assert.match(preview, /mokrew Word Font/);
        else assert.ok(preview.includes(hint.split('→ ')[1]));
        await shot('t029-14-' + source);
        await hide('');
      }
    }
    const stop = i ? 12 : p.text.indexOf('Bold') + 4;
    const picked = await select(target, target, 1, stop, true);
    assert.equal(picked, p.text.slice(1, stop));
    await show();
    const chosen = 'Georgia';
    const installed = await evaluate('window.queryLocalFonts().then(items => items.some(item => item.family === "Georgia"))');
    assert.equal(installed, true, 'the input target must be installed on this machine');
    const unknown = 'Mokrew No Such Font ' + code;
    await typing(unknown);
    await observe('.word-font-custom:not([hidden])');
    const noMatch = await read(pane + ' .word-font-source', 'textContent');
    assert.ok(noMatch.includes(unknown));
    assert.match(noMatch, /无匹配.*本机缺失.*→/);
    await shot('t029-' + code + '-unavailable');
    await hide(picked);
    assert.equal((await status()).revision, baseline.revision);
    assert.deepEqual((await word()).blocks[at], p);
    if (!i) {
      await show();
      await typing(unknown);
      await mouseClick('.word-font-custom:not([hidden])');
      const missing = w => families(w.blocks[at])[1] === unknown;
      await until(async () => missing(await word()), 'retain an explicitly requested unavailable family');
      await observe(font + '[data-word-font-source=missing]');
      assert.equal(await read(font, 'value'), unknown);
      await roundtrip(w => !missing(w), missing);
      const mixed = await select(target, target, 0, stop, true);
      assert.equal(await read(font, 'value'), '混合');
      await show();
      assert.equal(await evaluate('document.querySelectorAll(".word-font-combo-menu [aria-selected=true]").length'), 0);
      await typing('Geor');
      await observe(pane + ' [role=option][aria-label="Georgia"][data-word-font-option-current]');
      await shot('t029-04-mixed-cancel');
      await hide(mixed);
      assert.ok(missing(await word()));
      assert.equal((await status()).cursor, baseline.cursor + 1);
      await history('撤销');
      await until(async () => (await status()).cursor === baseline.cursor, 'undo the missing-font probe');
      await observe('.document-ribbon:not([hidden]) button[aria-label="重做"]:enabled');
      await evaluate('new Promise(r=>requestAnimationFrame(()=>requestAnimationFrame(r)))');
      assert.equal(await select(target, target, 1, stop, true), picked);
      assert.equal(await read(font, 'value'), p.runs[0].fontFamily);
    }
    await show();
    const prefix = i ? 'gEoRgIa' : 'Geor';
    await typing(prefix);
    const typed = await read(query, 'value');
    assert.equal(typed.toLowerCase(), chosen.toLowerCase());
    if (!i) assert.deepEqual([await read(query, 'selectionStart'), await read(query, 'selectionEnd')], [prefix.length, chosen.length]);
    await observe(pane + ' [role=option][aria-label="Georgia"][data-word-font-option-current]');
    await shot('t029-' + code + '-completion');
    await press('Enter', 'Enter', 13);
    const state = w => families(w.blocks[at]);
    const initial = families(p), result = initial.map((v, j) => j >= 1 && j < stop ? chosen : v);
    const applied = w => state(w).join('|') === result.join('|');
    await until(async () => applied(await word()), 'Enter commits the canonical font to the previous selection');
    await until(() => evaluate('getSelection().toString() === ' + JSON.stringify(picked)), 'typed font preserves selection');
    assert.equal((await status()).cursor, baseline.cursor + 1);
    const edited = (await word()).blocks[at];
    assert.deepEqual(emphasis(edited), emphasis(p));
    await shot('t029-' + code + '-applied');
    await roundtrip(w => state(w).join('|') === initial.join('|'), applied);
    await saveDocument();
    await reopenSavedOffice(name, target);
    const saved = await word();
    assert.deepEqual(state(saved), result);
    assert.deepEqual(emphasis(saved.blocks[at]), emphasis(p));
    assert.equal(saved.blocks[declared].runs[0].fontFamily, declaredFamily);
    const old = unzipSync(bytes), current = unzipSync(readFileSync(file));
    const embeds = Object.keys(old).filter(key => key.startsWith('word/fonts/') || key.includes('fontTable'));
    for (const key of embeds) assert.deepEqual(current[key], old[key], key);
    await evaluate('document.querySelector(' + JSON.stringify(target) + ').scrollIntoView({block:"center"})');
    await shot('t029-' + code + '-reopened');
    record('t029-' + code, name, { original:sha(bytes), saved:sha(readFileSync(file)), picked, kind, declaredFamily, hint, preview,
      noMatch, prefix, typed, chosen, result, embeds });
  }
  passed('DOCX-T-029 input, completion, unavailable family, embedded and fallback distinction, undo/redo and reopen');
}
