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
import { setupWordRibbon } from './check-docx-top-desktop.mjs';
import { installMemoryClipboard } from './docx-memory-clipboard.mjs';

export const t036Fixtures = ['docx-18-named-style-inheritance.docx', 'docx-04-multilingual-formatting.docx'];

export async function checkDocxT036(context) {
  const { evaluate, mousePoint, passed, project, reopenSavedOffice, saveDocument, shot, toggleMax, until } = context;
  const clipboard = await installMemoryClipboard(context);
  const ribbon = '.document-ribbon:not([hidden])';
  const command = label => ribbon + ' button[aria-label="' + label + '"]:enabled';
  const tab = id => ribbon + ' [data-office-tab="' + id + '"]';
  const clear = command('清除文字格式');
  const p = id => '.document-body p[data-paragraph="' + id + '"]';
  const xml = (name, entry = 'word/document.xml') => strFromU8(unzipSync(readFileSync(join(project, name)))[entry]);
  const style = run => ({ text:run.text, bold:run.bold, italic:run.italic, size:run.fontSize, color:run.color,
    underline:run.underlineStyle, character:run.styleId, direct:run.directFormat, href:run.href });
  const shotRuns = async (selector, stage) => {
    const runs = await evaluate(`[...document.querySelectorAll('${selector} .word-run')].map(el => {
      const css = getComputedStyle(el);
      return { text:el.textContent, italic:css.fontStyle === 'italic', bold:Number(css.fontWeight)>=600,
        size:css.fontSize, color:css.color, underline:css.textDecorationLine.includes('underline') };
    })`);
    assert.ok(runs.length, stage);
    await shot('t036-' + stage);
    return runs;
  };
  try {
    const [named, mixed] = t036Fixtures;
    const driver = await setupWordRibbon(context, named);
    const { click, clickGlyph, observe, record, roundtrip, select, status, type, typing, word } = driver;
    const original = await word();
    const heading = original.blocks[3], note = original.blocks[4];
    const title = p(heading.id), noteLine = p(note.id);
    assert.equal(heading.styleId, 'Heading1');
    assert.equal(heading.text, 'Transfer readings');
    assert.equal(note.runs[1].styleId, 'ReadingEmphasis');
    const selected = async (selector, from, to, expected) => {
      await clickGlyph(selector, from + 1);
      assert.equal(await select(selector, selector, from, to, true), expected);
    };
    const edit = async (label, run, check) => {
      const source = await word(), before = await status();
      await run();
      await until(async () => (await status()).cursor === before.cursor + 1, label + ' single edit');
      const result = await word();
      check(result);
      await roundtrip(w => { assert.deepEqual(w.blocks, source.blocks, label + ' undo'); return true },
        w => { check(w); return true });
      return result;
    };
    const url = 'https://example.org/transfer-readings';
    const link = doc => {
      const b = doc.blocks[3];
      assert.equal(b.text, heading.text);
      assert.equal(b.styleId, heading.styleId);
      assert.equal(b.runs.filter(r => r.href).map(r => r.text).join(''), 'Transfer');
      assert.ok(b.runs.filter(r => r.href).every(r => r.href === url));
    };
    const dialog = 'dialog.word-link-dialog[open]';
    // Neither original has a heading link. Build the witness through the
    // editor in the isolated copy and verify its independent history entries.
    await selected(title, 0, 8, 'Transfer');
    await edit('link on heading', async () => {
      await click(tab('insert'));
      await click(command('链接'));
      await type(dialog + ' input[aria-label="网址"]', url);
      await click(dialog + ' button[type=submit]:enabled');
    }, link);
    await click(tab('home'));
    await selected(title, 0, heading.text.length, heading.text);
    await edit('direct italic', () => click(command('斜体')), w => {
      link(w);
      assert.ok(w.blocks[3].runs.every(r => r.italic && r.bold), 'inherited heading bold plus direct italic');
    });
    const verifyHeading = (w, partial) => {
      link(w);
      const chars = w.blocks[3].runs.flatMap(r => [...r.text].map(() => r));
      for (const [i, r] of chars.entries()) {
        assert.equal(Boolean(r.italic), partial && (i < 2 || i >= 6), 'italic range ' + i);
        assert.equal(Boolean(r.bold), true, 'heading style still inherited');
        assert.equal(r.fontSize, heading.runs[0].fontSize);
        assert.equal(r.href, i < 8 ? url : undefined);
      }
    };
    const steps = [];
    const verifyView = async (partial, stage) => {
      const current = await word();
      verifyHeading(current, partial);
      const screen = await shotRuns(title, stage);
      const flags = screen.flatMap(run => [...run.text].map(() => run.italic));
      assert.deepEqual(flags, [...heading.text].map((_, i) => partial && (i < 2 || i >= 6)));
      steps.push({ stage, runs:current.blocks[3].runs.map(style), screen, cursor:(await status()).cursor });
    };
    await selected(title, 2, 6, 'ansf');
    await mousePoint(clear);
    await shot('t036-linked-selection');
    await edit('part of hyperlink', () => click(clear), w => verifyHeading(w, true));
    await verifyView(true, 'linked-partial');
    await saveDocument();
    await reopenSavedOffice(named, title);
    await verifyView(true, 'linked-partial-reopened');
    await click('button.document-mode[aria-label="编辑"]');
    await click(tab('home'));
    await selected(title, 0, heading.text.length, heading.text);
    await edit('entire heading', () => click(clear), w => verifyHeading(w, false));
    await verifyView(false, 'whole-heading');
    const noteVerify = w => {
      const b = w.blocks[4], r = b.runs.find(run => run.text === 'reference reading');
      assert.equal(b.text, note.text);
      assert.equal(b.styleId, 'TransferNote');
      assert.equal(r?.styleId, 'ReadingEmphasis');
      assert.equal(r.italic, true);
      assert.equal(r.color, '#633C96');
      assert.ok(!r.bold && !r.highlight && r.fontSize !== 21);
      assert.equal(b.paragraphFormat.spaceAfter, note.paragraphFormat.spaceAfter);
      assert.deepEqual(b.runs.filter(run => run !== r), [note.runs[0], note.runs[2]]);
    };
    await selected(noteLine, 15, 32, 'reference reading');
    await edit('named character style', () => click(clear), noteVerify);
    await saveDocument();
    const archive = xml(named);
    assert.match(archive, /<w:hyperlink\b[^>]*>[\s\S]*?<\/w:hyperlink>/u);
    assert.ok(xml(named, 'word/_rels/document.xml.rels').includes(url));
    assert.match(archive, /<w:rStyle\b[^>]*w:val="ReadingEmphasis"/u);
    assert.match(archive, /<w:lang\b[^>]*w:val="en-GB"/u);
    await reopenSavedOffice(named, title);
    await verifyView(false, 'whole-reopened');
    const final = await word();
    noteVerify(final);
    const namedScreen = await shotRuns(noteLine, 'inherited-style');
    assert.ok(namedScreen.some(r => r.text === 'reference reading' && r.italic && !r.bold));
    record('t036-linked-heading', named, { url, steps, namedBefore:note.runs.map(style), namedAfter:final.blocks[4].runs.map(style), namedScreen });

    await toggleMax(false);
    await driver.scenario(mixed);
    const initial = await word(), baseline = await status();
    const block = initial.blocks[3], line = p(block.id);
    const offset = block.text.indexOf('Bold') + 1;
    assert.ok(offset > 0);
    await clickGlyph(line, offset);
    await click(clear);
    assert.equal((await status()).cursor, baseline.cursor, 'clearing at the caret changes only future typing');
    assert.deepEqual((await word()).blocks, initial.blocks);
    const verifyCaret = w => {
      const b = w.blocks[3];
      assert.equal(b.text, block.text.slice(0, offset) + '净' + block.text.slice(offset));
      const middle = b.runs.findIndex(r => r.text === '净');
      assert.ok(middle > 0 && !b.runs[middle].bold && b.runs[middle-1].bold && b.runs[middle+1].bold);
    };
    await edit('next typed character', () => typing('净'), verifyCaret);
    const caret = (await word()).blocks[3].runs.map(style);
    await shot('t036-caret');
    // Use the second occurrence so both independent edits can be inspected
    // after a single save, including the unformatted insertion at the caret.
    const index = initial.blocks.findIndex((b, i) => i > 3 && b.text === block.text);
    assert.ok(index > 3);
    const target = initial.blocks[index], mixedLine = p(target.id);
    await selected(mixedLine, 0, target.text.length, target.text);
    await shot('t036-mixed-selection');
    const mixedVerify = w => {
      const b = w.blocks[index];
      assert.equal(b.text, target.text);
      assert.equal(b.styleId, target.styleId);
      assert.ok(b.runs.every(r => !r.bold && !r.italic && !r.underlineStyle));
      assert.deepEqual(w.blocks[4], initial.blocks[4]);
      verifyCaret(w);
    };
    await observe(clear);
    await edit('mixed paragraph', () => click(clear), mixedVerify);
    await saveDocument();
    await reopenSavedOffice(mixed, line);
    const result = await word();
    mixedVerify(result);
    const caretScreen = await shotRuns(line, 'caret-reopened');
    assert.ok(caretScreen.some(r => r.text === '净' && !r.bold));
    await evaluate(`document.querySelector('${mixedLine}').scrollIntoView({block:'center'})`);
    const screen = await shotRuns(mixedLine, 'mixed-reopened');
    assert.ok(screen.every(r => !r.bold && !r.italic && !r.underline));
    assert.deepEqual(await clipboard.read(), {});
    record('t036-mixed', mixed, { before:target.runs.map(style), caret, caretScreen, after:result.blocks[index].runs.map(style), screen });
    passed('DOCX-T-036');
  } finally { await clipboard.dispose() }
}
