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
import { strFromU8, unzipSync } from 'fflate';
import { localDocxDriver } from './check-docx-visual-desktop.mjs';

export const t166Fixtures = ['docx-01-operations-handbook.docx','docx-09-section-paper-settings.docx'];
const ribbon = '.document-ribbon:not([hidden])';
const dialog = 'dialog.word-settings[open][aria-label="页面设置"]';
const launcher = ribbon + ' .word-settings-launcher[aria-label="页面设置"]:enabled';
const paper = '.document-body .office-page[data-document-page]';
const hash = file => createHash('sha256').update(readFileSync(file)).digest('hex');
// The projected layout rounds to tenths of a point. The DOCX retains whole twips.
const twips = cm => Math.round(cm * 72 / 2.54 * 20);
const pt = cm => Math.round(twips(cm) / 2) / 10;
const text = w => w.blocks.map(b => b.text ?? b.type).join('');
const snapshot = w => ({
  mirror: !!w.settings.flags.mirrorMargins, top: !!w.settings.flags.gutterAtTop,
  sections: w.sections.map(s => [s.startBlockIndex, s.endBlockIndex, s.pageLayout]),
});
const near = (actual, expected) => assert.ok(Math.abs(actual-expected) < .1, actual + ' vs ' + expected);

function draft(root) {
  const d = document.querySelector(root);
  const input = key => d.querySelector('[name="' + key + '"]');
  const caption = key => input(key).selectedOptions[0].text;
  const preview = d.querySelector('.word-settings-preview');
  const samples = [...preview.querySelectorAll('.word-page-sample')].map(node => {
    const rect = node.getBoundingClientRect();
    return {x:rect.x, y:rect.y, width:rect.width, height:rect.height,
      padding:['Left','Right','Top'].map(s => parseFloat(node.style['padding' + s]))};
  });
  return {
    gutter: input('gutter').valueAsNumber, position: caption('gutterPosition'), locked: input('gutterPosition').disabled,
    mode: caption('binding'), direction: caption('orientation'), scope: caption('scope'),
    scopes: [...input('scope').options].map(o => o.text),
    sides: [input('left').ariaLabel,input('right').ariaLabel],
    dimensions: [input('pageWidth').valueAsNumber,input('pageHeight').valueAsNumber],
    sampleText: preview.textContent, samples, defaultsDisabled: !!d.querySelector('button[aria-label="默认"]:disabled'),
  };
}

function pages(root) {
  return [...document.querySelectorAll(root)].map(p => ({
    page: Number(p.dataset.documentPage), section: p.dataset.wordSection, side: p.dataset.gutterSide,
    width: parseFloat(p.style.inlineSize), height: parseFloat(p.style.minBlockSize),
    left: parseFloat(p.style.getPropertyValue('--page-left')), right: parseFloat(p.style.getPropertyValue('--page-right')),
    top: parseFloat(p.style.getPropertyValue('--page-top')),
  }));
}

export async function checkDocxT166(context) {
  const { resize, mouseClick, evaluate, ui, shot, until, project, mediaFixture, saveDocument, reopenSavedOffice, toggleMax, passed } = context;
  const { scenario, word, observe, clickGlyph, cursor, status, line, select, fill, submit, roundtrip, record } = localDocxDriver(context);
  const read = (fn, root) => evaluate('(' + fn.toString() + ')(' + JSON.stringify(root) + ')');
  const click = async selector => { await observe(selector); await mouseClick(selector) };
  const inspect = async () => {
    const d = await read(draft, dialog);
    assert.ok(d.defaultsDisabled);
    const mirror = d.mode === '对称页边距';
    assert.deepEqual(d.sides, mirror ? ['内侧（厘米）','外侧（厘米）'] : ['左（厘米）','右（厘米）']);
    assert.equal(d.locked, mirror);
    assert.equal(d.samples.length, mirror ? 2 : 1);
    if (mirror) {
      const [even,odd] = d.samples;
      assert.ok(even.x + even.width <= odd.x);
      near(even.y, odd.y);
      near(even.padding[0], odd.padding[1]);
      near(even.padding[1], odd.padding[0]);
      assert.match(d.sampleText, /偶.*奇/);
    }
    return d;
  };
  const open = async () => {
    await click(launcher);
    await observe(dialog);
    await evaluate('Promise.allSettled(' + ui(dialog) + '.getAnimations().map(a => a.finished))');
    return inspect();
  };
  const cancel = async () => {
    await click(dialog + ' button[aria-label="取消"]');
    await until(() => evaluate('!document.querySelector("dialog.word-settings")'), 'page settings cancelled');
  };
  const checkPages = async w => {
    const result = await read(pages, paper);
    assert.ok(result.length > 1);
    for (const p of result) {
      const layout = w.sections.find(s => s.id === p.section).pageLayout;
      const mirrored = !!w.settings.flags.mirrorMargins && p.page%2 === 0;
      const side = w.settings.flags.gutterAtTop ? 'top' : mirrored !== !!layout.rightToLeftGutter ? 'right' : 'left';
      const [left,right] = mirrored ? ['right','left'] : ['left','right'];
      assert.equal(p.side, side);
      near(p.width, layout.width * 4/3);
      near(p.height, layout.height * 4/3);
      near(p.left, (layout.margins[left] + (side === 'left' ? layout.gutter : 0)) * 4/3);
      near(p.right, (layout.margins[right] + (side === 'right' ? layout.gutter : 0)) * 4/3);
      if (side === 'top') near(p.top, (layout.margins.top + layout.gutter) * 4/3);
    }
    return result;
  };
  await resize(1760,1002);
  for (const [multiple,name] of t166Fixtures.entries()) {
    const id = 't166-' + name.slice(5,7);
    const source = join(mediaFixture,'__echoink_document_fixtures__','docx',name);
    const digest = hash(source);
    assert.equal(hash(join(project,name)), digest);
    await scenario(name);
    const original = await word();
    const anchor = line(multiple ? 'E000000C' : 'E0000004');
    const enter = async (target = anchor) => {
      await observe(ribbon);
      await clickGlyph(target, 2);
      await click(ribbon + ' [data-office-tab=layout]');
      await observe(launcher);
    };
    const stages = [];
    const apply = async (key, check) => {
      const before = snapshot(await word());
      const settings = await inspect();
      await shot(id + '-' + key + '-draft');
      await submit();
      const changed = await word();
      const after = snapshot(changed);
      check(after, before);
      assert.equal(text(changed), text(original));
      const equals = expected => w => JSON.stringify(snapshot(w)) === JSON.stringify(expected) && text(w) === text(original);
      await roundtrip(equals(before), equals(after));
      const rendered = await checkPages(await word());
      await shot(id + '-' + key);
      await saveDocument();
      const files = unzipSync(readFileSync(join(project,name)));
      const gutters = [...strFromU8(files['word/document.xml']).matchAll(/<w:pgMar\b[^>]*?\bw:gutter="(\d+)"/gu)].map(m => Number(m[1]));
      const expected = {top:[twips(.5)],mirror:[twips(.5)],one:[360,twips(.75),240],all:Array(3).fill(twips(.45)),
        after:[twips(.45),twips(.6),twips(.6),twips(.6)]};
      assert.deepEqual(gutters, expected[key]);
      await reopenSavedOffice(name, paper);
      const saved = await word();
      assert.deepEqual(snapshot(saved), after);
      assert.equal(text(saved), text(original));
      assert.deepEqual(await checkPages(saved), rendered);
      await shot(id + '-' + key + '-reopened');
      stages.push({key, before, settings, after, gutters, rendered});
      await click('button.document-mode[aria-label="编辑"]');
    };
    await enter();
    const initial = await open();
    assert.equal(initial.scope, multiple ? '本节' : '整篇文档');
    assert.deepEqual(initial.scopes, multiple ? ['本节','整篇文档','插入点之后'] : ['整篇文档','插入点之后']);
    assert.equal(initial.mode, multiple ? '对称页边距' : '普通');
    assert.equal(initial.position, multiple ? '右' : '左');
    assert.equal(initial.direction, multiple ? '横向' : '纵向');
    assert.equal(initial.gutter, multiple ? .85 : 0);
    await shot(id + '-initial');
    await cancel();
    const start = await status();
    const selected = await select(anchor, anchor, 0, 4, true);
    await observe(ribbon + ' .word-centimeters input:disabled');
    const range = await open();
    assert.deepEqual(range.scopes, initial.scopes.slice(0,-1));
    await fill('gutter', 1.5);
    await cancel();
    await until(() => evaluate('getSelection().direction==="backward" && getSelection().toString()===' + JSON.stringify(selected)),
      'cancel restores reverse selection');
    assert.equal((await status()).cursor, start.cursor);
    assert.deepEqual(snapshot(await word()), snapshot(original));
    await enter();
    await open();
    if (!multiple) {
      await fill('gutter', .5);
      await fill('gutterPosition', 'top');
      const top = await inspect();
      assert.ok(top.samples[0].padding[2] > initial.samples[0].padding[2]);
      await fill('binding', 'mirror');
      assert.equal((await inspect()).position, '左');
      await fill('binding', 'left');
      assert.deepEqual(await inspect(), top);
      await apply('top', after => {
        assert.ok(!after.mirror && after.top);
        assert.equal(after.sections[0][2].gutter, pt(.5));
      });
      await enter();
      assert.equal((await open()).position, '上');
      await fill('binding', 'mirror');
      await fill('left', 2.8);
      await fill('right', 1.9);
      await fill('orientation', 'landscape');
      const wide = await inspect();
      assert.deepEqual(wide.dimensions, [...initial.dimensions].reverse());
      assert.ok(wide.samples[1].width > wide.samples[1].height);
      await apply('mirror', after => {
        assert.ok(after.mirror && !after.top);
        const layout = after.sections[0][2];
        assert.deepEqual([layout.width,layout.height,layout.orientation], [792,612,'landscape']);
        assert.deepEqual([layout.margins.left,layout.margins.right,layout.gutter], [pt(2.8),pt(1.9),pt(.5)]);
      });
    } else {
      await fill('gutter', .75);
      await apply('one', (after,before) => {
        assert.deepEqual(after.sections[0], before.sections[0]);
        assert.deepEqual(after.sections[2], before.sections[2]);
        const middle = after.sections[1][2];
        assert.ok(middle.rightToLeftGutter && after.mirror);
        assert.deepEqual(middle, {...before.sections[1][2], gutter:pt(.75)});
      });
      await enter();
      await open();
      await fill('scope', 'all');
      // This width fits the active landscape section only. Reject the whole batch before changing any section.
      const previous = await word();
      const position = await status();
      await fill('gutter', 18);
      await click(dialog + ' button[type=submit]');
      const error = await evaluate(ui(dialog + ' [role=alert]') + '?.textContent');
      assert.match(error, /第 1 节.*装订线.*宽度/);
      assert.equal((await status()).cursor, position.cursor);
      assert.deepEqual(snapshot(await word()), snapshot(previous));
      await shot(id + '-too-wide');
      stages.push({key:'invalid', error, position:position.cursor});
      await fill('gutter', .45);
      await apply('all', (after,before) => {
        assert.equal(after.sections.length, 3);
        after.sections.forEach((s,i) => assert.deepEqual(s[2], {...before.sections[i][2],gutter:pt(.45)}));
      });
      const paragraph = line('E0000004');
      await enter(paragraph);
      await select(paragraph, paragraph, 2, 2);
      const caret = await cursor();
      assert.equal(caret.id, 'word:para:E0000004');
      assert.equal(caret.offset, 2);
      await open();
      await fill('scope', 'after');
      await fill('gutter', .6);
      assert.match((await inspect()).sampleText, /新分节.*2–4/);
      await apply('after', after => {
        assert.deepEqual(after.sections.map(s => s[2].gutter), [pt(.45),pt(.6),pt(.6),pt(.6)]);
        assert.equal(after.sections[1][2].sectionStart, 'continuous');
        assert.equal(after.sections[2][2].rightToLeftGutter, true);
      });
      const split = await word();
      const splitAt = split.sections[1].startBlockIndex;
      assert.deepEqual(split.blocks.slice(splitAt-1,splitAt+1).map(p => p.text),
        [original.blocks[4].text.slice(0,caret.offset),original.blocks[4].text.slice(caret.offset)]);
    }
    assert.equal(hash(source), digest);
    record(id, name, {name,digest,initial,range,selected,stages});
    await toggleMax(false);
  }
  passed('DOCX-T-166');
}
