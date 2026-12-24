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
import { setTimeout as delay } from 'node:timers/promises';
import { strFromU8, unzipSync } from 'fflate';
import { setupWordRibbon } from './check-docx-top-desktop.mjs';
import { installMemoryClipboard } from './docx-memory-clipboard.mjs';

export const t156Fixtures = ['docx-01-operations-handbook.docx', 'docx-02-mixed-sections.docx'];
const cm = pt => Number((pt * 2.54 / 72).toFixed(2));
const twips = value => Math.round(value * 72 * 20 / 2.54);

export async function checkDocxT156(context) {
  const { call, evaluate, mouseClick, passed, project, reopenSavedOffice, saveDocument, shot, toggleMax, until } = context;
  const clipboard = await installMemoryClipboard(context);
  const layout = '.document-ribbon:not([hidden]) [data-office-tab="layout"]';
  const field = side => '.document-ribbon:not([hidden]) .word-centimeters input[aria-label="' + side + '（厘米）"]';
  const top = field('上');
  const withLabel = selector => JSON.stringify(selector);
  try {
    for (const [index, name] of t156Fixtures.entries()) {
      if (index) await toggleMax(false);
      const { click, clickGlyph, idle, observe, press, read, record, roundtrip, select, status, word } = await setupWordRibbon(context, name);
      const source = await word();
      assert.equal(source.sections.length, index ? 3 : 1);
      const block = index ? source.blocks.find(b => b.text === '横向设备台账') : source.blocks[0];
      const p = '.document-body p[data-paragraph="' + block.id + '"]';
      const layoutOf = w => w.sections[index].pageLayout;
      const start = layoutOf(source);
      const margin = w => cm(layoutOf(w).margins.top);
      const prefix = index ? 't156-section' : 't156-top';
      const steps = [];
      const geometry = () => evaluate(`(() => {
        const text = document.querySelector(${withLabel(p)});
        const page = text?.closest('.office-page');
        if (!page) return;
        const sheet = page.getBoundingClientRect();
        const scale = sheet.width / page.offsetWidth;
        const at = element => (element.getBoundingClientRect().top - sheet.top) / scale;
        const header = page.querySelector('header.word-page-story');
        return { page:page.dataset.documentPage, padding:parseFloat(getComputedStyle(page).paddingTop),
          textTop:at(text), headerTop:header && at(header), headerText:header?.textContent, scale };
      })()`);
      const near = (actual, expected, label) => assert.ok(Math.abs(actual-expected) <= .65, label + ' ' + actual + ' vs ' + expected);
      assert.equal(margin(source), 1.98);
      // The layout projection rounds points to one decimal. Check the exact
      // authored twips directly in the saved document below.
      assert.ok(Math.abs(start.headerDistance * 20 - 533) <= 1);
      await clickGlyph(p, 2);
      await click(layout);
      const selected = await select(p, p, 0, 4, true);
      assert.equal(selected, block.text.slice(0, 4));
      await observe(top + ':disabled');
      await shot(prefix + '-selection');
      await clickGlyph(p, 2);
      await observe(top + ':enabled');
      await idle();
      assert.equal(await read(top, 'valueAsNumber'), 1.98);
      const initial = await geometry();
      if (index) {
        assert.match(initial.headerText, /SECTION B/u);
        near(initial.headerTop, start.headerDistance * 96 / 72, 'authored header distance');
      }
      await shot(prefix + '-initial');
      const verify = async (stage, expected) => {
        await clickGlyph(p, 2);
        await until(() => read(top, 'valueAsNumber===' + expected), 'top control reads ' + expected);
        await idle();
        const doc = await word(), current = layoutOf(doc);
        assert.equal(margin(doc), expected);
        assert.equal(current.headerDistance, start.headerDistance);
        assert.equal(current.footerDistance, start.footerDistance);
        assert.deepEqual(doc.blocks, source.blocks, 'layout change preserves body, links, pictures and formatting');
        for (const [i, section] of doc.sections.entries()) {
          const ref = source.sections[i].pageLayout;
          assert.deepEqual(section.pageLayout, i === index ? { ...ref, margins:{ ...ref.margins, top:current.margins.top } } : ref);
        }
        const page = await geometry();
        const delta = (current.margins.top - start.margins.top) * 96 / 72;
        near(page.padding, initial.padding + delta, 'page body boundary');
        near(page.textTop, initial.textTop + delta, 'first body paragraph');
        if (index) {
          assert.equal(page.headerText, initial.headerText);
          near(page.headerTop, initial.headerTop, 'header remains in place');
          near(page.textTop-page.headerTop, initial.textTop-initial.headerTop+delta, 'header to body gap');
        }
        steps.push({ stage, cm:expected, pt:current.margins.top, headerDistance:current.headerDistance, page,
          cursor:(await status()).cursor });
      };
      const set = async (value, enter) => {
        await click(top);
        await evaluate('document.querySelector(' + withLabel(top) + ').select()');
        await call('Input.insertText', { text:value });
        if (enter) await press('Enter', 'Enter', 13);
        else await mouseClick(field('下'));
      };
      const spin = async (up, held = false) => {
        const at = await evaluate(`(() => {
          const control = document.querySelector(${withLabel(top)});
          const bounds = control.getBoundingClientRect();
          const events = window.t156Steps = [];
          for (const type of ['pointerdown','input','change','pointerup']) control.addEventListener(type, event => {
            events.push({ type, trusted:event.isTrusted, value:control.valueAsNumber, time:Math.round(performance.now()) });
          });
          return { x:bounds.right - 10, y:bounds.top + bounds.height * ${up ? .29 : .71} };
        })()`);
        await call('Input.dispatchMouseEvent', { type:'mouseMoved', ...at });
        await call('Input.dispatchMouseEvent', { type:'mousePressed', ...at, button:'left', buttons:1, clickCount:1 });
        try {
          if (held) await delay(860);
        } finally {
          await call('Input.dispatchMouseEvent', { type:'mouseReleased', ...at, button:'left', buttons:0, clickCount:1 });
        }
        const events = await evaluate('window.t156Steps');
        const pressed = events.filter(e => e.type === 'input' && e.trusted);
        assert.ok(pressed.length >= (held ? 2 : 1), JSON.stringify(events));
        if (!held) assert.equal(pressed.length, 1);
        let value = events[0].value;
        for (const action of pressed) {
          value = Number((value + (up ? .1 : -.1)).toFixed(2));
          assert.equal(action.value, value, JSON.stringify(events));
        }
        return { value, events, at };
      };
      const apply = async (stage, expected, run) => {
        const prior = margin(await word()), cursor = (await status()).cursor;
        const detail = await run();
        const target = expected ?? detail.value;
        if (detail?.events) assert.equal(detail.value, target);
        await until(async () => margin(await word()) === target, stage + ' top margin ' + target);
        assert.equal((await status()).cursor, cursor + 1, stage + ' creates a single history item');
        await roundtrip(w => margin(w) === prior, w => margin(w) === target);
        await verify(stage, target);
        if (detail?.events) Object.assign(steps.at(-1), detail);
        await shot(prefix + '-' + stage);
      };
      await apply('enter', 2.10, () => set('2.10', true));
      await apply('spin-up', 2.20, () => spin(true));
      if (!index) {
        await apply('keyboard-up', 2.30, async () => {
          await click(top);
          await press('ArrowUp', 'ArrowUp', 38);
        });
        await apply('spin-down', 2.20, () => spin(false));
        await apply('hold', undefined, () => spin(true, true));
        await apply('blur', 2.20, () => set('2.20', false));
        const cursor = (await status()).cursor;
        await set('-0.10', true);
        await idle();
        const warning = await evaluate('document.querySelector("#notice").textContent');
        assert.match(warning, /上（厘米）不能为负数，已恢复为 2\.2 厘米/u);
        assert.equal(await read(top, 'valueAsNumber'), 2.20);
        await shot(prefix + '-invalid');
        assert.equal((await status()).cursor, cursor);
        await verify('negative-rolled-back', 2.20);
        steps.at(-1).warning = warning;
      }
      await saveDocument();
      const xml = strFromU8(unzipSync(readFileSync(join(project, name)))['word/document.xml']);
      const margins = [...xml.matchAll(/<w:pgMar\b[^>]*>/gu)].map(m => m[0]);
      assert.equal(margins.length, source.sections.length);
      for (const [i, margin] of margins.entries()) {
        assert.ok(margin.includes('w:top="' + (i === index ? twips(2.20) : 1123) + '"'), margin);
        assert.match(margin, /w:header="533"/u);
      }
      await reopenSavedOffice(name, p);
      await click('button.document-mode[aria-label="编辑"]');
      await click(layout);
      await verify('reopened', 2.20);
      await shot(prefix + '-reopened');
      if (index) {
        await clickGlyph('.document-body p[data-paragraph="' + source.blocks[0].id + '"]', 1);
        await until(() => read(top, 'valueAsNumber===1.98'), 'return to unmodified section A');
      }
      record(prefix, name, { initial, section:index, blockCount:source.blocks.length, steps, margins });
    }
    assert.deepEqual(await clipboard.read(), {});
    passed('DOCX-T-156');
  } finally { await clipboard.dispose() }
}
