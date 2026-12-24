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

export const t155Fixtures = ['docx-01-operations-handbook.docx', 'docx-09-section-paper-settings.docx'];
const sides = ['top', 'bottom', 'left', 'right'];
const presets = [['普通', 2.54, 3.18], ['窄', 1.27, 1.27], ['适中', 2.54, 1.91], ['宽', 2.54, 5.08]];
const cm = pt => Number((pt * 2.54 / 72).toFixed(2));
const point = cm => Math.round(cm * 72 / 2.54 * 20) / 20;
const near = (a, b, description, tolerance = 1) => assert.ok(Math.abs(a-b) < tolerance, description + ' ' + a + ' vs ' + b);

export async function checkDocxT155(context) {
  const { evaluate, passed, project, reopenSavedOffice, saveDocument, shot, toggleMax, until } = context;
  const clipboard = await installMemoryClipboard(context);
  const ribbon = '.document-ribbon:not([hidden])';
  const tab = id => ribbon + ' [data-office-tab="' + id + '"]';
  const action = label => ribbon + ' button[aria-label="' + label + '"]';
  const opener = action('页边距预设');
  const form = 'dialog.word-settings[aria-label="页面设置"][open]';
  const menu = '.overlay-layer [role=menu]';
  const custom = menu + ' [role=menuitem][aria-label="自定义页边距"]';
  try {
    for (const [section, name] of t155Fixtures.entries()) {
      if (section) await toggleMax(false);
      const { click, clickGlyph, exit, fill, idle, observe, read, record, roundtrip, select, status, submit, word } =
        await setupWordRibbon(context, name);
      const original = await word();
      const active = section ? original.blocks.find(b => b.text === '横向设备台账') : original.blocks[0];
      const p = '.document-body p[data-paragraph="' + active.id + '"]';
      const layout = w => w.sections[section].pageLayout;
      const start = layout(original);
      const mirrored = !!original.settings.flags.mirrorMargins;
      assert.equal(mirrored, !!section);
      const gutter = start.gutter ?? 0;
      const gutterSide = even => even !== (start.rightToLeftGutter === true) ? 3 : 2;
      const prefix = section ? 't155-09' : 't155-01';
      const values = w => sides.map(s => cm(layout(w).margins[s]));
      const match = expected => w => values(w).every((v,i) => v === expected[i]);
      const checks = [];
      const enter = async () => {
        await clickGlyph(p, 1);
        await click(tab('view'));
        if (await read(action('标尺'), 'ariaPressed') !== 'true') await click(action('标尺'));
        await click(tab('layout'));
        await observe(opener + ':enabled');
        await observe('.word-ruler-y:not([hidden]) [data-word-ruler-margin="top"]:not([hidden])');
      };
      const open = async () => {
        await click(opener);
        await observe(custom);
      };
      const showSettings = async () => {
        await click(custom);
        await observe(form);
        assert.equal(await read(form + ' [role=tab][aria-selected=true]', 'textContent'), '页边距');
      };
      const figures = selector => evaluate(`[...document.querySelectorAll(${JSON.stringify(selector)})].map(el=>{
        const s = getComputedStyle(el);
        const rect = el.getBoundingClientRect();
        return { width:parseFloat(s.width), height:parseFloat(s.height),
          visible:rect.height>0 && rect.width>0 && rect.right<=innerWidth+1 && rect.bottom<=innerHeight+1,
          insets:[s.paddingTop,s.paddingBottom,s.paddingLeft,s.paddingRight].map(parseFloat) };
      })`);
      const verifyPictures = (pictures, margins, label) => {
        assert.equal(pictures.length, mirrored ? 2 : 1, label);
        const [top, bottom, left, right] = margins.map(point);
        for (const [i, paper] of pictures.entries()) {
          assert.ok(paper.visible);
          near(paper.width/paper.height, start.width/start.height, label + ' aspect ratio', .015);
          const scale = paper.width / start.width;
          const even = mirrored && i === 0;
          const expected = even ? [top,bottom,right,left] : [top,bottom,left,right];
          expected[gutterSide(even)] += gutter;
          expected.forEach((v,k) => near(paper.insets[k], v*scale, label + ' ' + sides[k], .18));
        }
      };
      const checkMenu = async current => {
        await open();
        const labels = await evaluate(`[...document.querySelectorAll('${menu} [role=menuitemradio]')].map(b=>{
          const text = [...b.childNodes].find(n => n.nodeType === Node.TEXT_NODE && n.textContent.trim());
          const range = document.createRange();
          range.selectNodeContents(text);
          return [b.ariaLabel,b.ariaChecked,range.getClientRects().length,getComputedStyle(b).backgroundColor];
        })`);
        assert.equal(labels.length, presets.length);
        const entries = [];
        for (const [i, [label, y, x]] of presets.entries()) {
          const [caption, checked, lines, background] = labels[i];
          assert.ok(caption.startsWith(label + ' ') && caption.includes(String(y)) && caption.includes(String(x)), caption);
          assert.ok(caption.includes('上下') && caption.includes(mirrored ? '内外' : '左右') && caption.includes('厘米'));
          assert.equal(lines, 1, caption);
          assert.equal(checked === 'true', current === label);
          if (checked === 'true') assert.notEqual(background, 'rgba(0, 0, 0, 0)');
          const pictures = await figures(menu + ' [role=menuitemradio][aria-label^="' + label + ' "] .word-margin-preset > span');
          verifyPictures(pictures, [y,y,x,x], label);
          entries.push({ caption, checked, pictures, lines, background });
        }
        return entries;
      };
      const checkGeometry = async (stage, expected) => {
        await idle();
        const doc = await word();
        assert.deepEqual(values(doc), expected);
        assert.deepEqual(doc.blocks, original.blocks);
        assert.equal(doc.sections.length, original.sections.length);
        for (const [i, part] of doc.sections.entries()) {
          const prior = original.sections[i].pageLayout;
          assert.deepEqual(part.pageLayout, i === section ? { ...prior, margins:layout(doc).margins } : prior);
        }
        const state = await evaluate(`(() => {
          const paragraph = document.querySelector(${JSON.stringify(p)});
          const page = paragraph.closest('.office-page');
          const pageCss = getComputedStyle(page), b = page.getBoundingClientRect();
          const scale = b.width / parseFloat(pageCss.width);
          const band = paragraph.closest('.word-section-flow');
          const columns = [...band?.querySelectorAll(':scope > .word-column') ?? []].map(node=>{
            const box = node.getBoundingClientRect();
            return { left:(box.left-b.left)/scale, right:(box.right-b.left)/scale, width:box.width/scale };
          });
          const handles = [band?.querySelector('.word-section-column-divider'),
            document.querySelector('.word-ruler-x:not([hidden]) .word-section-ruler-divider')].filter(Boolean).map(node=>{
              const box = node.getBoundingClientRect();
              return { name:node.ariaLabel, text:node.textContent, center:(box.x+box.width/2-b.x)/scale, visible:box.width>0 && box.height>0 };
            });
          const edge = (tag, side) => {
            const story = page.querySelector(tag + '.word-page-story:not([data-empty])');
            return !story ? 0 : Math.ceil(parseFloat(story.style[side]) + story.getBoundingClientRect().height / scale);
          };
          const ruler = ['top','bottom','left','right'].map((side,i)=>{
            const handle = document.querySelector('.word-ruler:not([hidden]) [data-word-ruler-margin="'+side+'"]:not([hidden])');
            const pixel = parseFloat(handle.style[i<2?'top':'left']);
            const distance = i===1 ? b.height-pixel : i===3 ? b.width-pixel : pixel;
            return { pt:Number(handle.getAttribute('aria-valuenow')), offset:distance/scale };
          });
          return { page:Number(page.dataset.documentPage), ruler, columns, handles, bounds:[b.width/scale,b.height/scale],
            padding:['top','bottom','left','right'].map(side=>parseFloat(pageCss.getPropertyValue('--page-'+side))),
            bodyStart:parseFloat(pageCss.paddingTop), gutterSide:page.dataset.gutterSide,
            header:edge('header','top'), footer:edge('footer','bottom'),
            quick:[...document.querySelectorAll('${ribbon} .word-centimeters input')].map(n=>n.valueAsNumber) };
        })()`);
        assert.deepEqual(state.quick, expected);
        const pts = sides.map(s => layout(doc).margins[s]);
        const even = mirrored && state.page%2===0;
        if (even) [pts[2],pts[3]] = [pts[3],pts[2]];
        const physical = pts.map(v => v * 4 / 3);
        physical[gutterSide(even)] += gutter * 4 / 3;
        assert.equal(state.gutterSide, sides[gutterSide(even)]);
        physical[0] = Math.max(physical[0], state.header);
        physical[1] = Math.max(physical[1], state.footer);
        // Vertical centering in 09 can move the first line inside the printable area.
        assert.ok(state.bodyStart >= physical[0] - 1 && state.bodyStart < state.bounds[1]-physical[1]);
        if (start.verticalAlignment !== 'center') near(state.bodyStart, physical[0], stage + ' text top');
        for (const [i, side] of sides.entries()) {
          near(state.padding[i], physical[i], stage + ' body ' + side);
          near(state.ruler[i].pt, pts[i], stage + ' ruler value ' + side, .1);
          near(state.ruler[i].offset, state.padding[i], stage + ' ruler position ' + side);
        }
        const bodyWidth = state.bounds[0]-state.padding[2]-state.padding[3];
        near(bodyWidth, (start.width-pts[2]-pts[3]-gutter)*4/3, stage + ' writable width');
        if (section) {
          const [left, right] = state.columns;
          const [first, second] = start.columns.items;
          const gap = first.spacing*4/3;
          const contentWidth = Math.min(bodyWidth-gap,(first.width+second.width)*4/3);
          near(left.left, physical[2], stage + ' left column start');
          near(right.left-left.right, gap, stage + ' column gap');
          near(left.width+right.width, contentWidth, stage + ' fitted column widths');
          near(left.width/right.width, first.width/second.width, stage + ' column ratio', .002);
          assert.ok(right.right <= state.bounds[0]-physical[3]+1, stage + ' second column exceeds body');
          assert.equal(state.handles.length, 2, stage + ' margin and ruler dividers');
          for (const handle of state.handles) {
            assert.equal(handle.name, '分栏宽度 1');
            assert.equal(handle.text, '');
            assert.ok(handle.visible);
            near(handle.center, (left.right+right.left)/2, stage + ' divider hit target');
          }
        }
        await shot(prefix + '-' + stage + '-rulers');
        const entries = await checkMenu(stage);
        if (stage === '普通') await shot(prefix + '-checked');
        await showSettings();
        const settings = await evaluate(`['top','bottom','left','right'].map(key=>document.querySelector('${form} input[name="'+key+'"]').valueAsNumber)`);
        assert.deepEqual(settings, expected);
        assert.equal(await read(form + ' [name=scope]', 'value'), section ? 'one' : 'all');
        assert.equal(await read(form + ' [name=binding]', 'value'), mirrored ? 'mirror' : 'left');
        const pictures = await figures(form + ' .word-page-sample');
        verifyPictures(pictures, expected, 'page setup');
        await shot(prefix + '-' + stage + '-setup');
        await exit(form);
        checks.push({ stage, settings, entries, pictures, bodyWidth, ...state, cursor:(await status()).cursor });
      };
      await enter();
      await select(p, p, 0, 4, true);
      await observe(opener + ':disabled');
      await clickGlyph(p, 1);
      await observe(opener + ':enabled');
      await open();
      await shot(prefix + '-presets');
      await exit(menu);
      const apply = async (stage, expected, run) => {
        const prev = values(await word()), cursor = (await status()).cursor;
        await run();
        await until(async () => match(expected)(await word()), stage + ' applies all four margins');
        assert.equal((await status()).cursor, cursor+1);
        await roundtrip(match(prev), match(expected));
        await checkGeometry(stage, expected);
      };
      for (const [label, y, x] of presets) {
        await apply(label, [y,y,x,x], async () => {
          await open();
          await click(menu + ' [role=menuitemradio][aria-label^="' + label + ' "]');
        });
      }
      const customValues = [2.32,2.02,2.75,3.25];
      await apply('custom', customValues, async () => {
        await open();
        await showSettings();
        for (const [i, side] of sides.entries()) await fill(side, String(customValues[i]));
        await submit();
      });
      await saveDocument();
      const xml = strFromU8(unzipSync(readFileSync(join(project, name)))['word/document.xml']);
      const margins = [...xml.matchAll(/<w:pgMar\b[^>]*>/gu)].map(m=>m[0]);
      customValues.forEach((v,i) => assert.ok(margins[section].includes('w:' + sides[i] + '="' + Math.round(point(v)*20) + '"'), margins[section]));
      await reopenSavedOffice(name, p);
      await click('button.document-mode[aria-label="编辑"]');
      await enter();
      await checkGeometry('reopened', customValues);
      record(prefix, name, { section, mirrored, gutter, margins, checks });
    }
    assert.deepEqual(await clipboard.read(), {});
    passed('DOCX-T-155');
  } finally { await clipboard.dispose() }
}
