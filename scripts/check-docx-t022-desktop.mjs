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
import { unzipSync } from 'fflate';
import { localDocxDriver } from './check-docx-visual-desktop.mjs';
import { installMemoryClipboard } from './docx-memory-clipboard.mjs';

export const t022Fixtures = ['docx-46-cedar-well-input-clipboard.docx', 'docx-23-valve-marker-pictures.docx'];

export async function checkDocxT022(context) {
  const { call, evaluate, mouseClick, mousePoint, resize, shot, passed, project, toggleMax, until } = context;
  const { clickGlyph, observe, press, record, scenario, select, status, word } = localDocxDriver(context);
  const clipboard = await installMemoryClipboard(context);
  const arrow = '.document-ribbon:not([hidden]) .word-paste-split button[aria-label="粘贴选项"]';
  const menu = '.overlay-layer [role=menu]';
  const preview = '.word-paste-preview';
  const item = label => menu + ' [role=menuitem][aria-label="' + label + '"]';
  const [target, picture] = t022Fixtures;
  const png = unzipSync(readFileSync(join(project, picture)))['word/media/image1.png'];
  assert.ok(png?.length);
  const cases = [
    ['empty', {}, []],
    ['rich', { 'text/plain':'北湾复核', 'text/html':'<b style="color:#8b1266">北湾复核</b>' },
      ['保留源格式', '匹配目标格式', '仅保留文本', '选择性粘贴']],
    ['plain', { 'text/plain':'交接清单' }, ['匹配目标格式','仅保留文本', '选择性粘贴']],
    ['image', { 'image/png':{ base64:Buffer.from(png).toString('base64') } }, ['保留源格式', '选择性粘贴']],
  ];
  const rows = [];
  try {
    await resize(1440, 980);
    for (const [name, subset] of [[target, cases.slice(0, 3)], [picture, cases.slice(3)]]) {
      if (name === picture) await toggleMax(false);
      await scenario(name);
      const initial = await word(), before = await status();
      const block = initial.blocks[1];
      const paragraph = '.document-body p[data-paragraph="' + block.id + '"]';
      await clickGlyph(paragraph, 4);
      const selection = await select(paragraph, paragraph, 2, 9, true);
      assert.equal(selection, block.text.slice(2, 9));
      for (const [kind, data, enabled] of subset) {
        await clipboard.write(data);
        assert.deepEqual(await clipboard.read(), data);
        await mouseClick(arrow);
        await observe(item('选择性粘贴'));
        const options = await evaluate(`[...document.querySelectorAll('${menu} [role=menuitem]')].map(b=>({
          label:b.ariaLabel, disabled:b.disabled, icon:b.querySelector('.icon')?.style.getPropertyValue('--icon'),
          hint:b.title || b.getAttribute('aria-description')
        }))`);
        const row = { name, kind, selection, options, previews:[] };
        rows.push(row);
        assert.deepEqual(options.filter(o => !o.disabled).map(o => o.label), [...enabled,'设置默认粘贴…'], kind);
        assert.ok(options.every(o => o.icon && o.hint), JSON.stringify(options));
        assert.equal(await evaluate(`document.querySelector('${arrow}').ariaExpanded`), 'true');
        await shot('t022-' + kind);
        for (const label of enabled.filter(value => value !== '选择性粘贴')) {
          const point = await mousePoint(item(label));
          await call('Input.dispatchMouseEvent', { type:'mouseMoved', ...point });
          const details = await until(() => evaluate(`(() => {
            const pane = document.querySelector('${preview}');
            if (pane?.dataset.mode !== ${JSON.stringify(label)}) return;
            const image = pane.querySelector('img');
            if (image && !image.naturalWidth) return;
            const sample = pane.querySelector('[data-paste-sample] span');
            const bounds = pane.getBoundingClientRect();
            return { label:pane.dataset.mode, content:pane.querySelector('[data-paste-sample]')?.textContent,
              image:image && [image.naturalWidth, image.naturalHeight],
              color:sample && getComputedStyle(sample).color, bold:sample && Number(getComputedStyle(sample).fontWeight)>=600,
              visible:bounds.x>=0 && bounds.y>=0 && bounds.width>0 && bounds.height>0 &&
                bounds.right<=innerWidth+1 && bounds.bottom<=innerHeight+1 };
          })()`), 'hover preview ' + label);
          assert.ok(details.visible);
          if (kind === 'image') assert.ok(details.image?.every(n => n > 0));
          else {
            assert.equal(details.content, data['text/plain']);
            assert.equal(details.bold, kind==='rich' && label !== '仅保留文本');
            assert.equal(details.color === 'rgb(139, 18, 102)', label === '保留源格式');
          }
          assert.equal((await status()).cursor, before.cursor);
          row.previews.push(details);
          await shot('t022-' + kind + '-preview-' + row.previews.length);
        }
        await press('Escape', 'Escape', 27);
        await until(() => evaluate(`!document.querySelector('${menu},${preview}') &&
          document.querySelector('${arrow}').ariaExpanded==='false' && getSelection().toString()===${JSON.stringify(selection)}`),
        'restore text and remove all paste previews');
        row.direction = await evaluate('getSelection().direction');
        assert.equal(row.direction, 'backward');
        assert.ok(await evaluate(`document.activeElement === document.querySelector('${arrow}')`), 'focus returns to paste arrow');
        assert.deepEqual(await clipboard.read(), data);
        const after = await status();
        for (const key of ['cursor', 'revision', 'dirty', 'path']) assert.equal(after[key], before[key]);
        assert.deepEqual((await word()).blocks, initial.blocks);
        await shot('t022-' + kind + '-dismissed');
      }
      record('t022-' + (name === target ? 'text' : 'image'), name, { rows:rows.filter(r => r.name === name), cursor:before.cursor });
    }
    passed('DOCX-T-022');
  } finally { await clipboard.dispose() }
}
