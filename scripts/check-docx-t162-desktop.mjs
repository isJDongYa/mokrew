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
import { writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { getDocument } from 'pdfjs-dist/legacy/build/pdf.mjs';
import { localDocxDriver } from './check-docx-visual-desktop.mjs';
import { collectDownloads } from './check-docx-theme-print-desktop.mjs';
import { installMemoryClipboard } from './docx-memory-clipboard.mjs';
import { setupPaperTest } from './check-docx-t161-desktop.mjs';

export const t162Fixtures = ['docx-09-section-paper-settings.docx','docx-11-section-caret.docx','docx-01-operations-handbook.docx'];
const dialog = 'dialog.word-settings[open][aria-label="页面设置"]';
const preview = 'dialog.word-print-preview[open][aria-label="导出 PDF"]';
const pt = mm => Math.round(Math.round(mm*72/25.4*20)/2)/10;

async function verifyPdf(context, test, key) {
  const { evaluate, until, savedChecklistSamples, shot } = context;
  const { id, action, click, geometry, word } = test;
  const tag = id + '-' + key + '-pdf';
  const {pages} = await geometry(await word());
  await evaluate('(' + collectDownloads.toString() + ')()');
  try {
    await click(action('导出 PDF'));
    await test.observe(preview + ' [data-word-print-export-pdf]:enabled');
    await shot(tag);
    await click(preview + ' [data-word-print-export-pdf]:enabled');
    await until(() => evaluate('typeof window.docxThemePdf==="string"'), 'capture exported PDF for ' + tag);
    const bytes = Buffer.from(await evaluate('window.docxThemePdf'), 'base64');
    if (savedChecklistSamples) writeFileSync(join(savedChecklistSamples, tag + '.pdf'), bytes);
    const task = getDocument({data:new Uint8Array(bytes),verbosity:0,isEvalSupported:false});
    const boxes = [];
    try {
      const pdf = await task.promise;
      assert.equal(pdf.numPages, pages.length);
      for (const sheet of pages) {
        const page = await pdf.getPage(sheet.index);
        const {width,height} = page.getViewport({scale:1});
        assert.ok(Math.abs(width-sheet.width*.75) < 1 && Math.abs(height-sheet.height*.75) < 1,
          tag + ' page ' + sheet.index + ' / ' + width + ' × ' + height + ' pt');
        boxes.push({page:sheet.index,section:sheet.section,width,height});
        page.cleanup();
      }
    } finally { await task.destroy() }
    await click(preview + ' button[aria-label="关闭"]');
    await until(() => evaluate('!document.querySelector("dialog.word-print-preview[open]")'), 'PDF export closed');
    return {key, boxes};
  } finally { await evaluate('window.docxFinishTheme()') }
}

export async function checkDocxT162(context) {
  const { resize, evaluate, ui, shot, toggleMax, passed, until } = context;
  const {fill, submit} = localDocxDriver(context);
  const clipboard = await installMemoryClipboard(context);
  try {
    await resize(2200,1002);
    for (const name of t162Fixtures) {
      const test = await setupPaperTest(context,name,'t162');
      const {id, original, layout, action, item, click, enter, escape, apply, finish, observe, status} = test;
      const direction = layout(original).orientation;
      const wide = direction === 'landscape';
      const orient = (x,y) => wide ? [y,x] : [x,y];
      const a4 = [...orient(595.3,841.9),direction];
      const letter = [...orient(612,792),direction];
      const customMm = orient(205,276);
      const custom = [...customMm.map(pt),direction];
      const mm = pair => pair.join(' × ') + ' mm';
      const labels = { A4:mm(orient(210,297)), Letter:mm(orient(215.9,279.4)), 自定义:mm(customMm) };
      const menus = [], outputs = [];
      const menu = async (current,key) => {
        await click(action('纸张大小'));
        await observe(item('A4'));
        const entries = await evaluate(`[...document.querySelectorAll('.overlay-layer [role=menuitemradio]')].map(node=>({
          name:node.ariaLabel, checked:node.ariaChecked==='true', mm:node.querySelector('kbd')?.textContent,
          visible:node.offsetHeight>0 && node.getBoundingClientRect().bottom<=innerHeight+1
        }))`);
        assert.deepEqual(entries.filter(n=>n.checked).map(n=>n.name),[current]);
        assert.ok(entries.every(n=>n.visible));
        for (const label of new Set(['A4','Letter',current])) assert.equal(entries.find(n=>n.name===label)?.mm, labels[label]);
        menus.push({key,entries});
        await shot(id + '-' + key + '-menu');
      };
      const settings = async () => {
        await observe(dialog + ' [role=tab][aria-label="纸张"][aria-selected=true]');
        const read = key => evaluate(ui(dialog+' [name="'+key+'"]') + '.value');
        const size = await read('paperSize');
        const dims = [Number(await read('pageWidth')),Number(await read('pageHeight'))];
        assert.equal(await read('scope'), original.sections.length === 1 ? 'all' : 'one');
        assert.equal(await read('orientation'),direction);
        return {size,dims};
      };
      const selected = await enter(true);
      await menu('Letter','initial');
      await apply('a4',a4,() => click(item('A4')));
      await menu('A4','a4');
      await escape();
      outputs.push(await verifyPdf(context,test,'a4'));
      await enter();
      await menu('A4','letter');
      await apply('letter',letter,() => click(item('Letter')));
      outputs.push(await verifyPdf(context,test,'letter'));
      await enter();
      await menu('Letter','other');
      await click(item('其他纸张大小'));
      const defaults = await settings();
      assert.deepEqual(defaults,{size:'21.59/27.94',dims:orient(21.59,27.94)});
      await fill('pageWidth',customMm[0]/10);
      await fill('pageHeight',customMm[1]/10);
      const draft = await settings();
      assert.deepEqual(draft,{size:'custom',dims:customMm.map(v=>v/10)});
      await shot(id+'-custom-draft');
      await apply('custom',custom,submit);
      const position = await status();
      await menu('自定义','custom');
      await click(item('自定义'));
      assert.deepEqual(await settings(), draft);
      await click(dialog + ' button[aria-label="取消"]');
      await until(() => evaluate('!document.querySelector("dialog.word-settings[open]")'), 'dismiss custom paper dialog');
      assert.equal((await status()).cursor,position.cursor);
      outputs.push(await verifyPdf(context,test,'custom'));
      finish({selected,direction,menus,defaults,draft,outputs});
      await toggleMax(false);
    }
    assert.deepEqual(await clipboard.read(), {});
    passed('DOCX-T-162');
  } finally { await clipboard.dispose() }
}
