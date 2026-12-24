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
import { localDocxDriver } from './check-docx-visual-desktop.mjs';

export const tableAlignmentFixtures = ['docx-20-reservoir-table-register.docx'];

export async function checkDocxTableAlignment(context) {
  const { passed, resize, until, shot, saveDocument, reopenSavedOffice, mouseClick, evaluate, call } = context;
  const { scenario, word, clickGlyph, observe, record, roundtrip } = localDocxDriver(context);
  await resize(1950, 1002);
  const name = tableAlignmentFixtures[0];
  await scenario(name);
  const tables = w => w.blocks.filter(b => b.type === 'table');
  const table = w => tables(w).at(-1);
  const content = t => t.rows.map(r => r.cells.map(c => c.blocks.map(b => b.text).join('')));
  const flags = w => table(w).rows.map(r => [!!r.repeatHeader, !!r.cantSplit]);
  const original = await word();
  const selector = 'table[data-word-table="' + table(original).id + '"]';
  const paragraph = (y, x) => selector + ' [data-word-cell="' + table(original).rows[y].cells[x].id + '"] p[data-paragraph]';
  const ribbon = '.document-ribbon:not([hidden])';
  const action = label => ribbon + ' button[aria-label="' + label + '"]';
  const tools = () => mouseClick(ribbon + ' [data-office-tab="table"]');
  const move = (type, pt, buttons) => call('Input.dispatchMouseEvent', { type, ...pt, button:'left', buttons, clickCount:1 });
  async function rectangle() {
    const [a,b] = await evaluate('(()=>{const t=document.querySelector(' + JSON.stringify(selector) +
      '); t.scrollIntoView({block:"center"});return [t.rows[0].cells[0],t.rows[1].cells[1]].map((c,i)=>{' +
      'const r=c.getBoundingClientRect();return {x:r.x+(i?r.width/2:7),y:r.y+r.height/2}});})()');
    await move('mousePressed', a, 1);
    await move('mouseMoved', b, 1);
    await move('mouseReleased', b, 0);
    await until(() => evaluate('document.querySelectorAll(' + JSON.stringify(selector + ' [data-word-cell-selected]') +
      ').length===4'), 'drag a two-row rectangle');
    await tools();
  }
  const match = expected => w => JSON.stringify(flags(w)) === JSON.stringify(expected);
  async function change(label, before, after) {
    await observe(action(label) + ':enabled');
    await mouseClick(action(label));
    await until(async () => after(await word()), label + ' targets only the selected rows');
    await roundtrip(before, after);
    assert.deepEqual(content(tables(await word())[0]), content(tables(original)[0]));
  }

  await clickGlyph(paragraph(3,0), 2);
  await tools();
  await observe(action('重复标题行') + ':disabled[aria-description]');
  await rectangle();
  await observe(action('允许行跨页') + '[aria-pressed=mixed]');
  await shot('docx-table-t334-335-mixed');
  const headers = flags(original);
  headers[0][0] = headers[1][0] = true;
  await change('重复标题行', match(flags(original)), match(headers));
  await rectangle();
  await observe(action('重复标题行') + '[aria-pressed=true]');
  const breaks = structuredClone(headers);
  breaks[0][1] = breaks[1][1] = false;
  await change('允许行跨页', match(headers), match(breaks));
  await clickGlyph(paragraph(1,0), 2);
  await tools();
  const inserted = w => {
    const rows = table(w).rows;
    return rows.length === 5 && rows[1].height === 31 && rows[1].heightRule === 'exact' &&
      rows[1].repeatHeader && !rows[1].cantSplit && content(table(w))[1].every(v => !v) &&
      content(table(w))[2][0] === content(table(original))[1][0];
  };
  await change('上方插入行', match(breaks), inserted);
  await shot('docx-table-t321-inherit');
  const saved = await word();
  await saveDocument();
  await reopenSavedOffice(name, selector);
  const reopened = await word();
  assert.ok(inserted(reopened));
  assert.deepEqual(flags(reopened), flags(saved));
  assert.deepEqual(content(table(reopened)), content(table(saved)));
  assert.deepEqual(content(tables(reopened)[0]), content(tables(original)[0]));
  await shot('docx-table-t321-334-335-reopen');
  record('docx-table-alignment', name, { before:flags(original), headers, breaks, after:flags(reopened) });
  passed('DOCX-T321-inherit-height', 'DOCX-T334-contiguous-headers', 'DOCX-T335-mixed-breaks');
}
