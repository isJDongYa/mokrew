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
import { press } from './pdf-desktop-workbench.mjs';
import assert from 'node:assert/strict';
import { copyFileSync, mkdirSync, readFileSync } from 'node:fs';
import { join } from 'node:path';

const fixture = 'pdf-48-canal-issue-copy-page-decoration.pdf';
export const pdfStationeryFixtures = [fixture];
const ribbon = '.document-ribbon:not([hidden])';
const mode = label => 'button.document-mode[aria-label=' + JSON.stringify(label) + ']';
const paper = page => '.pdf-stage[data-page="' + page + '"]:not([hidden]) canvas.pdf-page';
const field = label => '.form-popover input[aria-label=' + JSON.stringify(label) + ']';
const button = caption => 'button[aria-label=' + JSON.stringify(caption) + ']';
const rows = [
  ['添加页眉', [1, 2], 'Canal issue copy', '#157900', ['Canal issue copy', 'Canal issue copy']],
  ['添加页脚', [2, 3], 'Registry review', '#bd10a0', ['', 'Registry review', 'Registry review']],
  ['插入页面编号', [1, 3], 'Page ', '#097081', ['Page 9', 'Page 10', 'Page 11'], 9],
  ['插入 Bates 编号', [2, 3], 'CAN-', '#7c196d', ['', 'CAN-0017', 'CAN-0018'], 17, 4],
  ['添加文字水印', [1, 2], 'REVIEW COPY', '#114fa8', ['REVIEW COPY', 'REVIEW COPY']],
];

export async function checkPdfStationeryDesktop(context) {
  const { host, activeDocument, openOffice, saveDocument, reopenSavedOffice, evaluate, until, shot, passed,
    hit, valueOf, resize, project, savedChecklistSamples, ui, waitForForm } = context;
  const source = join(project, fixture);
  const original = readFileSync(source);
  const status=async()=>host.runtime.dispatch('document.status',{id:await activeDocument()});
  const projected = async page => {
    const { content } = await host.runtime.dispatch('document.preview', { id: await activeDocument(), page });
    return content.pages[0];
  };
  const item = (page, text) => page.textItems.find(value => value.text === text);
  const present = async (number, value) => Boolean(item(await projected(number), value));
  const openTool = name => hit(name, ribbon + ' ' + button(name) + ':not(:disabled)');
  const editTab = async label => hit('打开' + label, ribbon + ' [role=tab][aria-label=' + JSON.stringify(label) + ']');
  const textLayer = page => '.pdf-stage[data-page="' + page + '"] .pdf-text';
  const sampleColor = (page, hex, region) => {
    const color = hex.slice(1).match(/../g).map(value => parseInt(value, 16));
    return evaluate(`(() => {
      const canvas = ${ui(paper(page))};
      if (!canvas?.width || !canvas.height) return 0;
      const [x, y, w, h] = ${JSON.stringify(region)}.map((n,i) => Math.floor(n * (i%2 ? canvas.height : canvas.width)));
      const pixels = canvas.getContext('2d').getImageData(x,y,w,h).data;
      const color = ${JSON.stringify(color)};
      let exact = 0;
      for (let i=0; i<pixels.length; i+=4) {
        const alpha=pixels[i+3]/255;
        if (color.every((x,o) => Math.abs(pixels[i+o]*alpha+255*(1-alpha)-x)<14)) ++exact;
      }
      return exact;
    })()`);
  };
  const goto = async page => {
    await valueOf('.document-reading-controls:not([hidden]) input[type=number]', String(page));
    await until(() => evaluate('Boolean(' + ui(paper(page)) + ')'), 'render the edited stationery on page ' + page);
  };
  const property = async (row, index) => {
    const revision=(await host.runtime.dispatch('document.preview',{id:await activeDocument(),page:1})).content.astRevision.revision;
    await until(()=>evaluate(ui('.pdf-stage[data-page="1"] .pdf-surface')+'?.dataset.pdfRevision==="'+revision+'"'),'refresh the previous page edit');
    await openTool(row[0]);
    for (const [name, value] of [['起始页', row[1][0]], ['结束页', row[1][1]], [row[5] !== undefined ? '前缀' : '文字', row[2]],
      ['颜色', row[3]], ...(row[5] !== undefined ? [['从此编号开始', row[5]]] : []), ...(row[6] !== undefined ? [['最少位数', row[6]]] : []),
      ...(index===4 ? [['水平偏移（pt）',10],['垂直偏移（pt）',-7],['旋转角度',-32],['不透明度（%）',65]] : [])]) {
      await valueOf(field(name), String(value));
    }
    const before=(await status()).cursor;
    await valueOf(field('预览页'),String(row[1][1]));
    await hit('preview the exact target page without committing','.pdf-decoration-form '+button('预览实际页面'));
    const draft='.pdf-decoration-form .pdf-decoration-draft:not([hidden])';
    await until(()=>evaluate(`${ui(draft)}?.naturalWidth>0 && ${ui(draft)}?.alt.startsWith(${JSON.stringify('第 '+row[1][1]+' 页')})`),
      'show the projected native page at its own aspect ratio');
    assert.equal((await status()).cursor,before);
    assert.equal(await present(row[1][1],row[4][row[1][1]-1]),false);
    if (index===4) await shot('pdf-native-watermark-layout-preview');
    await press(context,'.pdf-decoration-form '+button('应用')+':enabled');
    await waitForForm();
    await until(() => present(row[1][0], row[5] !== undefined ? row[4][row[1][0] - 1] : row[2]), 'apply native range transaction ' + index);
  };
  await resize(1450, 910);
  await openOffice(fixture, paper(1));
  const alias = 'Native Courier resource alias keeps its original glyphs';
  const before = item(await projected(1), alias);
  assert.ok(before);
  await hit('fit the first sheet before authoring stationery',button('适应整页'));
  await hit('enter the native PDF editor', mode('编辑'));
  await editTab('页面');
  for (const [index, row] of rows.entries()) await property(row, index);
  await hit('undo one multi-page watermark', '.office-quick-actions ' + button('撤销') + ':not(:disabled)');
  await until(async () => !(await present(1, 'REVIEW COPY')) && !(await present(2, 'REVIEW COPY')), 'undo all watermark updates in one transaction');
  assert.ok(await present(2, 'CAN-0017'));
  await hit('redo one multi-page watermark', '.office-quick-actions ' + button('重做') + ':not(:disabled)');
  await until(async () => await present(1, 'REVIEW COPY') && await present(2, 'REVIEW COPY'), 'redo all watermark updates in one transaction');
  await saveDocument();
  const saved = readFileSync(source);
  assert.ok(saved.length > original.length);
  assert.deepEqual(saved.subarray(0, original.length), original);
  const edits = saved.subarray(original.length).toString('latin1');
  const existingAlias=original.toString('latin1').match(/\/EchoInkHelvetica \d+ 0 R/u)?.[0];
  assert.ok(existingAlias && edits.includes(existingAlias),'preserve the actual native alias and its indirect font');
  assert.match(edits, /\/MokrewHelvetica2 \d+ 0 R/);
  await reopenSavedOffice(fixture, 'canvas.pdf-page');
  await hit('view the color samples at actual size','.pdf-zoom-status');
  for (const number of [1, 2, 3]) {
    const underlying = await projected(number);
    await goto(number);
    for (const [index, row] of rows.entries()) {
      const spelling = row[4][number - 1];
      if (!spelling) {
        assert.equal(underlying.textItems.some(value => value.text.startsWith(row[2])), false);
        continue;
      }
      const witness = item(underlying, spelling);
      assert.ok(witness, spelling + ' on page ' + number);
      const region = index === 0 ? [0,0,.9,.17] : index === 4 ? [.1,.24,.8,.55] : [0,.84,1,.16];
      await until(() => sampleColor(number,index===4?'#648dc6':row[3],region).then(pixels=>pixels>6),'paint '+spelling+' on saved page '+number);
      await until(() => evaluate(ui(textLayer(number)) + '?.textContent.includes(' + JSON.stringify(spelling) + ')'), 'expose authored native text ' + spelling);
      if (index === 4) assert.ok(witness.transform[1] < -.3 && Math.abs(witness.transform[0]) > .3,
        'watermark keeps the selected native rotation');
    }
  }
  const after = item(await projected(1), alias);
  assert.deepEqual([after.text, after.width, after.transform], [before.text, before.width, before.transform]);
  if (savedChecklistSamples) {
    mkdirSync(savedChecklistSamples, { recursive: true });
    copyFileSync(source, join(savedChecklistSamples, 'pdf-48-native-stationery-desktop-reopened.pdf'));
  }
  await shot('checklist-pdf-48-native-stationery-reopened');
  if(process.env.MOKREW_PDF_CORE_WITNESS==='1'){
    if(!await evaluate('Boolean('+ui(ribbon)+')'))await hit('edit the reopened stationery',mode('编辑'));
    await editTab('页面');
    await openTool('添加文字水印');
    for(const [label,value] of [['起始页','1'],['结束页','3'],['文字','ODD REVIEW'],['预览页','3']])
      await valueOf(field(label),value);
    await evaluate(`(()=>{const select=${ui('.pdf-decoration-form select[aria-label="应用到"]')};
      select.value='odd';select.dispatchEvent(new Event('change',{bubbles:true}))})()`);
    await hit('inspect the selected odd page','.pdf-decoration-form '+button('预览实际页面'));
    await until(()=>evaluate('Boolean('+ui('.pdf-decoration-form .pdf-decoration-draft:not([hidden])')+'?.naturalWidth)'),'render the changed group');
    await shot('pdf-k150-odd-watermark-group');
    await press(context,'.pdf-decoration-form '+button('应用')+':enabled');
    await waitForForm();
    const odd=async()=>await present(1,'ODD REVIEW')&&!await present(1,'REVIEW COPY')&&
      await present(2,'REVIEW COPY')&&!await present(2,'ODD REVIEW')&&await present(3,'ODD REVIEW');
    await until(odd,'replace only the selected group on odd pages');
    await hit('undo the odd-page group','.office-quick-actions '+button('撤销')+':enabled');
    await until(async()=>await present(1,'REVIEW COPY')&&!await present(3,'ODD REVIEW'),'restore original watermark membership');
    await hit('redo the odd-page group','.office-quick-actions '+button('重做')+':enabled');
    await until(odd,'restore the odd group');
    await saveDocument();
    await reopenSavedOffice(fixture,'canvas.pdf-page');
    await until(odd,'the chosen odd group remains independent after reopening');
    if(savedChecklistSamples)copyFileSync(source,join(savedChecklistSamples,'pdf-48-odd-group-reopened.pdf'));
    console.log('Measured PDF-K-150 saved odd pages 1 and 3 with an unchanged even page 2');
  }
  passed('PDF-E027','PDF-E122','PDF-E123','PDF-E124','PDF-E125','PDF-E126');
}
