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

const witnesses = [
  ['4f-embedded-pass','PDF/A-4f','嵌入文件名称树','通过'],
  ['4f-embedded-fail','PDF/A-4f','嵌入文件名称树','需修复'],
  ['4e-annotation-pass','PDF/A-4e','工程批注外观','通过'],
  ['4e-annotation-fail','PDF/A-4e','工程批注外观','需修复'],
  ['ua2-heading-pass','PDF/UA-2','编号标题','通过'],
  ['ua2-heading-fail','PDF/UA-2','编号标题','需修复'],
  ['ua2-structures-pass','PDF/UA-2','标准结构角色','通过'],
  ['ua2-structures-fail','PDF/UA-2','标准结构角色','需修复'],
].map(([stem,profile,rule,result]) => ({ stem, name:'comparison-53-verapdf-' + stem + '.pdf', profile, rule, result }));

export const pdfProfileFixtures = witnesses.map(witness => witness.name);

export async function checkPdfProfilesDesktop({openOffice, activeDocument, evaluate, until, shot, passed, hit, toggleMax, resize, host, ui}) {
  const canvas = '.pdf-stage[data-page="1"]:not([hidden]) canvas.pdf-page';
  const dialog = '.pdf-catalog-details[open]';
  await resize(1500,950);
  for (const witness of witnesses) {
    await openOffice(witness.name,canvas);
    await until(() => evaluate(`(() => {
      const canvas = ${ui(canvas)};
      return !!canvas?.width && canvas.nextElementSibling?.matches('.pdf-text') && canvas.getBoundingClientRect().width > 0;
    })()`),'paint the actual veraPDF witness ' + witness.stem);
    const { logicalStructure } = (await host.runtime.dispatch('document.preview',{ id:await activeDocument(), page:1 })).content;
    await hit('open edit tools','button.document-mode[aria-label="编辑"]');
    await hit('open document catalog details','[role=tab][aria-label="编辑"]');
    await hit('inspect declared profile checks','button[aria-label="格式声明与输出意图"]');
    const text = [witness.profile,witness.rule,witness.result].join(' · ');
    await until(() => evaluate(`!!${ui(dialog)} && [...${ui(dialog)}.querySelectorAll('p')].some(p=>p.textContent === ${JSON.stringify(text)})`),
      'show the matching profile rule and result ' + witness.stem);
    if (witness.stem === 'ua2-structures-pass') {
      const tags = logicalStructure.elements.map(item=>item.effectiveRole.role);
      assert.deepEqual(tags.slice(0,10),['Document','H1','P','L','LI','Lbl','LBody','LI','Lbl','LBody']);
      await until(() => evaluate(`(() => {
        const tags = [...${ui(dialog)}.querySelector('fieldset:last-child').querySelectorAll('p')].map(p=>p.textContent);
        const heading = tags.findIndex(p=>p.startsWith('H1'));
        return heading !== -1 && tags[heading + 1].startsWith('Standard → P') && tags[heading + 2].startsWith('L ·');
      })()`),'structure viewer lists the authored heading, custom paragraph and list in order');
    }
    await shot('checklist-verapdf-' + witness.stem);
    await hit('close document details',dialog+' button[aria-label="关闭"]');
    await toggleMax(false);
  }
  passed('PDF-V017','PDF-V018','PDF-V040','PDF-V041','PDF-V043');
}
