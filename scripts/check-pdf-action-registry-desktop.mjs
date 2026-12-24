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

export const pdfActionRegistryFixtures=['pdf-64-passive-action-trigger-atlas.pdf','comparison-64-historical-pdf12-actions.pdf'];

export async function checkPdfActionRegistryDesktop(context) {
  const { openOffice,activeDocument,until,evaluate,ui,host,shot,toggleMax,passed }=context;
  const canvas='.pdf-stage[data-page="1"] canvas.pdf-page';
  for (const [index,file] of pdfActionRegistryFixtures.entries()) {
    await openOffice(file,canvas);
    await until(()=>evaluate(`(() => {
      const page=${ui(canvas)};
      if(!page?.width) return false;
      const sample=page.getContext('2d').getImageData(Math.floor(page.width*0.97),45,1,1).data;
      return sample[0]>40 && sample[0]<55 && sample[1]>73 && sample[1]<90 && sample[2]>119 && sample[2]<140;
    })()`),'the native PDF viewer leaves the selected action atlas page rendered on open');
    const {content}=await host.runtime.dispatch('document.preview',{id:await activeDocument(),view:'actions'});
    const types=new Set(content.actions.flatMap(row=>[
      row.action.type,...(row.action.linkedActions ?? []).map(item=>item.action?.type).filter(Boolean),
    ]));
    assert.equal(types.size,index===0?20:2);
    assert.equal(content.definitions.length,22);
    assert.equal(content.limited,false);
    assert.equal(await evaluate('Boolean('+ui('dialog[open]')+')'),false);
    await shot('checklist-pdf-action-registry-'+(index?'historic':'iso'));
    await toggleMax(false);
  }
  passed('PDF-V005');
}
