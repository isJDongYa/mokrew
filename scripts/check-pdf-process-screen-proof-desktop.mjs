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

const fixture='pdf15-type5-process-screen-proof.pdf';
export const pdfProcessScreenProofFixtures=['arlington-process-screen-proof/'+fixture];

export async function checkPdfProcessScreenProofDesktop({
  activeDocument,host,openOffice,reopenSavedOffice,saveDocument, evaluate,until,shot,hit,toggleMax,resize,project,ui,valueOf,
}) {
  const paper='.pdf-stage[data-page="1"]:not([hidden]) canvas.pdf-page';
  const reading='.document-reading-controls:not([hidden]) ';
  const ribbon='.document-ribbon:not([hidden]) ';
  const dialog='.pdf-process-screen-proof[open]';
  const proof=dialog+' .pdf-output-proof-paper[aria-busy=false] img';
  const button=label=>'button[aria-label='+JSON.stringify(label)+']';
  const file=join(project,fixture);
  const original=readFileSync(file);
  const show=area=>hit('show the native process plate',area+button('过程色色版预览'));
  const close=()=>hit('close the process plate',dialog+' '+button('关闭'));
  const transitions=async (range, minimum, maximum) => until(()=>evaluate(`(() => {
    const image=${ui(proof)};
    const status=${ui(dialog+' [role=status]')};
    if (!image?.complete || image.naturalWidth!==960 || !status?.textContent.includes(${JSON.stringify(range)})) return false;
    const canvas=document.createElement('canvas');
    canvas.width=image.naturalWidth; canvas.height=image.naturalHeight;
    const ctx=canvas.getContext('2d');
    ctx.drawImage(image,0,0);
    const pixels=ctx.getImageData(80,140,222,100).data;
    let changes=0;
    for(let y=0;y<100;y++) for(let x=1;x<222;x++) {
      const i=(y*222+x)*4;
      if(pixels[i]!==pixels[i-4]) changes++;
    }
    return changes/100>${minimum} && changes/100<${maximum} && changes;
  })()`),'paint the expected '+range+' process screen');
  await resize(1500,950);
  await openOffice(fixture,paper);
  const status=async()=>host.runtime.dispatch('document.status',{id:await activeDocument()});
  const prior=await status();
  await show(reading);
  await transitions('53 LPI',55,75);
  assert.equal(await evaluate('Boolean('+ui(dialog+' '+button('使用默认网屏'))+')'),false);
  await valueOf(dialog+' select[aria-label="色版"]','Black');
  await until(()=>evaluate(ui(dialog+' [role=status]')+'?.textContent.includes("21 LPI")'),'show the black default plate');
  await shot('pdf-type5-read-only-black');
  await close();
  await until(()=>evaluate('!'+ui(dialog)),'close temporary proof');
  assert.deepEqual(await status(),prior);
  assert.deepEqual(readFileSync(file),original);

  await hit('enable the editable PDF','button.document-mode[aria-label="编辑"]');
  await hit('open PDF edit tools',ribbon+'[role=tab][aria-label="编辑"]');
  await show(ribbon);
  await transitions('53 LPI',55,75);
  await shot('pdf-type5-named-process-screen');
  await hit('apply the default screen to Cyan',dialog+' '+button('使用默认网屏'));
  await until(()=>evaluate('!'+ui(dialog)),'close the proof after applying the page edit');
  await saveDocument();
  assert.deepEqual(readFileSync(file).subarray(0,original.length),original);
  await reopenSavedOffice(fixture,paper);
  await show(reading);
  await transitions('21 LPI',20,35);
  await shot('pdf-type5-default-process-screen-reopened');
  await close();
  await toggleMax(false);
}
