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

const fixture='pdf20-associated-file-presentation.pdf';
export const pdfAttachmentPresentationFixtures=['arlington-associated-file-presentation/'+fixture];

export async function checkPdfAttachmentPresentationDesktop({
  openOffice,reopenSavedOffice,saveDocument,waitForForm,evaluate,until,shot,hit,resize,project,ui,valueOf,
}) {
  const paper='.pdf-stage[data-page="1"]:not([hidden]) canvas.pdf-page';
  const reading='.document-reading-controls:not([hidden]) ';
  const ribbon='.document-ribbon:not([hidden]) ';
  const sidebar='.pdf-attachments:not([hidden])';
  const button=label=>'button[aria-label='+JSON.stringify(label)+']';
  const item=label=>'[role=menuitem][aria-label='+JSON.stringify(label)+']';
  const thumb=(name)=>sidebar+' '+button(name)+' img.pdf-attachment-thumbnail';
  const form='.form-popover';
  const file=join(project,fixture);
  const original=readFileSync(file);
  const openAttachments=()=>hit('open the PDF attachment sidebar',reading+button('附件'));
  const visibleThumb=async name=>until(()=>evaluate(`(() => {
    const image=${ui(thumb(name))};
    if (!image?.complete || image.naturalWidth!==40 || image.naturalHeight!==24) return false;
    const canvas=document.createElement('canvas');canvas.width=40;canvas.height=24;
    const ctx=canvas.getContext('2d');ctx.drawImage(image,0,0);
    const sample=[...ctx.getImageData(4,4,1,1).data];
    return sample[0]===33 && sample[1]===71 && sample[2]===121;
  })()`),'render the authored attachment thumbnail for '+name);

  await resize(1500,950);
  await openOffice(fixture,paper);
  await openAttachments();
  await visibleThumb('berth-a.csv');
  await visibleThumb('berth-b.csv');
  await until(()=>evaluate(ui(sidebar)+'?.textContent.includes("South berth") && '+ui(sidebar)+'?.textContent.includes("B-4")'),
    'display typed collection values and the subitem prefix');
  assert.equal(await evaluate(ui(sidebar)+'?.textContent.includes("Internal")'),false);
  await shot('pdf-associated-thumbnail-collection');

  await hit('switch to native PDF editing','button.document-mode[aria-label="编辑"]');
  await hit('open the attachment editing tools',ribbon+'[role=tab][aria-label="工具"]');
  await hit('open collection field choices',ribbon+button('集合字段'));
  await hit('select the first associated file',item('berth-a.csv'));
  await valueOf(form+' input[aria-label="Station"]','North berth');
  await valueOf(form+' input[aria-label="Priority"]','9.25');
  assert.equal(await evaluate('Boolean('+ui(form+' input[aria-label="Serial number"]')+')'),false);
  await hit('commit the native collection field changes',form+' button[type=submit]');
  await waitForForm();

  await until(()=>evaluate('!!'+ui(ribbon+button('附件缩略图'))+'?.isConnected'),'remount the collection tools');
  await evaluate('new Promise(done=>requestAnimationFrame(()=>requestAnimationFrame(()=>done(true))))');
  await hit('open attachment thumbnail choices',ribbon+button('附件缩略图'));
  await shot('pdf-thumbnail-remove-menu');
  await hit('select the first thumbnail',item('berth-a.csv'));
  await hit('remove the chosen author thumbnail',item('移除缩略图'));
  await saveDocument();
  assert.deepEqual(readFileSync(file).subarray(0,original.length),original);
  await reopenSavedOffice(fixture,paper);
  await openAttachments();
  await visibleThumb('berth-b.csv');
  assert.equal(await evaluate('Boolean('+ui(thumb('berth-a.csv'))+')'),false);
  await until(()=>evaluate(ui(sidebar)+'?.textContent.includes("North berth") && '+ui(sidebar)+'?.textContent.includes("South berth")'),
    'restore edited collection fields and the untouched second attachment');
  await shot('pdf-associated-attachment-presentation-reopened');
}
