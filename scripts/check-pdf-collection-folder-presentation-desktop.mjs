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

const fixture='pdf20-collection-folder-presentation.pdf';
export const pdfCollectionFolderPresentationFixtures=['arlington-collection-folder-presentation/'+fixture];

export async function checkPdfCollectionFolderPresentationDesktop({
  openOffice,reopenSavedOffice,saveDocument,waitForForm,evaluate,until,shot,hit,resize,project,ui,valueOf,
}) {
  const paper='.pdf-stage[data-page="1"]:not([hidden]) canvas.pdf-page';
  const ribbon='.document-ribbon:not([hidden]) ';
  const sidebar='.pdf-attachments:not([hidden])';
  const folder=id=>sidebar+' [data-pdf-collection-folder="'+id+'"]';
  const button=label=>'button[aria-label='+JSON.stringify(label)+']';
  const item=label=>'[role=menuitem][aria-label='+JSON.stringify(label)+']';
  const readAttachments=()=>hit('open the PDF collection sidebar','.document-reading-controls:not([hidden]) '+button('附件'));
  const thumb=number=>folder(number)+' > summary img.pdf-attachment-thumbnail';
  const file=join(project,fixture);
  const original=readFileSync(file);
  const preview=locator=>until(()=>evaluate(`(() => {
    const image=${ui(locator)};
    if (!image?.complete || image.naturalWidth!==32 || image.naturalHeight!==16) return false;
    const canvas=document.createElement('canvas');
    canvas.width=32;
    canvas.height=16;
    const ctx=canvas.getContext('2d');
    ctx.drawImage(image,0,0);
    return [...ctx.getImageData(4,4,1,1).data].join(',')==='12,110,95,255';
  })()`),'load actual embedded thumbnail pixels');
  const form='.form-popover';
  const attachment=folder(1)+' '+button('soundings.csv');

  await resize(1500,950);
  await openOffice(fixture,paper);
  await readAttachments();
  await preview(thumb(1));
  await preview(thumb(2));
  await preview(attachment+' img.pdf-attachment-thumbnail');
  await until(()=>evaluate(ui(folder(1))+'?.textContent.includes("Crew one")'),'show the near folder collection fields');
  const disclosure=folder(1)+' > summary';
  await hit('collapse the near survey folder',disclosure);
  await until(()=>evaluate('!'+ui(folder(1))+'?.open && !'+ui(attachment)+'?.getClientRects().length'),'collapse retains the collection folder tree');
  await hit('expand the near survey folder',disclosure);
  await until(()=>evaluate(ui(folder(1))+'?.open && '+ui(attachment)+'?.getClientRects().length'),'restore the folder attachment');
  assert.equal(await evaluate(ui(sidebar)+'?.textContent.includes("Private")'),false);
  await shot('pdf-collection-folder-presentation');

  await hit('switch to native PDF editing','button.document-mode[aria-label="编辑"]');
  await hit('open the PDF resource tools',ribbon+'[role=tab][aria-label="工具"]');
  await hit('open collection folder field choices',ribbon+button('文件夹字段'));
  await hit('select the near channel',item('Near channel'));
  await valueOf(form+' input[aria-label="Survey team"]','Near crew revised');
  await valueOf(form+' input[aria-label="Readings"]','11');
  await hit('commit collection folder fields',form+' button[type=submit]');
  await waitForForm();
  await hit('open collection folder thumbnail choices',ribbon+button('文件夹缩略图'));
  await hit('select the near channel thumbnail',item('Near channel'));
  await hit('remove the near channel thumbnail',item('移除缩略图'));
  await saveDocument();
  assert.deepEqual(readFileSync(file).subarray(0,original.length),original);

  await reopenSavedOffice(fixture,paper);
  await readAttachments();
  await preview(thumb(2));
  await preview(attachment+' img.pdf-attachment-thumbnail');
  assert.equal(await evaluate('Boolean('+ui(thumb(1))+')'),false);
  await until(()=>evaluate(ui(folder(1))+'?.textContent.includes("Near crew revised") && '+ui(folder(2))+'?.textContent.includes("Crew two")'),
    'reopen the edited folder fields and preserve the other folder');
  await shot('pdf-collection-folder-presentation-reopened');
}
