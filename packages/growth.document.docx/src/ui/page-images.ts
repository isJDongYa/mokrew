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
import type { OfficePageImages, OfficePageSource } from '@mokrew/document/ui/office-workbench';
import { object } from '@mokrew/contracts/field-values';
import { element } from '@mokrew/workbench/ui/elements';
import { blobBase64, officeLabel } from '@mokrew/workbench/ui/values';
import { exportOfficeObjectImage } from '@mokrew/document/ui/office-object-image';
import { previewWordPages } from './word-paper-renderer.js';

export async function renderOfficePageImages({ app, projection, resource, signal }: OfficePageSource): Promise<OfficePageImages> {
  const t = (zh: string, en: string) => officeLabel(app, [zh, en]);
  const host=element('div','document-body');
  host.setAttribute('aria-hidden','true');
  host.inert=true;
  Object.assign(host.style,{position:'fixed',left:'-30000px',top:'0',width:'1400px',height:'1600px',pointerEvents:'none'});
  document.body.append(host);
  const files: OfficePageImages['files'] = [];
  try {
    const pages=previewWordPages(app, object(projection.word), host, signal);
    if(!pages.length||pages.length>64)throw new RangeError('Word 打印页数量应为 1 至 64。');
    const tray=element('div','document-pages');
    tray.dataset.wordPages='';
    host.append(tray);
    for(const [index,paper] of pages.entries()){
      signal.throwIfAborted();
      paper.dataset.documentPage=String(index+1);
      tray.append(paper);
      for(const image of paper.querySelectorAll<HTMLImageElement>('img[data-word-page-image]')){
        try { if(image.dataset.wordPageImage)image.src=await resource(image.dataset.wordPageImage) }
        catch(error) {
          if(!image.dataset.wordPageImageFallback)throw error;
          image.src=await resource(image.dataset.wordPageImageFallback);
        }
        await image.decode();
      }
      paper.style.blockSize=paper.style.minBlockSize;
      paper.style.margin='0';
      paper.style.boxShadow='none';
      paper.style.overflow='hidden';
      await document.fonts.ready;
      const blob=await exportOfficeObjectImage(paper,paper,2);
      files.push({base64:await blobBase64(blob),width:parseFloat(paper.style.inlineSize)*.75,height:parseFloat(paper.style.minBlockSize)*.75});
      paper.remove();
    }
  } finally {host.remove()}
  return { files, details: [t('Word 打印分页','Word print pages')] };
}
