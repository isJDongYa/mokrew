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
import { itemAt } from '@mokrew/contracts/field-values';
import { findBackground } from '@mokrew/document/drawing/picture-effects';
import { button, element, input, textButton } from '@mokrew/workbench/ui/elements';
import { decodeBase64, officeLabel } from '@mokrew/workbench/ui/values';
import { encodedPicture, pictureBitmap, pictureSurface } from '@mokrew/workbench/ui/picture';
import type { Workbench } from '@mokrew/growth.web/ui/web';

type Frame = { mime: string; base64: string };
type Result = ReturnType<typeof encodedPicture>;

function paintMask(image: ImageData, mask: Uint8Array, boundary: boolean): void {
  const { width,data } = image;
  for (let index=0; index<mask.length; index++) {
    if (mask[index]!==1) continue;
    const i=index*4;
    if (!boundary) { data[i+3]=0; continue }
    const column=index%width;
    const edge = (column>0 && mask[index-1]!==1) || (column<width-1 && mask[index+1]!==1)
      || (index>=width && mask[index-width]!==1) || (index+width<mask.length && mask[index+width]!==1);
    if (edge) {
      data[i]=230; data[i+1]=25; data[i+2]=127; data[i+3]=255;
    } else {
      data[i] = Math.round(itemAt(data, i)*.54+224*.46);
      data[i+1] = Math.round(itemAt(data, i+1)*.54+58*.46);
      data[i+2] = Math.round(itemAt(data, i+2)*.54+151*.46);
    }
  }
}

export async function openPptxPictureBackgroundPreview(app: Workbench, asset: Frame,
  signal: AbortSignal, apply: (picture: Result) => Promise<void>,
): Promise<void> {
  const decoded = await pictureBitmap(decodeBase64(asset.base64),asset.mime);
  if (signal.aborted) { decoded.close(); return }
  const label = (zh: string,en: string) => officeLabel(app,[zh,en]);
  const dialog = element('dialog','office-picture-background');
  const title = label('预览移除图片背景','Preview picture background removal');
  dialog.setAttribute('aria-label',title);
  const finish = () => dialog.close();
  const header = element('header');
  header.append(element('strong','',title),button(app.tr('close'),finish,'x'));
  const scale = Math.min(1,720/Math.max(decoded.width,decoded.height));
  const preview = pictureSurface(Math.max(1,Math.round(decoded.width*scale)),Math.max(1,Math.round(decoded.height*scale)));
  preview.drawImage(decoded,0,0,preview.canvas.width,preview.canvas.height);
  const source = preview.getImageData(0,0,preview.canvas.width,preview.canvas.height);
  const viewport = element('div','office-picture-background-canvas');
  viewport.append(preview.canvas);
  const threshold = input('','','range');
  threshold.setAttribute('aria-label',label('背景色容差','Background color tolerance'));
  threshold.min='4'; threshold.max='85'; threshold.value='22';
  const boundary = input('','','checkbox');
  boundary.setAttribute('aria-label',label('显示移除边界','Show removal boundary'));
  boundary.checked=true;
  const controls = element('div','office-picture-background-tools');
  const toleranceLabel = element('label');
  toleranceLabel.append(label('背景色容差','Background color tolerance'),threshold);
  const boundaryLabel = element('label');
  boundaryLabel.append(boundary,label('显示移除边界','Show removal boundary'));
  controls.append(toleranceLabel,boundaryLabel);
  const status = element('span','');
  status.setAttribute('role','status');
  const confirm = textButton(label('应用到图片','Apply to picture'),() => app.act(async () => {
    confirm.disabled=true;
    try {
      const target = pictureSurface(decoded.width,decoded.height);
      target.drawImage(decoded,0,0);
      const image=target.getImageData(0,0,decoded.width,decoded.height);
      const { mask,removed,remaining } = findBackground(image,Number(threshold.value));
      if (!removed || !remaining) throw new Error(label('当前容差没有分离背景和主体','This tolerance did not separate background from subject'));
      paintMask(image,mask,false);
      target.putImageData(image,0,0);
      signal.throwIfAborted();
      await apply(encodedPicture(target));
      finish();
    } finally { confirm.disabled=false }
  }),'check');
  const redraw = () => {
    const image = new ImageData(source.data.slice(),source.width,source.height);
    const { mask,removed,remaining } = findBackground(image,Number(threshold.value));
    paintMask(image,mask,boundary.checked);
    preview.putImageData(image,0,0);
    confirm.disabled=!removed || !remaining;
    status.textContent = removed && remaining ? label('预计移除背景','Estimated background removed') + ' ' +
      Math.round(removed/mask.length*100) + '%' : label('调整容差以分离主体','Adjust the tolerance to isolate the subject');
  };
  let pending=0;
  const queue = () => {
    cancelAnimationFrame(pending);
    pending=requestAnimationFrame(redraw);
  };
  threshold.addEventListener('input',queue);
  boundary.addEventListener('change',queue);
  signal.addEventListener('abort',finish,{once:true});
  dialog.addEventListener('close',() => {
    signal.removeEventListener('abort',finish);
    cancelAnimationFrame(pending);
    decoded.close();
    dialog.remove();
  },{ once:true });
  const footer = element('footer');
  footer.append(status,confirm);
  dialog.append(header,controls,viewport,footer);
  document.body.append(dialog);
  dialog.showModal();
  redraw();
}
