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
import { pdfOperation, type PdfEdit } from './pdf-edit.js';
import { decodeBase64 } from '@mokrew/workbench/ui/values';
import { canEmbedEditablePdfFont, inspectPdfFontEmbedding } from '@mokrew/contracts/pdf-font-embedding';
import type { PdfFontEmbeddingPermission } from '@mokrew/contracts/pdf-font-embedding';
import { button, element, field, textButton } from '@mokrew/workbench/ui/elements';
import type { Caption } from '@mokrew/workbench/ui/values';
import type { Fields } from '@mokrew/contracts/field-values';
import type { OfficeTools } from '@mokrew/document/ui/office-ribbon';
import type { OfficeFile } from '@mokrew/document/ui/office-workbench';

const permissionText: Record<PdfFontEmbeddingPermission, Caption> = {
  installable: ['允许可安装嵌入，可用于编辑并保存', 'Installable embedding allows editing and saving'],
  editable: ['允许可编辑嵌入，可用于编辑并保存', 'Editable embedding allows editing and saving'],
  'read-only': ['仅允许预览和打印，不能写入编辑副本', 'Preview and printing only. Editable embedding is unavailable.'],
  restricted: ['字体许可禁止嵌入，无法应用', 'The font license restricts embedding. Apply is disabled.'],
  'bitmap-only': ['仅允许嵌入位图，无法用作原生文字字体', 'The font only permits bitmap embedding. Native text editing is unavailable.'],
  unknown: ['字体缺少明确的嵌入许可，无法应用', 'The font has no verifiable embedding permission. Apply is disabled.'],
  unsupported: ['请选择静态 TrueType（.ttf）字体', 'Choose a static TrueType (.ttf) font.'],
};
let previewId = 0;

export function showPdfEmbeddedFont(tools: OfficeTools<PdfEdit>, file: OfficeFile, initial: string, target: Fields,original:string,
  measure?: (edit:Fields,signal:AbortSignal)=>Promise<{width:number;available:number;fits:boolean}>,
  inline?:{signal:AbortSignal;restore:()=>void}): void {
  const label = tools.label.bind(tools);
  const title = label(['用替换字体编辑', 'Edit with a replacement font']);
  const dialog = element('dialog', 'pdf-scan-preview pdf-embedded-font');
  dialog.setAttribute('aria-label', title);
  const header = element('header');
  header.append(element('strong', '', title), button(label(['关闭', 'Close']), () => dialog.close(), 'x'));
  const data = decodeBase64(file.base64);
  const permission = inspectPdfFontEmbedding(data);
  const allowed = canEmbedEditablePdfFont(permission);
  const status = element('p', 'muted', file.name + ' · ' + label(permissionText[permission]));
  status.setAttribute('role', 'status');
  const source=element('p','muted',[label(['原字体','Original font']),original || label(['未知','Unknown']),
    label(['仅替换所选原生文字','Replaces the selected native text'])].join(' · '));
  const width=element('p','pdf-replacement-font-width muted');
  width.setAttribute('aria-live','polite');
  const editor = element('textarea', 'pdf-embedded-font-input');
  const editLabel = label(['替换文字', 'Replacement text']);
  editor.rows = 2;
  editor.dir = 'auto';
  editor.maxLength = 4000;
  editor.value = initial;
  editor.disabled = !allowed;
  const preview = element('output', 'pdf-embedded-font-preview', initial);
  preview.dir = 'auto';
  preview.setAttribute('aria-label', label(['替换字体预览', 'Replacement font preview']));
  const footer = element('footer', 'pdf-clean-copy-footer');
  let composing = false, loaded = false, pending = false, closed = false;
  let face: FontFace | undefined;
  let measuring:AbortController|undefined, delay=0, fits=!measure;
  const missing=element('input','pdf-only-missing');
  const extend=element('input','pdf-extend-line');
  missing.type=extend.type='checkbox';
  const subset=field(label(['只为缺字使用同款本机字体','Use this local face for missing glyphs only']),missing);
  const grow=field(label(['允许向行尾空白处延长','Allow expansion into free space at the end of the line']),extend);
  grow.hidden=true;
  missing.disabled=!allowed;
  missing.addEventListener('change',()=>{
    grow.hidden=!missing.checked;
    extend.checked=false;
    refreshMetrics();
  });
  extend.addEventListener('change',refreshMetrics);
  const replacement=()=>({...target,operation:'replaceTextWithFont',
    replacement:{text:editor.value,fontBase64:file.base64,fitOriginal:Boolean(measure),
      ...(missing.checked ? {missingOnly:true,extendLine:extend.checked} : {})}});
  const apply = textButton(label(['应用替换字体', 'Apply replacement font']), () => {
    if (apply.disabled || composing || pending) return;
    pending = true;
    refresh();
    tools.app.act(async () => {
      try {
        await tools.dispatch(pdfOperation(replacement()));
        dialog.close();
      } finally {
        pending = false;
        refresh();
      }
    });
  }, 'check', 'primary-button');
  function refresh(): void {
    preview.value = editor.value;
    apply.disabled = !loaded || pending || composing || !editor.value.trim() || !fits;
  }
  function refreshMetrics():void {
    window.clearTimeout(delay);
    measuring?.abort();
    fits=!measure;
    refresh();
    if (!measure || !loaded || composing || !editor.value.trim()) { width.textContent=''; return }
    const controller=measuring=new AbortController();
    width.textContent=label(['正在核对替代字形…','Checking the replacement glyphs…']);
    delay=window.setTimeout(()=>{
      void measure(replacement(),controller.signal).then(result=>{
        if (controller.signal.aborted) return;
        fits=result.fits;
        width.dataset.fits=String(fits);
        const sizes=Number(result.width.toFixed(2))+' / '+Number(result.available.toFixed(2))+' pt';
        width.textContent=sizes+(fits ? extend.checked && result.width>result.available+.01
          ? ' · '+label(['已核对行尾空间','Line-end clearance checked']) : '' : ' · '+label(['超出原选区宽度，请缩短替换文字或扩大选区。',
          'The replacement exceeds the original width. Shorten it or select a wider range.']));
        refresh();
      }).catch((error: unknown) =>{
        if (controller.signal.aborted) return;
        width.dataset.fits='false';
        width.textContent=error instanceof Error ? error.message : String(error);
      });
    },140);
  }
  editor.addEventListener('input', refreshMetrics);
  editor.addEventListener('compositionstart', () => { composing = true; refresh(); });
  editor.addEventListener('compositionend', () => { composing = false; refreshMetrics(); });
  dialog.addEventListener('cancel', event => { if (composing || pending) event.preventDefault(); });
  const closeOnAbort=()=>dialog.close();
  inline?.signal.addEventListener('abort',closeOnAbort,{once:true});
  dialog.addEventListener('close', () => {
    inline?.signal.removeEventListener('abort',closeOnAbort);
    if(inline && !inline.signal.aborted)inline.restore();
    closed = true;
    window.clearTimeout(delay);
    measuring?.abort();
    if (face) document.fonts.delete(face);
    dialog.remove();
  }, { once: true });
  footer.append(apply);
  dialog.append(header, source,status,field(editLabel, editor),...(measure?[subset,grow]:[]),preview,width,footer);
  refresh();
  document.body.append(dialog);
  dialog.showModal();
  if (!allowed) return;
  editor.focus();
  editor.select();
  const family = 'MokrewPdfFontPreview' + ++previewId;
  face = new FontFace(family, data);
  void face.load().then(font => {
    if (closed) return;
    document.fonts.add(font);
    preview.style.fontFamily = family;
    loaded = true;
    refreshMetrics();
  }, () => {
    if (!closed) status.textContent = label(['无法读取字体预览', 'The font preview could not be loaded']);
  });
}
