import { canEmbedEditablePdfFont, inspectPdfFontEmbedding } from '@mokrew/contracts/pdf-font-embedding';
import type { PdfFontEmbeddingPermission } from '@mokrew/contracts/pdf-font-embedding';
import { button, element, field, textButton } from './dom.js';
import type { Caption, Fields, OfficeTools } from './office-ribbon.js';
import type { OfficeFile } from './office-workbench.js';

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

export function showPdfEmbeddedFont(tools: OfficeTools, file: OfficeFile, initial: string, target: Fields): void {
  const label = tools.label.bind(tools);
  const title = label(['用替换字体编辑', 'Edit with a replacement font']);
  const dialog = element('dialog', 'pdf-scan-preview pdf-embedded-font');
  dialog.setAttribute('aria-label', title);
  const header = element('header');
  header.append(element('strong', '', title), button(label(['关闭', 'Close']), () => dialog.close(), 'x'));
  const data = Uint8Array.from(atob(file.base64), char => char.charCodeAt(0));
  const permission = inspectPdfFontEmbedding(data);
  const allowed = canEmbedEditablePdfFont(permission);
  const status = element('p', 'muted', file.name + ' · ' + label(permissionText[permission]));
  status.setAttribute('role', 'status');
  const editor = element('textarea', 'pdf-embedded-font-input');
  const editLabel = label(['替换文字', 'Replacement text']);
  editor.rows = 2;
  editor.maxLength = 4000;
  editor.value = initial;
  editor.disabled = !allowed;
  const preview = element('output', 'pdf-embedded-font-preview', initial);
  preview.setAttribute('aria-label', label(['替换字体预览', 'Replacement font preview']));
  const footer = element('footer', 'pdf-clean-copy-footer');
  let composing = false, loaded = false, pending = false, closed = false;
  let face: FontFace | undefined;
  const apply = textButton(label(['应用替换字体', 'Apply replacement font']), () => {
    if (apply.disabled || composing || pending) return;
    pending = true;
    refresh();
    tools.app.act(async () => {
      try {
        await tools.dispatch({ ...target, operation:'replaceTextWithFont', replacement:{text:editor.value, fontBase64:file.base64} });
        dialog.close();
      } finally {
        pending = false;
        refresh();
      }
    });
  }, 'check', 'primary-button');
  function refresh(): void {
    preview.value = editor.value;
    apply.disabled = !loaded || pending || composing || !editor.value.trim();
  }
  editor.addEventListener('input', refresh);
  editor.addEventListener('compositionstart', () => { composing = true; refresh(); });
  editor.addEventListener('compositionend', () => { composing = false; refresh(); });
  dialog.addEventListener('cancel', event => { if (composing || pending) event.preventDefault(); });
  dialog.addEventListener('close', () => {
    closed = true;
    if (face) document.fonts.delete(face);
    dialog.remove();
  }, { once: true });
  footer.append(apply);
  dialog.append(header, status, field(editLabel, editor), preview, footer);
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
    refresh();
  }, () => {
    if (!closed) status.textContent = label(['无法读取字体预览', 'The font preview could not be loaded']);
  });
}
