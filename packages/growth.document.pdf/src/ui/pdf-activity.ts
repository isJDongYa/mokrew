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
import { object as obj, records as list } from '@mokrew/contracts/field-values';
import { button, element } from '@mokrew/workbench/ui/elements';
import { officeLabel, type Caption } from '@mokrew/workbench/ui/values';
import { pdfRedactedCopyProof } from './office-pdf-redaction.js';
import type { PdfSession, PdfEditing } from './pdf-workspace.js';

export type ActivityControls = {
  quickSave: HTMLButtonElement;
  sourceStatus: HTMLElement;
  mode: HTMLButtonElement;
  switchMode(preservePosition?: boolean): Promise<void>;
};

export function createPdfActivity(session:PdfSession, controls:ActivityControls, editing:PdfEditing) {
  const {app, tab, selectionStatus, documentRoot} = session;
  const {mode, quickSave, sourceStatus} = controls;
  const {files, output, tools, navigation, find} = editing;
  const local = (caption:Caption) => officeLabel(app,caption);
  const dirtyStatus = element('span', 'pdf-dirty-status');
  const pdfCopyVerification=element('span','pdf-copy-verification');
  const verifyPdfCopy=button(local(['核验脱敏副本','Verify redacted copy']),()=>app.act(checkPdfRedactedCopy),'badge-check');
  pdfCopyVerification.setAttribute('role','status');
  pdfCopyVerification.hidden=verifyPdfCopy.hidden=true;
  let copyVerification: {revision:number;state:'verified'|'mismatch'|'partial'} | undefined;
  dirtyStatus.hidden = selectionStatus.hidden = true;
  dirtyStatus.setAttribute('role', 'status');
  selectionStatus.setAttribute('role', 'status');
  sourceStatus.before(selectionStatus, dirtyStatus, verifyPdfCopy, pdfCopyVerification);
  let saving = false;

  function paintSave() {
    const {document, draftDirty} = session;
    if (!document || session.lifetime.aborted) return;
    dirtyStatus.hidden=!draftDirty && !document.dirty && !saving;
    app.markTabDirty(tab,document.dirty || draftDirty);
    const draft=local(['输入待提交','Uncommitted input']);
    const unsaved=local(['未保存','Unsaved']);
    const status=saving ? local(['正在保存…','Saving…']) : document.dirty ? unsaved : '';
    const caption=[draftDirty ? draft : '',status].filter(Boolean).join(' · ');
    if (dirtyStatus.textContent!==caption) dirtyStatus.textContent=caption;
    quickSave.disabled=saving;
    quickSave.setAttribute('aria-busy',String(saving));
  }

  function draftChanged(dirty:boolean) {
    if (session.draftDirty === dirty) return;
    session.draftDirty = dirty;
    paintSave();
  }
  async function save(persist:()=>Promise<void>) {
    if (saving) return;
    saving = true;
    paintSave();
    try { await persist() }
    finally { saving = false; paintSave() }
  }

  function paintPdfCopyVerification():void {
    const {document} = session;
    const known=document && !document.dirty && pdfRedactedCopyProof(app,document.name);
    verifyPdfCopy.hidden=pdfCopyVerification.hidden=!known;
    if (!known) return;
    const state=copyVerification?.revision===document?.revision ? copyVerification?.state ?? 'pending' : 'pending';
    pdfCopyVerification.dataset.pdfCopyVerification=state;
    pdfCopyVerification.title=local(['重开后逐页核对实际渲染、可检索和复制的文字、OCR、隐藏图层、图像和路径。','Checks rendered pages, searchable and copyable text, OCR, hidden layers, images and paths after reopening.']);
    pdfCopyVerification.textContent=state==='verified' ? local(['已核验实际副本','Reopened copy verified'])
      : state==='partial' ? local(['有范围未通过内容核验','Some regions failed content verification'])
      : state==='mismatch' ? local(['当前文件与导出的副本不一致','This file differs from the exported copy'])
        : local(['待核验','Verification pending']);
  }
  async function checkPdfRedactedCopy():Promise<void> {
    const {document:state, signal} = session;
    const known=state && pdfRedactedCopyProof(app,state.name);
    if (!state || !known || state.dirty || !signal) return;
    verifyPdfCopy.disabled=true;
    try {
      const {content,document:loaded}=await session.read({view:'redacted-copy-verification',digest:known.digest,checks:known.checks},signal);
      signal.throwIfAborted();
      if (state.id!==loaded.id || state.id!==session.document?.id || state.revision!==loaded.revision || state.revision!==session.document.revision) return;
      const matches=content.matches===true && content.revisions===1 && content.pages===known.pageCount && content.pendingMarks===known.pendingMarks;
      copyVerification={revision:state.revision,state:matches ? content.contentMatches===true ? 'verified':'partial' : 'mismatch'};
      paintPdfCopyVerification();
    } catch (error) {
      if (session.document?.id===state.id && session.document.revision===state.revision && !signal.aborted) {
        copyVerification={revision:state.revision,state:'partial'};
        paintPdfCopyVerification();
      }
      throw error;
    } finally { verifyPdfCopy.disabled=false }
  }

  function sourceNotice(state:NonNullable<PdfSession['document']>) {
    switch (state.pdfSourceChange) {
      case 'replaced': return local(['同名 PDF 已替换，当前编辑仍保留','PDF replaced at the same path. Your edits are retained.']);
      case 'companion-missing': return local(['PDF 配套交叉引用文件已移除，请恢复原文件','The PDF cross-reference file is missing. Restore the original file.']);
      case 'companion-changed': return local(['PDF 配套交叉引用文件已更改，请恢复或重新打开','The PDF cross-reference file changed. Restore it or reopen the PDF.']);
    }
    return undefined;
  }

  async function startEditing(source:NonNullable<PdfSession['document']>, preservePosition=false) {
    await controls.switchMode(preservePosition);
    const current = session.document;
    return !session.lifetime.aborted && current?.mode === 'edit' && current.id === source.id
      && current.version === source.version && current.cursor === source.cursor;
  }
  const pdfEditContent=button(local(['编辑内容','Edit content']),()=>app.act(async()=>{
    const {document, snapshot} = session;
    if (document?.mode !== 'read') return;
    if(mode.disabled || tab.readOnly || snapshot.pdfLegacyPageReorderOnly===true || obj(snapshot.pdfAccess).modify===false
      || snapshot.pdfCertifiedAnnotationsOnly===true) {
      app.alert(mode.title || local(['当前文档不允许修改正文。','This file does not permit editing content.']));
      return;
    }
    const selection=session.reader?.readingTarget();
    if (!await startEditing(document, true)) return;
    session.activate('edit');
    if (selection) session.reader?.editReadingTarget(selection);
    else documentRoot.focus({preventScroll:true});
  }),undefined,'pdf-start-edit');
  pdfEditContent.addEventListener('mousedown',event=>event.preventDefault());
  const pdfPrintButton = button(app.tr('printPreview'), () => app.act(files.print), 'printer');
  const pdfProcessScreen = button(local(['过程色色版预览', 'Process plate preview']), () => output.production.processScreenProof(), 'grid-3x3');
  const pdfProtectionButton = button(local(['PDF 保护设置', 'PDF protection settings']), () => app.act(files.protection), 'lock');
  const pdfCleanupImpact = button(local(['检查清理影响', 'Inspect cleanup impact']), () => app.act(output.copies.cleanCopy), 'shield-alert');
  const pdfCompareButton = button(local(['比对 PDF', 'Compare PDFs']), files.compare, 'files');
  const pdfMediaButton = button(local(['媒体与印刷批注', 'Media and print annotations']), () => files.media(), 'list-checks');

  function sync(editable:boolean) {
    const {snapshot} = session;
    const access = obj(snapshot.pdfAccess);
    const pageOrderOnly = snapshot.pdfLegacyPageReorderOnly === true;
    if (mode.dataset.pageOrderOnly !== String(pageOrderOnly)) {
      mode.dataset.pageOrderOnly = String(pageOrderOnly);
      delete mode.dataset.selected;
    }
    const signedPdf = snapshot.pdfReadOnly === 'signed';
    mode.disabled = signedPdf || obj(snapshot.metadata).encrypted === true && snapshot.pdfWritableProtected !== true && !pageOrderOnly;
    if (signedPdf) mode.title = local([
      '已签名 PDF 以只读方式打开。修改正文可能超出签名允许的范围，请在“数字签名”中查看签署权限和覆盖的修订。',
      'This signed PDF opens read-only. Editing its content could exceed the permitted changes. See Digital signatures for permissions and signed revisions.',
    ]);
    else if (pageOrderOnly) mode.title = local(['此加密 PDF 允许重新排列页面', 'This protected PDF allows page reordering']);
    else if (snapshot.pdfCertifiedFill) mode.title = local(['认证签名仅支持填写已核验的复选框，保存时追加修订','Verified checkboxes only. Save appends a revision.']);
    else if (snapshot.pdfCertifiedAnnotationsOnly === true) mode.title = local(['认证签名仅允许编辑批注', 'The certification permits annotation editing']);
    else if (mode.disabled) mode.title=local(['当前 PDF 凭据未授权编辑。','The current PDF credentials do not permit editing.']);
    else mode.removeAttribute('title');
    mode.toggleAttribute('data-explain-disabled',mode.disabled && Boolean(mode.title));
    if (mode.disabled && mode.title) mode.setAttribute('aria-description',mode.title);
    else mode.removeAttribute('aria-description');
    pdfPrintButton.disabled = access.print === false;
    pdfCompareButton.disabled = access.copy === false;
    find.editable(editable && !pageOrderOnly && access.modify !== false && access.copy !== false);
    tools.syncStatus();
    paintSave();
    paintPdfCopyVerification();
    const label = !editable && pageOrderOnly ? local(['页面排序', 'Reorder pages']) : undefined;
    return {label, icon: pageOrderOnly ? 'list-ordered' : undefined, hint: mode.disabled && mode.title || label};
  }

  function readingTools() {
    const {snapshot} = session;
    return [pdfEditContent, ...navigation.controls('thumbnails'), ...navigation.controls('bookmarks'), pdfPrintButton,
      ...(output.production.hasProcessScreen() ? [pdfProcessScreen] : []), pdfCompareButton, pdfProtectionButton,
      ...(snapshot.pdfReadOnly === 'signed' ? [pdfCleanupImpact] : []), ...navigation.controls('attachments'),
      ...(list(snapshot.annotationIndex).some(annotation => annotation.specialized) ? [pdfMediaButton] : []),
      ...navigation.controls('layers')];
  }
  return {sync, save, draftChanged, sourceNotice, startEditing, readingTools};
}
