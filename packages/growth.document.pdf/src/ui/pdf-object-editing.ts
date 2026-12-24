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
import { pdfOperation, projectedPdfEdit, pdfId, readPdfTarget, type PdfEdit, type PdfOperationInput } from './pdf-edit.js';
import { numeric, object, records, stringValue, type Fields } from '@mokrew/contracts/field-values';
import { captureDocumentRevision } from '@mokrew/document/ui/document-output';
import type { OfficeView } from '@mokrew/document/ui/office-workbench';
import { button } from '@mokrew/workbench/ui/elements';
import { officeLabel, type Caption } from '@mokrew/workbench/ui/values';
import { createPdfContextMenu, type MenuHost } from './pdf-context-menu.js';
import { showPdfFieldEditor } from './pdf-field-editor.js';
import { showPdfImageReplacement, type PdfImageFit } from './pdf-image-replacement.js';
import { pdfObjectProperties } from './pdf-object-properties.js';
import type { PdfOutputHost } from './pdf-output.js';
import type { mountPdfReader } from './pdf-reader.js';
import { samePdfEditorNode, type PdfSelection } from './pdf-selection.js';

type Reader = ReturnType<typeof mountPdfReader>;
type ObjectHost = PdfOutputHost & MenuHost & {
  readonly document?: { mode: 'read' | 'edit' } | undefined;
  readonly reader?: Reader | undefined;
  readonly selection: PdfSelection;
  runCommand(tab:string, command:string): void;
  choose: OfficeView['file'];
  select(pick: PdfSelection): void;
  apply(edit: PdfEdit): Promise<void>;
  reveal(): void;
  refresh(): void;
};

export function createPdfObjectEditing(host: ObjectHost, mode: { readonly filling: boolean }) {
  const { app, documentRoot } = host;
  const local = (caption: Caption) => officeLabel(app, caption);
  const editable = () => host.document?.mode === 'edit' && !host.lifetime.aborted;
  const canModify = () => editable() && object(host.snapshot.pdfAccess).modify !== false
    && host.snapshot.pdfCertifiedAnnotationsOnly !== true && host.snapshot.pdfLegacyPageReorderOnly !== true;
  const canDesign = () => canModify() && !mode.filling && object(host.snapshot.pdfAccess).form !== false;
  const changed = () => new Error(local(['PDF 已修改，请重新选择要设置的对象','The PDF changed. Select the object again.']));
  let focus: { owner: string; revision: number; field: Element; label: string } | undefined;

  // A property loses focus between pointerdown and pointerup. Keep the current
  // page alive until its picker has consumed the gesture, even on a fast save.
  let picking: { settled: Promise<void>; cancel(): void } | undefined;
  documentRoot.addEventListener('pointerdown', event => {
    if (event.button !== 0 || !event.isPrimary) return;
    picking?.cancel();
    const view = documentRoot.ownerDocument.defaultView;
    if (!view || !(event.target instanceof Element) || !event.target.closest('.pdf-stage') ||
      !documentRoot.ownerDocument.activeElement?.closest('.pdf-object-properties')) return;
    const controller = new AbortController();
    const signal = AbortSignal.any([controller.signal, host.lifetime, ...(host.signal ? [host.signal] : [])]);
    if (signal.aborted) return;
    const { promise, resolve } = Promise.withResolvers<void>();
    const pick = picking = {settled:promise, cancel:()=>controller.abort()};
    signal.addEventListener('abort', () => {
      if (picking === pick) picking = undefined;
      resolve();
    }, {once:true});
    const release = (end: PointerEvent) => {
      if (end.pointerId === event.pointerId) view.setTimeout(pick.cancel, 0);
    };
    view.addEventListener('pointerup', release, {capture:true, signal});
    view.addEventListener('pointercancel', release, {capture:true, signal});
    view.addEventListener('blur', pick.cancel, {signal});
  }, {capture:true, signal:host.lifetime});

  // An inline commit can advance the AST. Only a whole-run style edit may be
  // rebound to the same native text object after the commit.
  async function applyProperty(edit: Fields, revision: number, selection: PdfSelection) {
    const gesture = picking;
    if (gesture) {
      const source = captureDocumentRevision(host, changed().message);
      await gesture.settled;
      source.check();
    }
    const active = gesture ? null : documentRoot.ownerDocument.activeElement;
    const label = active?.closest('.pdf-object-properties') && active.getAttribute('aria-label');
    const owner = host.document?.id;
    const inline = host.reader?.hasTextEdit();
    if (inline) await host.reader?.commitTextEdit();
    const source = host.document;
    if (!source || source.id !== owner || !editable()) throw changed();
    if (source.revision !== revision) {
      if (!inline || edit.operation !== 'setTextStyle' || selection.textRange) throw changed();
      const state = captureDocumentRevision(host, changed().message);
      const result = await host.read({ page: selection.page }, state.signal);
      state.check(result.document);
      const page = records(result.content.pages)[0];
      const selected = records(page?.textItems).find(run => samePdfEditorNode(edit.target, run.editTarget));
      if (!selected || typeof selected.text !== 'string' || !editable()) throw changed();
      edit = { ...edit, target: selected.editTarget, end: selected.text.length };
    }
    const pending = active && label ? { owner: source.id, revision: source.revision, field: active, label } : undefined;
    focus = pending;
    try { await host.apply(projectedPdfEdit(edit)) }
    catch (error) { if (focus === pending) focus = undefined; throw error }
    if (pending && focus === pending) {
      if (host.document?.revision === pending.revision || host.document?.id !== pending.owner) focus = undefined;
      else host.refresh();
    }
  }

  function shouldRestore(active: Element | null, reselecting: boolean) {
    if (focus && (host.document?.id !== focus.owner || active !== focus.field && active !== documentRoot.ownerDocument.body)) {
      focus = undefined;
    }
    return !!focus && host.document?.revision !== focus.revision && !reselecting;
  }

  function properties(inspector: HTMLElement, restore: boolean) {
    const { snapshot, selection, document } = host;
    if (!document || !editable() || snapshot.pdfLegacyPageReorderOnly || snapshot.pdfCertifiedAnnotationsOnly) return;
    const { revision } = document;
    const controls = pdfObjectProperties(app, selection, edit => applyProperty(edit, revision, selection),
      numeric(records(snapshot.pageSizes)[selection.page - 1]?.userUnit) || 1, canModify() ? replaceImage : undefined);
    if (!controls) return;
    if (selection.field) controls.append(button(local(['完整字段属性','Full field properties']), fieldProperties, 'sliders-horizontal'));
    inspector.append(controls);
    if (restore && focus) {
      const { label } = focus;
      focus = undefined;
      controls.querySelector<HTMLElement>(`[aria-label="${CSS.escape(label)}"]`)?.focus({ preventScroll: true });
    }
  }

  function fieldProperties() {
    const { document, selection, signal } = host;
    if (!document || !editable() || !signal || !selection.field || mode.filling) return;
    const { revision } = document;
    showPdfFieldEditor(app, selection, records(host.snapshot.formFields), canDesign(), signal,
      edit => applyProperty(edit, revision, selection));
  }

  function replaceImage(anchor: HTMLElement, page: number, image: Fields) {
    const target = image.editTarget ?? image.replacementTarget;
    if (!canModify() || !host.document || typeof image.name !== 'string' || !Object.keys(object(target)).length) return;
    const stale = local(['页面或选区已变化，请重新选择图片。','The page or selection changed. Select the image again.']);
    const version = captureDocumentRevision(host, stale);
    const name = host.document.name;
    const selected = () => {
      const next = host.selection.image;
      return canModify() && host.page === page && host.selection.page === page && next?.name === image.name
        && (next === image || samePdfEditorNode(target, next?.editTarget ?? next?.replacementTarget))
        && (!image.occurrenceId || next?.occurrenceId === image.occurrenceId);
    };
    if (!selected()) return app.alert(stale);
    function check() {
      version.check();
      if (!selected()) throw new Error(stale);
    }
    host.choose(['替换选中的图片实例','Replace the selected image instance'], anchor, ['png','jpeg','jpg'], async file => {
      check();
      const edit = (fit: PdfImageFit) => ({ operation: 'replaceImageOccurrence', pageNumber: page, imageName: image.name,
        target, mimeType: file.mime, dataBase64: file.base64, fit });
      showPdfImageReplacement(app, anchor, file, name, page, version.signal, async (fit, cancel) => {
        check();
        const response = await host.read({ view: 'image-replacement-preview', page, edit: edit(fit) }, cancel);
        version.check(response.document);
        if (!selected()) throw new Error(stale);
        return stringValue(response.content.image);
      }, async fit => {
        check();
        await host.apply(pdfOperation(edit(fit)));
      });
    });
  }

  function cropImage(page: number, image: Fields) {
    app.popups.closeAll();
    if (!canModify()) return;
    const selected = { pageNumber: page, imageName: pdfId(image.name), target: readPdfTarget(image.editTarget) };
    const version = captureDocumentRevision(host, changed().message);
    const opened = host.reader?.beginImageCrop(page, image, async (crop, move) => {
      version.check();
      if (!canModify()) throw changed();
      const clip: PdfOperationInput = { operation: 'setImageCrop', ...selected, ...crop };
      await host.apply(move ? { operation: 'batch', edits: [{ operation: 'setImagePlacement', ...selected, ...move }, clip] } : clip);
    });
    if (!opened) app.alert(local(['当前图片尚未完成渲染或无法在页上裁剪。','This image is still rendering or does not support cropping on the page.']));
  }

  const openContext = createPdfContextMenu({
    host, select: host.select, runCommand: host.runCommand, cropImage,
    replaceImage: (page, image) => replaceImage(documentRoot, page, image),
    properties(field) {
      host.reveal();
      if (field) fieldProperties();
    },
  });
  return { openContext, shouldRestore, properties, fieldProperties, replaceImage, cropImage };
}
