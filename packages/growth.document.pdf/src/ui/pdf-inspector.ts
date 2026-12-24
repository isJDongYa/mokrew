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
import { pdfOperation, projectedPdfEdit } from './pdf-edit.js';
import { readScanPreview, readScanPrepared, readScanExport, readOcrLanguages, readOcrResult, readOcrDrop } from './pdf-responses.js';
import { omitUndefined, setOptionalField, optionalField, isList, numeric as number, object as obj, records as list, stringValue as text } from '@mokrew/contracts/field-values';
import { officeLabel, type Caption } from '@mokrew/workbench/ui/values';
import { mountPdfFormFields, orderPdfFormFields } from './pdf-form-controls.js';
import { mountPdfObjectPanel } from './pdf-object-panel.js';
import { mountPdfReview, type PdfReviewDisplay } from './pdf-review-panel.js';
import { createPdfOcrPanel, type PdfOcrBox } from './pdf-ocr-panel.js';
import { createPdfScanPanel } from './pdf-scan-panel.js';
import { pdfSelectionCaption } from './pdf-selection.js';
import type { createPdfObjectEditing } from './pdf-object-editing.js';
import type { createPdfContentEditing } from './pdf-content-editing.js';
import type { createPdfOutput } from './pdf-output.js';
import type { createPdfEditHistory } from './pdf-edit-history.js';
import type { createPdfTools } from './pdf-tools.js';
import type { PdfSession } from './pdf-workspace.js';

type Section = 'properties' | 'objects' | 'review' | 'ocr' | 'scan';
export type InspectorPane = {
  inspector: HTMLElement;
  properties: HTMLElement;
  propertiesTitle: HTMLElement;
  download(id:string, name:string): Promise<void>;
  load(): Promise<void>;
};
type Editing = {
  tools: ReturnType<typeof createPdfTools>;
  objects: ReturnType<typeof createPdfObjectEditing>;
  content: ReturnType<typeof createPdfContentEditing>;
  output: ReturnType<typeof createPdfOutput>;
  edits: ReturnType<typeof createPdfEditHistory>;
  expanded: Set<string>;
};

export function createPdfInspector(session: PdfSession, pane: InspectorPane, editing: Editing) {
  const {app, documentRoot} = session;
  const {inspector, properties, propertiesTitle} = pane;
  const {tools, objects, content, output, edits, expanded} = editing;
  const local = (caption: Caption) => officeLabel(app, caption);
  const selected = new Set<string>();
  const display: PdfReviewDisplay = {query:'', order:'page'};
  let section: Section = 'properties';
  let formRevision: string | undefined;
  let authorFilter = '';
  let hidden = false;
  let clips = false;
  let scan: ReturnType<typeof createPdfScanPanel> | undefined;
  let ocr: ReturnType<typeof createPdfOcrPanel> | undefined;

  function render(property: (name: Caption, value: string) => void) {
    const {document, selection, snapshot, page, reader} = session;
    if (!document || properties.hidden) return;
    const active = inspector.ownerDocument.activeElement;
    const revisionKey = document.id + ':' + document.revision;
    const restoreProperty = objects.shouldRestore(active, Boolean(edits.pending.target));
    // A committed choice retains focus across undo and redo while its value follows the AST.
    const refreshChoice = active instanceof HTMLSelectElement && inspector.contains(active)
      && active.closest('.office-form-row') && formRevision !== revisionKey ? active.getAttribute('aria-label') : undefined;
    if (active instanceof HTMLElement && inspector.contains(active) && !restoreProperty && !refreshChoice) return;
    if (section === 'review') {
      if (inspector.querySelector('[data-pdf-review-menu-open]')) return;
      // A modal reply owns focus outside the inspector. Keep its anchor until the revision changes.
      const reply = inspector.querySelector<HTMLElement>('[data-pdf-review-reply]');
      if (reply && document.mode==='edit' && reply.dataset.pdfReviewReply === revisionKey) return;
    }
    const heading = propertiesTitle.querySelector('span');
    if (heading) heading.textContent = local(section === 'ocr' ? ['扫描识别', 'Scan recognition']
      : section === 'scan' ? ['扫描校正', 'Correct scan'] : ['属性', 'Properties']);
    inspector.replaceChildren();
    property(['文件', 'File'], document.name);
    if (section === 'objects' && document.mode==='edit' && reader) {
      const focused = active instanceof HTMLElement ? active.dataset.pdfObjectKey : undefined;
      mountPdfObjectPanel(app,inspector,{
        page,total:number(snapshot.pageCount),objects:reader.objects(page),...optionalField('current', reader.objectKey()),clips,
        jump:page=>session.reader?.jump(page),select:key=>{
          session.activate('edit');
          if (tools.mode.linkEditing) tools.linkEditing(false);
          session.reader?.refreshTool();
          session.reader?.locateObject(session.page,key);
        },
        toggleClips:()=>{
          clips=!clips;
          session.reader?.updateObjectClipOutline();
          session.refresh();
        },
        close:()=>open('properties'),
      });
      if (focused) {
        Array.from(inspector.querySelectorAll<HTMLElement>('[data-pdf-object-key]'))
          .find(row=>row.dataset.pdfObjectKey===focused)?.focus({preventScroll:true});
      }
      return;
    }
    if (section === 'scan' && scan) {
      inspector.append(scan.root);
      scan.update();
      return;
    }
    if (section === 'ocr' && ocr) {
      inspector.append(ocr.root);
      ocr.update();
      return;
    }
    property(['页面', 'Page'], String(page));
    const caption = pdfSelectionCaption(selection);
    if (caption) property(['当前选区', 'Current selection'], local(caption));
    const picked = selection.field ?? selection.annotation ?? selection.text ?? selection.image;
    if (picked) {
      property(['对象内容', 'Object content'], text(picked.alternateName ?? picked.name ?? picked.contents ?? picked.text));
      property(['对象类型', 'Object type'], text(picked.subtype ?? picked.type));
      if (typeof picked.value === 'string') property(['字段值', 'Field value'], picked.value);
      if (selection.box) {
        const { x, y, width, height } = selection.box;
        property(['范围（页面单位）', 'Bounds (page units)'], [x, y, width, height].map(value => Number(value.toFixed(2))).join(' · '));
      }
    }
    objects.properties(inspector, restoreProperty);
    if (section === 'review') {
      mountPdfReview(app, inspector, list(snapshot.annotationIndex), text(selection.annotation?.id), authorFilter, author => {
        authorFilter = author;
        session.refresh();
        session.scheduleRibbon();
      },session.showReviewAnnotation,pane.download,expanded,session.refresh,display,
      {hidden,toggle:toggleReview,excerpt:item=>session.reader?.markupExcerpt(item)},
      document.mode==='edit' && snapshot.pdfCertifiedAnnotationsOnly!==true && obj(snapshot.pdfAccess).annotate!==false ? {
        revisionKey,
        selection:selected,
        changed:()=>session.reader?.refreshAnnotationBatch(),
        async apply(edits) {
          if (!edits.length) return;
          // The button may be removed when the selection changes. Move focus
          // before rebuilding the list so the inspector can render the new AST.
          if (inspector.querySelector('.pdf-review-batch :focus')) documentRoot.focus({preventScroll:true});
          await session.pending;
          await tools.applyEdits(edits);
          if (edits[0]?.operation==='deleteAnnotation' || edits[0]?.operation==='setAnnotationFlags') {
            selected.clear();
            session.reader?.refreshAnnotationBatch();
            session.refresh();
          }
        },
      } : undefined);
    } else {
      for (const annotation of session.reader?.annotations(page) ?? list(list(snapshot.pages).find(item => item.pageNumber === page)?.annotations)) {
        property(['批注', 'Annotation'], text(annotation.contents ?? annotation.text));
      }
      const allowed=obj(snapshot.pdfCertifiedFill).fields;
      const fields=list(snapshot.formFields).filter(field=>!isList(allowed) || allowed.includes(field.name));
      formRevision = revisionKey;
      mountPdfFormFields(app, inspector, orderPdfFormFields(fields, list(snapshot.annotationTabOrders)), session.fillField);
      if (refreshChoice) inspector.querySelector<HTMLSelectElement>(
        '.office-form-row select[aria-label="' + CSS.escape(refreshChoice) + '"]')?.focus({preventScroll:true});
    }
  }

  function suspend() {
    if (section === 'ocr') {
      ocr?.stop();
      session.reader?.clearOcrRegion();
    }
  }
  function selectedRegion(): PdfOcrBox | undefined {
    const {selectedArea, box} = session.selection;
    if (selectedArea && box) return [box.x, box.y, box.x + box.width, box.y + box.height];
    return undefined;
  }
  function open(next: Section) {
    app.popups.closeAll();
    const focused = inspector.ownerDocument.activeElement;
    if (focused instanceof HTMLElement && inspector.contains(focused)) focused.blur();
    if (next !== 'ocr') suspend();
    section = next;
    clips = false;
    session.reader?.updateObjectClipOutline();
    if (section !== 'review') {
      selected.clear();
      session.reader?.refreshAnnotationBatch();
    }
    if (section === 'scan') scan ??= createPdfScanPanel(app, {
      selection: () => {
        const region = session.selection.page === session.page ? selectedRegion() : undefined;
        const image = session.selection.page === session.page ? text(session.selection.image?.resourceId) : '';
        return omitUndefined({ page: session.page, total: number(session.snapshot.pageCount), pages: session.selectedPages(), region, image: image || undefined });
      },
      revision: () => session.document?.revision ?? -1,
      preview: async (source, filter, signal) => {
        const result = await session.read({ view: 'scan-preview', page: source.page, region: source.region, image: source.image, filter }, signal);
        if (result.document.revision !== session.document?.revision || result.document.mode !== 'edit') {
          throw new Error(local(['PDF 已修改，请重新预览校正', 'The PDF changed. Preview the correction again.']));
        }
        return readScanPreview(result.content);
      },
      prepare: async (source, filter, signal) =>
        readScanPrepared((await session.read({ view: 'scan-prepare', page: source.page, region: source.region, image: source.image, filter }, signal)).content),
      apply: async (commands, revision) => {
        const state = await session.status(session.lifetime);
        if (revision !== state.revision || revision !== session.document?.revision || state.mode !== 'edit') {
          throw new Error(local(['PDF 已修改，请重新预览或应用校正', 'The PDF changed. Preview or apply the correction again.']));
        }
        await session.apply({operation:'batch',edits:commands.map(pdfOperation)});
      },
      pageOutput:output.images,
      export: async (pageNumbers, imageGrouping, template, signal) =>
        readScanExport((await session.read({ view: 'scan-export', pageNumbers, mode:'original', imageGrouping, template }, signal)).content),
    });
    if (section === 'ocr') ocr ??= createPdfOcrPanel(app, {
      selectRegion:()=>session.reader?.selectOcrRegion((page,[x,y,right,top])=>{
        session.select({page,selectedArea:true,box:{x,y,width:right-x,height:top-y}});
        ocr?.update();
      }),
      selection: () => {
        const region = selectedRegion();
        return omitUndefined({ page:region ? session.selection.page : session.page,total:number(session.snapshot.pageCount),region,name:session.document?.name });
      },
      revision: () => session.document?.revision ?? -1,
      languages: async signal => readOcrLanguages((await session.read({ view: 'ocr-languages' }, signal)).content),
      recognize: async (page, languages, signal, region, preprocess) =>
        readOcrResult((await session.read({ view: 'ocr', page, languages, preprocess, ...(region ? { region } : {}) }, signal)).content),
      drop:async (page,candidateId,lineId,revision,signal)=>{
        const result=await session.read({view:'ocr-drop-candidate',page,candidateId,lineId},signal);
        if(revision!==result.document.revision || revision!==session.document?.revision)
          throw new Error(local(['PDF 已修改，请重新识别。','The PDF changed. Run recognition again.']));
        return readOcrDrop(result.content);
      },
      locate: (page,bounds,lowConfidence,overlaps) => session.reader?.showOcrRegion(page,bounds,lowConfidence,overlaps),
      clearRegion:()=>session.reader?.clearOcrRegion(),
      preview:async (item,revision,editable,signal)=>{
        const edit=editable ? await content.prepareOcr({pages:[item]},revision,signal)
          : {operation:'writeOcrTextLayer',pages:[item]};
        const result=await session.read({view:'ocr-write-preview',page:item.pageNumber,edit},signal);
        if(revision!==result.document.revision||revision!==session.document?.revision)throw new Error(local(['请重新识别。','Run recognition again.']));
        return text(result.content.image);
      },
      write: async (pages, revision, editable, signal) => {
        if (editable) {
          await session.apply(projectedPdfEdit(await content.prepareOcr({pages},revision,signal)));
          return;
        }
        const state = await session.status(signal);
        signal.throwIfAborted();
        if (revision !== state.revision || revision !== session.document?.revision) {
          throw new Error(local(['PDF 已修改，请重新识别', 'The PDF changed. Run recognition again.']));
        }
        await session.apply({operation:'writeOcrTextLayer',pages});
      },
    });
    session.reveal();
  }

  async function toggleReview() {
    await session.commit();
    await session.pending;
    if (inspector.querySelector('.pdf-review-list button:focus')) documentRoot.focus({preventScroll:true});
    const prior = hidden;
    setOptionalField(edits.pending, 'location', session.reader?.location());
    selected.clear();
    session.restorePosition({page:session.page});
    hidden = !prior;
    try { await pane.load() }
    catch (error) { hidden = prior; throw error }
  }

  session.lifetime.addEventListener('abort', () => {
    ocr?.dispose();
    scan?.dispose();
  }, {once:true});
  return {
    open, render, suspend, toggleReview, display, selected,
    get author() { return authorFilter },
    get reviewing() { return section === 'review' },
    get hidden() { return hidden },
    ocr(region:boolean) { open('ocr'); if (region) ocr?.selectRegion() },
    batch: () => section === 'review' && !properties.hidden && session.snapshot.pdfCertifiedAnnotationsOnly!==true
      && obj(session.snapshot.pdfAccess).annotate!==false ? selected : undefined,
    showClips: () => section === 'objects' && clips && !properties.hidden,
  };
}
