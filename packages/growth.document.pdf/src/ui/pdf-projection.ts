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
import { pdfId, pdfOperation, projectedPdfEdit } from './pdf-edit.js';
import { isBox } from '@mokrew/contracts/pdf-values';
import { readDocumentAsset } from '@mokrew/document/ui/document-results';
import type { createPdfActivity } from './pdf-activity.js';
import { optionalField, numbers, numeric as number, object as obj, stringValue as text, type Fields } from '@mokrew/contracts/field-values';
import { button, element, input } from '@mokrew/workbench/ui/elements';
import { officeLabel, type Caption } from '@mokrew/workbench/ui/values';
import { mountPdfReader } from './pdf-reader.js';
import { createPdfContext } from './pdf-context.js';
import { showPdfEmbeddedFont } from './pdf-embedded-font.js';
import { restorePdfSelection } from './pdf-selection.js';
import type { PdfSession, PdfEditing } from './pdf-workspace.js';

export type ProjectionPane = {
  ruler: HTMLElement;
  mode: HTMLButtonElement;
  navContent: HTMLElement;
};

export function createPdfProjection(session: PdfSession, pane: ProjectionPane, editing: PdfEditing,
    activity: Pick<ReturnType<typeof createPdfActivity>, 'draftChanged' | 'startEditing'>) {
  const {app, host, tab, documentRoot, scope, syncRibbon, scheduleRibbon} = session;
  const {mode, navContent} = pane;
  const {pageTools} = session.view;
  const {tools, edits, navigation, inspector, output, objects, files, content} = editing;
  const local = (caption: Caption) => officeLabel(app, caption);
  const commentPopups = new Map<string,boolean>();
  const context = createPdfContext(local);
  documentRoot.classList.add('pdf-document');
  host.insertBefore(context.root, pane.ruler);
  const pdfPageStatus = element('span', 'pdf-page-status');
  const pdfZoomStatus = button('',()=>session.reader?.zoom(100),undefined,'pdf-zoom-status');
  pdfZoomStatus.setAttribute('aria-label',local(['恢复 100% 比例','Reset zoom to 100%']));
  const pdfSlider=input(local(['调整 PDF 显示比例','Adjust PDF view zoom']),'100','range');
  pdfSlider.className='pdf-status-zoom-slider';
  pdfSlider.min='25';pdfSlider.max='400';pdfSlider.step='0.01';
  pdfSlider.addEventListener('input',()=>session.reader?.zoom(Number(pdfSlider.value)));
  const zoomStep=(amount:number)=>session.reader?.zoom(Math.min(400,Math.max(25,Number(pdfSlider.value)+amount)));
  const pdfZoomDown=button(local(['减小 PDF 显示比例','Decrease PDF zoom']),()=>zoomStep(-10),'minus','pdf-zoom-step');
  const pdfZoomUp=button(local(['增大 PDF 显示比例','Increase PDF zoom']),()=>zoomStep(10),'plus','pdf-zoom-step');
  const qualityLabel = element('span','pdf-inferred-reading-status');
  qualityLabel.setAttribute('role','status');
  qualityLabel.hidden = true;
  session.selectionStatus.before(pdfPageStatus, pdfZoomStatus, pdfZoomDown, pdfSlider, pdfZoomUp);
  session.selectionStatus.after(editing.find.navigation, editing.find.source, qualityLabel);

  // Pointer release recreates the widget frame before a native dblclick can bubble.
  documentRoot.addEventListener('mousedown', event => {
    if (event.detail !== 2 || event.button !== 0 || tools.mode.filling || !(event.target instanceof Element)) return;
    const picked = session.reader?.contextWidget(event.target, event.clientX, event.clientY);
    if (!picked) return;
    event.preventDefault();
    const {page,field,widget} = picked;
    session.select({page,field:{...field,widget},fieldWidgets:[{field,widget}]});
    objects.fieldProperties();
  }, {capture:true, signal:session.lifetime});

  function mount(signal: AbortSignal) {
    const {document, snapshot} = session;
    if (!document) return;
    const editable = document.mode === 'edit';
    const viewerRevision = document.revision;
    const viewerAstRevision = obj(snapshot.astRevision);
    const access = obj(snapshot.pdfAccess);
    const canEdit = editable && snapshot.pdfLegacyPageReorderOnly !== true;
    const canCopy = access.copy !== false;
    const canAnnotate = access.annotate !== false;
    const canModify = access.modify !== false;
    navigation.render(editable, viewerRevision, signal);
    activity.draftChanged(false);
    session.reader = mountPdfReader(app, documentRoot, pageTools, {
      draftChanged: dirty => { if (!signal.aborted) activity.draftChanged(dirty) },
      continuousAnnotations:()=>tools.continuous,
      ...((canEdit && !snapshot.pdfCertifiedFill) && { context }),
      print:()=>app.act(files.print),
      exitTool:()=>app.act(async()=>{
        const fill=tools.mode.filling;
        const tool=documentRoot.dataset.pdfTool;
        await session.reader?.commitTextEdit();
        await session.pending;
        if(session.lifetime.aborted || session.document?.mode!=='edit') return;
        session.selection = {page:session.page};
        tools.mode.linkEditing=false;
        if(tool==='form' && !fill && tools.mode.returnToFill) {
          tools.mode.filling=true;
          tools.mode.returnToFill=false;
        } else {
          if(tool==='fill') { tools.mode.filling=false;tools.mode.returnToFill=false }
          session.activate('home');
        }
        syncRibbon();
        documentRoot.focus({preventScroll:true});
      }),
      drawingChanged:ended=>{
        if (ended) {
          const origin=tools.mode.annotationOrigin;
          delete tools.mode.annotationOrigin;
          if (ended==='escape' && origin && !session.lifetime.aborted) session.activate(origin,true);
        }
        scheduleRibbon();
      },
      readClassicModel: async (annotationId,assetRef,signal)=>
        (await session.read({view:'model-preview',annotationId,assetRef},signal)).content,
      openClassicModelWindow: files.media,
      openEmbeddedLink: (page,annotationId) => app.act(async () => {
        const result=await session.read({view:'embedded-link',page,annotationId},signal);
        signal.throwIfAborted();
        const name=text(result.content.name);
        const location=text(result.content.page)+' / '+text(result.content.total);
        const dialog=element('dialog','pdf-scan-preview pdf-embedded-link-preview');
        dialog.setAttribute('aria-label',name);
        const heading=element('header');
        heading.append(element('span','',name+' · '+location),
          button(local(['关闭','Close']),()=>dialog.close(),'x'));
        const content=element('div','pdf-embedded-link-page');
        const image=element('img');
        image.src='data:image/png;base64,'+text(result.content.image);
        image.alt=name+' · '+location;
        content.append(image);
        dialog.append(heading,content);
        const close=()=>dialog.close();
        signal.addEventListener('abort',close,{once:true});
        dialog.addEventListener('close',()=>{
          signal.removeEventListener('abort',close);
          dialog.remove();
        },{once:true});
        documentRoot.append(dialog);
        dialog.showModal();
      }),
      page: session.page, snapshot, ...optionalField('restore', edits.pending.location), storage: app.storage(':pdf-view:' + document.id), signal,
      status: (page, count, label, zoom) => {
        pdfPageStatus.textContent = page + ' / ' + count + (label && label !== String(page) ? ' · ' + label : '');
        pdfZoomStatus.textContent = zoom + '%';
        pdfSlider.value=String(zoom);
        pdfZoomDown.disabled=zoom<=25;
        pdfZoomUp.disabled=zoom>=400;
        pdfSlider.setAttribute('aria-valuetext',zoom+'%');
      },
      readingQuality: quality=>{
        if (!canCopy) {
          qualityLabel.hidden=false;
          qualityLabel.dataset.state='copy-restricted';
          qualityLabel.textContent=local(['复制受限','Copy restricted']);
          qualityLabel.title=local(['当前 PDF 限制选文复制。可继续浏览，并在 PDF 保护设置查看权限。',
            'The PDF restricts text copying. Browse the pages and review permissions in PDF protection settings.']);
          return;
        }
        qualityLabel.removeAttribute('title');
        qualityLabel.hidden=!quality;
        if (!quality) return;
        qualityLabel.dataset.state=quality.state;
        const caption=local(quality.caption);
        if (qualityLabel.textContent!==caption) qualityLabel.textContent=caption;
      },
      editing: canEdit,
      ...((!editable && !tab.readOnly && !mode.disabled && snapshot.pdfReadOnly!=='signed' && canAnnotate) && { annotateReading: edits=>app.act(async()=>{
        if (!await activity.startEditing(document)) {
          throw new Error(local(['PDF 已变化，请重新选择要高亮的文字。','The PDF changed. Select the text to highlight again.']));
        }
        await tools.applyEdits(edits);
      }) }),
      tool: () => {
        if (!editable) return 'general';
        return tools.toolForTab(session.ribbon.querySelector<HTMLElement>('[data-office-tab][aria-selected="true"]')?.dataset.officeTab);
      },
      textOnly:()=>tools.mode.textOnly,
      navigation: navContent,
      ...(!(!canCopy) && { capturePage: output.capturePage }),
      ...((editable&&canCopy) && { offerOcr: inspector.ocr }),
      openSignatures:()=>app.act(files.signatures),
      bookmarks:{...navigation.bookmarks,
        ...(canEdit && snapshot.pdfCertifiedAnnotationsOnly!==true && canModify ? {edit:(edit:Fields)=>{
            const location=session.reader?.location();
            return session.apply(projectedPdfEdit(edit), location ? {page:location.page,group:session.selectedPages(),location} : undefined);
          }} : {})},
      commentPopups,
      ...(editable ? { selectThumbnail: navigation.pages.selectThumbnail } : {}),
      ...(canEdit ? {
        ready: (page,projection) => {
          if (page === session.page) {
            if (edits.pending.target?.page === page) {
              session.selection = restorePdfSelection(edits.pending.target, projection, snapshot.formFields) ?? session.selection;
              delete edits.pending.target;
            }
            scheduleRibbon();
          }
        },
        picked: value => {
          delete edits.pending.target;
          session.select(value);
          session.reader?.updateObjectClipOutline();
          tools.applyBrush(value);
        },
        resetFieldAction: (fieldName, widgetId) => app.act(() => session.apply({operation:'executeFormAction',fieldName,widgetId})),
        fillField: session.fillField,
        formFocus: { get: () => tools.mode.widgetFocus, set: widget => { tools.mode.widgetFocus = widget } },
        advanceFormFocus: (from,to) => { if (tools.mode.widgetFocus===from) session.reader?.focusFormWidget(to) },
        transformWidget: (field, widget, placement) => session.apply({
          operation: 'updateFormField', fieldId: pdfId(field.id), widgetId: pdfId(widget.id),
          x: placement.x, y: placement.y, width: placement.width, height: placement.height,
        }),
        ...(canAnnotate && { writeFreeText: change=>change.operation==='addFreeTextAnnotation'
          ? tools.addAnnotation(change) : session.apply(pdfOperation(change)) }),
        moveAnnotation: (pageNumber,annotation,placement) => {
          const geometry={x:placement.x,y:placement.y};
          if (annotation.subtype==='FreeText' && isBox(annotation.rect)) {
            const [left,bottom,right,top]=annotation.rect;
            const width=number(placement.width),height=number(placement.height);
            if (annotation.calloutBox || Math.abs(width-(right-left))>.001 || Math.abs(height-(top-bottom))>.001) {
              return session.apply({operation:'updateFreeTextAnnotation',pageNumber,annotationId:pdfId(annotation.id),...geometry,width,height});
            }
          }
          if (annotation.subtype==='Stamp') {
            return session.apply({operation:'moveAnnotation',pageNumber,annotationId:pdfId(annotation.id),...geometry,
              width:placement.width,height:placement.height});
          }
          if (annotation.subtype!=='Link' || !isBox(annotation.rect)) {
            return session.apply({operation:'moveAnnotation',pageNumber,annotationId:pdfId(annotation.id),...geometry});
          }
          const [left,bottom,right,top]=annotation.rect;
          const width=number(placement.width),height=number(placement.height);
          const quads=annotation.quadPoints;
          const quadPoints=numbers(quads) && quads.length ? quads.map((coordinate,index)=>index%2
            ? number(placement.y)+(coordinate-bottom)*height/(top-bottom)
            : number(placement.x)+(coordinate-left)*width/(right-left)) : undefined;
          return session.apply({operation:'updateLinkAnnotation',pageNumber,annotationId:pdfId(annotation.id),...geometry,width,height,...optionalField('quadPoints',quadPoints)});
        },
        exitLinkMode:()=>tools.linkEditing(false),
        annotationSelection: () => session.selection.annotation ?? (session.selection.field ? obj(session.selection.field.widget) : undefined),
        editAnnotationVertices:(pageNumber,annotation,geometry)=>app.act(() => session.apply({
          pageNumber,annotationId:pdfId(annotation.id),...(annotation.intent==='FreeTextCallout'
            ? {operation:'updateFreeTextAnnotation',calloutElbow:geometry.slice(2,4)}
            : {operation:'updateShapeAnnotation',geometry}),
        })),
        annotationBatch:inspector.batch,
        objectSelection: () => session.selection,
        takeHistoryCaret: page => edits.takeCaret(page, viewerRevision),
        showObjectClips:inspector.showClips,
        editText: (edit,target) => {
          if (session.document?.revision !== viewerRevision) return Promise.reject(new Error(local(
            ['PDF 已修改，请重新选择文字','The PDF changed. Select the text again.'])));
          return session.apply(projectedPdfEdit(edit), target ? {page:target.page,group:session.selectedPages(),...optionalField('location', session.reader?.location()),target} : undefined);
        },
        chooseReplacementFont(anchor,draft,source,target,signal,restore) {
          session.choose(['选择可嵌入的 TrueType 字体','Choose an embeddable TrueType font'],anchor,['ttf'],async file=>{
            if (signal.aborted || session.document?.revision!==viewerRevision) return;
            showPdfEmbeddedFont(session.view.tools,file,draft,target,source,content.measure,{signal,restore});
          });
        },
        previewText: async (edit, signal) => {
          const result = await session.read({ view: 'inline-text-draft', edit }, signal);
          signal.throwIfAborted();
          if (result.document.revision !== viewerRevision || session.document?.revision !== viewerRevision) {
            throw new DOMException(local(['PDF 版本已变动', 'The PDF version changed']), 'AbortError');
          }
          return result.content;
        },
        transformTextBlock: async (pageNumber,blocks,change,offsets) => {
          const edits=blocks.flatMap((block,index)=>{
            const delta=offsets?.[index];
            return offsets && (!delta || Math.abs(delta.dx)+Math.abs(delta.dy)<.001) ? [] :
              [{operation:'setTextBlockGeometry',pageNumber,target:block.target,...change,...delta}];
          });
          if(!edits.length)return;
          try { await tools.applyEdits(edits); }
          catch (error) { app.act(() => { throw error }); throw error; }
        },
        ...(canModify && { cropImage: objects.cropImage, replaceImage: objects.replaceImage }),
        transformImage: (pageNumber,image,placement) => session.apply(pdfOperation({operation:'setImagePlacement',pageNumber,
          imageName:image.name,target:image.editTarget,...placement})),
      } : {}),
      select: page => {
        if (page !== session.selection.page) {
          session.selection = {page};
          scheduleRibbon();
        }
        session.focusPage(page);
      },
      read: async (page, signal, print, layers, printComments, printForms, assistive, printBox, prefetch) => {
        const result = await session.read({
          ...(assistive ? {view:'pdf-accessible-page'} : {}),
          page, ...(print ? { print: true, ...(printBox?{printBox}:{}), ...(printComments === false ? { printComments } : {}), ...(printForms===false ? {printForms} : {}) } : {}),
          ...(layers ? { baseLayerConfig: false, layerVisibility: layers } : {}),
        }, signal, prefetch?'prefetch':undefined);
        signal.throwIfAborted();
        const astRevision = obj(result.content.astRevision);
        if (result.document.id !== document.id || result.document.revision !== viewerRevision || session.document?.revision !== viewerRevision ||
          typeof viewerAstRevision.documentId === 'string' &&
          (astRevision.documentId !== viewerAstRevision.documentId || astRevision.revision !== viewerAstRevision.revision)) {
          throw new DOMException(local(['PDF 版本已变动', 'The PDF version changed']), 'AbortError');
        }
        return result.content;
      },
      asset: async (resource, signal) => {
        const asset = readDocumentAsset(await app.api('document.resource', { ...scope, resource }, signal));
        return 'data:' + asset.mime + ';base64,' + asset.base64;
      },
    });
    delete edits.pending.location;
    if (!editable) {
      const signatures = element('div', 'page-controls');
      signatures.append(button(local(['数字签名', 'Digital signatures']), () => app.act(files.signatures), 'signature'));
      pageTools.append(signatures);
    }
    return session.reader?.jump;
  }
  return mount;
}
