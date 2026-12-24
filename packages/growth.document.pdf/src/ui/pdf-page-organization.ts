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
import type { PdfEdit, PdfOperation } from './pdf-edit.js';
import { optionalField, itemAt, object as obj, records as list, numeric as number, stringValue as text } from '@mokrew/contracts/field-values';
import { button, element, input } from '@mokrew/workbench/ui/elements';
import { officeLabel, type Caption } from '@mokrew/workbench/ui/values';
import { pdfPageRange } from '@mokrew/document/ui/page-range';
import { enablePdfPageReorder } from './pdf-page-reorder.js';
import { exportPdfPageRanges } from './pdf-page-output.js';
import type { PdfOutputHost } from './pdf-output.js';
import type { mountPdfReader, PdfViewLocation } from './pdf-reader.js';
import type { PdfSelection } from './pdf-selection.js';

export type PdfNavigationSection = 'thumbnails' | 'bookmarks' | 'attachments' | 'layers';
export type PdfPageDestination = number | {
  page: number;
  group: number[];
  location?: PdfViewLocation;
  target?: PdfSelection;
};

export type OrganizationHost = PdfOutputHost & {
  readonly document?: { mode: 'read' | 'edit' } | undefined;
  readonly reader?: ReturnType<typeof mountPdfReader>;
  documentRoot: HTMLElement;
  apply(edit: PdfEdit, destination?: PdfPageDestination): Promise<void>;
};

type Pane = {
  navigation: HTMLElement;
  navContent: HTMLElement;
  workspace: HTMLElement;
  section: PdfNavigationSection | undefined;
  syncDisplay(): void;
};

export function createPdfPageOrganization(host: OrganizationHost, pane: Pane) {
  const { app, documentRoot, lifetime } = host;
  const { navigation, navContent, workspace, syncDisplay } = pane;
  const local = (caption: Caption) => officeLabel(app, caption);
  let pdfOrganizing = false;
  let pdfPagePivot: number | undefined;
  const pdfPageSelection = new Set<number>();
  const pdfOrganizeTools = element('div', 'pdf-organize-tools');
  const pdfOrganizeActions = element('div', 'pdf-organize-actions');
  const pdfSelectedCount = element('span', 'pdf-organize-count');
  let stopPageReorder: (() => void) | undefined;
  pdfSelectedCount.setAttribute('aria-live', 'polite');
  const pdfOrganizeButton = button(local(['组织页面', 'Organize pages']), () => {
    if(pdfWide) { closePdfGrid();return }
    setPdfOrganization(!pdfOrganizing);
  }, 'layout-grid');
  function setPdfOrganization(active:boolean):void {
    if(pdfOrganizing===active)return;
    pdfOrganizing=active;
    pdfPageSelection.clear();
    pdfPagePivot = pdfOrganizing ? host.page : undefined;
    if (pdfOrganizing) {
      pdfPageSelection.add(host.page);
      stopPageReorder ??= enablePdfPageReorder(navContent, navigation, lifetime, {
        active: () => pdfOrganizing && !navContent.hidden && !navigation.hidden && host.document?.mode === 'edit'
          && obj(host.snapshot.pdfAccess).assemble !== false,
        select: page => {
          if (!pdfPageSelection.has(page)) {
            pdfPageSelection.clear();
            pdfPageSelection.add(page);
            pdfPagePivot = page;
            syncPdfOrganization();
          }
          return selectedPdfPages();
        },
        label: count => count + ' ' + local(['页', 'pages']),
        unavailable: local(['无法移至此处', 'Cannot move here']),
        move: (selection, boundary) => {
          const position=pdfPagesExceptSelection(selection).filter(page=>page<boundary).length+1;
          app.act(()=>movePdfPages(selection,position));
        },
      });
    } else stopPageReorder?.();
    syncPdfOrganization();
  }

  let labelsSource: unknown;
  let labelsByPage = new Map<number, string>();
  function pageLabels() {
    const source = host.snapshot.pageLabels;
    if (source !== labelsSource) {
      labelsSource = source;
      labelsByPage = new Map(list(source).map(item => [number(item.pageNumber), text(item.label)]));
    }
    return labelsByPage;
  }
  function pdfPageCaption(page:number):string {
    const label = pageLabels().get(page);
    return label && label !== String(page) ? page + ' · ' + label : String(page);
  }
  function reversePdfPages(anchor:HTMLElement,selection?:number[]):void {
    const state=host.document,total=number(host.snapshot.pageCount);
    if(state?.mode!=='edit' || total<2 || selection&&selection.length<2)return;
    const order=Array.from({length:total},(_,i)=>i+1);
    const group=selection??[...order];
    const positions=new Map<number,number>();
    for(const [i,page] of group.entries()){
      const next=itemAt(group, group.length-i-1);
      order[page-1]=next;
      positions.set(page,next);
    }
    const destination=(page:number)=>positions.get(page)??page;
    const summary=element('div','pdf-delete-pages-summary');
    summary.append(element('strong','',local(selection
      ? ['仅将选中页逆序，其他页位置不变','Reverse selected pages in place']
      : ['整本页序反转，不镜像页面','Reverse order without mirroring pages'])),
      element('p','',selection?group.map(pdfPageCaption).join('、')+' → '+group.slice().reverse().map(pdfPageCaption).join('、')
        : local(['新首页 ','First '])+pdfPageCaption(total)+local([' · 新末页 ',' · Last '])+pdfPageCaption(1)),
      element('p','',local(['标签、旋转和引用跟随原页','Labels, rotation and references follow the original pages'])));
    const links=element('div','pdf-range-summary');
    for(const link of list(host.snapshot.pageLinks)) {
      const from=number(link.from),to=number(link.to);
      if(from>0 && to>0 && (positions.has(from)||positions.has(to)))links.append(element('div','',pdfPageCaption(from)+' → '+pdfPageCaption(to)
        +local(['　变为 ','　becomes '])+destination(from)+' → '+destination(to)));
    }
    summary.append(links);
    app.popups.menu(anchor,[{label:app.tr('cancel'),run:()=>anchor.focus()},
      {label:local(['确认逆序','Confirm reversal']),run:()=>app.act(async()=>{
        if (host.document?.id!==state.id || host.document.revision!==state.revision || host.document.mode!=='edit' || lifetime.aborted
          || selection && selection.join(',')!==selectedPdfPages().join(','))
          throw new Error(local(['请重新预览页序。','Preview page order again.']));
        await host.apply({ operation: 'keepPages', pageNumbers: order }, destination(host.page));
      })}],{toolbar:summary});
  }
  function selectedPdfPages() {
    const total = number(host.snapshot.pageCount);
    return [...pdfPageSelection].filter(page => page >= 1 && page <= total).sort((a, b) => a - b);
  }
  function pdfPagesExceptSelection(selection:Iterable<number, void, void>=pdfPageSelection) {
    const picked=new Set(selection);
    return Array.from({ length: number(host.snapshot.pageCount) }, (_, index) => index + 1).filter(page => !picked.has(page));
  }
  async function movePdfPages(selected: number[], position: number): Promise<void> {
    const others = pdfPagesExceptSelection(selected);
    const pageNumbers = [...others.slice(0, position - 1), ...selected, ...others.slice(position - 1)];
    if (!selected.length || pageNumbers.every((page, index) => page === index + 1)) return;
    const active = selected.includes(host.page) ? host.page : itemAt(selected, 0);
    const page = pageNumbers.indexOf(active) + 1;
    const location = active === host.page ? host.reader?.location() : undefined;
    await host.apply({ operation: 'keepPages', pageNumbers }, {
      page, group:selected.map(item => pageNumbers.indexOf(item) + 1), ...(location ? { location:{ ...location, page } } : {}),
    });
  }
  const pdfMovePages = button(local(['移动选中页', 'Move selected pages']), event => {
    const selected = selectedPdfPages();
    const others = pdfPagesExceptSelection();
    const anchor = event.currentTarget;
    if(!(anchor instanceof HTMLElement))return;
    app.form(anchor, [{ id: 'position', label: local(['移动后起始页码', 'Starting page after move']), type: 'number', value: String(selected[0]) }], async values => {
      const position = Number(values.position);
      if (!Number.isInteger(position) || position < 1 || position > others.length + 1) {
        throw new Error(local(['起始页码应介于 1 与', 'Starting page must be between 1 and']) + ' ' + (others.length + 1));
      }
      await movePdfPages(selected, position);
    });
  }, 'move');
  const pdfCopyPages = button(local(['复制选中页', 'Duplicate selected pages']), () => app.act(async () => {
    const selected = selectedPdfPages();
    if (!selected.length) return;
    const firstPosition = itemAt(selected, selected.length-1) + 1;
    const commands = selected.map<PdfOperation>((pageNumber, index) => ({ operation: 'duplicatePage', pageNumber, position: firstPosition + index }));
    await host.apply({ operation: 'batch', edits: commands }, firstPosition);
  }), 'copy-plus');
  async function rotatePdfGroup(selection:number[],angle:number,revision=host.document?.revision) {
    if(!selection.length || host.document?.mode!=='edit' || host.document.revision!==revision ||
       selectedPdfPages().join(',')!==selection.join(',') || obj(host.snapshot.pdfAccess).assemble===false) {
      throw new Error(local(['PDF 或选区已更改，请重新确认页面。','PDF or selection changed. Check the pages again.']));
    }
    const sizes=list(host.snapshot.pageSizes);
    const edits = selection.map<PdfOperation>(pageNumber => {
      const rotation = (number(sizes[pageNumber-1]?.rotation) + angle + 360) % 360;
      if (rotation !== 0 && rotation !== 90 && rotation !== 180 && rotation !== 270) throw new RangeError('Invalid PDF page rotation');
      return {operation:'setPageGeometry',pageNumber,rotation};
    });
    await host.apply({ operation: 'batch', edits }, { page: host.page, group: selection, ...optionalField('location', host.reader?.location()) });
  }
  const pdfRotatePages=button(local(['旋转选中页','Rotate selected pages']),event=>{
    const selection=selectedPdfPages();
    const original=host.document;
    if (!selection.length || original?.mode!=='edit') return;
    const anchor=event.currentTarget;
    if(!(anchor instanceof HTMLElement))return;
    const scope = element('div', 'pdf-delete-pages-summary',
      local(['永久旋转 ', 'Rotate permanently ']) + selection.map(pdfPageCaption).join('、'));
    app.popups.menu(anchor,([[-90,['逆时针旋转 90°','Rotate 90° counterclockwise'],'rotate-ccw'],
      [90,['顺时针旋转 90°','Rotate 90° clockwise'],'rotate-cw'],[180,['旋转 180°','Rotate 180°'],'rotate-cw']] as const).map(([angle,label,icon])=>({
      label:local(label),icon,run:()=>app.act(()=>rotatePdfGroup(selection,angle,original.revision)),
    })),{toolbar:scope});
  },'rotate-cw');
  const keepOnePage=local(['请至少保留一页，再删除其余页。','Keep at least one page before deleting the others.']);
  function confirmPdfPageDeletion(anchor:HTMLElement, selection:number[]):void {
    const original=host.document;
    const firstSelected=selection[0];
    const pageNumbers=pdfPagesExceptSelection(selection);
    if (original?.mode!=='edit' || !firstSelected || obj(host.snapshot.pdfAccess).assemble===false
      || host.snapshot.pdfLegacyPageReorderOnly===true) return;
    if (!pageNumbers.length) { app.alert(keepOnePage); return }
    const selected=new Set(selection);
    const inbound=list(host.snapshot.pageLinks).filter(link=>!selected.has(number(link.from)) && selected.has(number(link.to)));
    const summary=element('div','pdf-delete-pages-summary');
    summary.append(element('strong','',local(['确认页面删除','Confirm page deletion'])),
      element('p','pdf-delete-page-labels',local(['将删除 ','Pages to delete '])+selection.map(pdfPageCaption).join('、')),
      element('p','pdf-delete-page-links',inbound.length
        ? local(['受影响的链接 ','Affected links '])+inbound.length+' · '+inbound.slice(0,5)
          .map(link=>pdfPageCaption(number(link.from))+' → '+pdfPageCaption(number(link.to))).join('，')+(inbound.length>5?' …':'')
        : local(['没有保留页面的链接指向所选页。','No links on retained pages point to the selected pages.'])));
    app.popups.menu(anchor,[{
      label:app.tr('cancel'),run:()=>anchor.focus({preventScroll:true}),
    },{
      label:local(['删除 '+selection.length+' 个选中页','Delete '+selection.length+' selected pages']),icon:'trash-2',danger:true,
      run:()=>app.act(async()=>{
        if (host.document?.id !== original.id || host.document.revision !== original.revision || host.document.mode !== 'edit' || lifetime.aborted) {
          throw new Error(local(['PDF 已修改，请重新选择要删除的页。','The PDF changed. Select the pages to delete again.']));
        }
        const next=Math.min(firstSelected,pageNumbers.length);
        await host.apply({ operation: 'keepPages', pageNumbers }, next);
        if (pdfOrganizing) navContent.querySelector<HTMLElement>(`[data-office-pdf-page="${next}"]`)?.focus({preventScroll:true});
      }),
    }],{toolbar:summary});
  }
  const pdfDeletePages=button(local(['删除选中页','Delete selected pages']),event=>
    event.currentTarget instanceof HTMLElement && confirmPdfPageDeletion(event.currentTarget,selectedPdfPages()),'trash-2');
  navContent.addEventListener('keydown',event=>{
    if (!host.document || event.isComposing || !(event.target instanceof HTMLElement)
      || !event.target.matches('[data-office-pdf-page]')) return;
    const anchor=event.target;
    const page=Number(anchor.dataset.officePdfPage);
    const modified=event.metaKey||event.ctrlKey;
    const organizing=pdfOrganizing && host.document.mode==='edit';
    if (event.key==='Enter' && !modified) {
      event.preventDefault();
      event.stopPropagation();
      if (!event.repeat) anchor.click();
      return;
    }
    if (organizing && modified && event.key.toLowerCase()==='a') {
      event.preventDefault();
      event.stopPropagation();
      for (const thumb of navContent.querySelectorAll<HTMLElement>('[data-office-pdf-page]')) {
        pdfPageSelection.add(Number(thumb.dataset.officePdfPage));
      }
      syncPdfOrganization();
      return;
    }
    if (organizing && (event.key==='Delete' || event.key==='Backspace')) {
      event.preventDefault();
      event.stopPropagation();
      if (!pdfDeletePages.hidden) confirmPdfPageDeletion(anchor,selectedPdfPages());
      return;
    }
    const total=number(host.snapshot.pageCount);
    const next=event.key==='ArrowUp' ? page-1 : event.key==='ArrowDown' ? page+1
      : event.key==='Home' ? 1 : event.key==='End' ? total : page;
    if (next===page || next<1 || next>total) return;
    event.preventDefault();
    event.stopPropagation();
    if (organizing && event.shiftKey) {
      const pivot=pdfPagePivot ?? page;
      if (!modified) pdfPageSelection.clear();
      for (let i=Math.min(pivot,next);i<=Math.max(pivot,next);i++) pdfPageSelection.add(i);
      syncPdfOrganization();
    }
    navContent.querySelector<HTMLElement>(`[data-office-pdf-page="${next}"]`)?.focus();
  },{signal:lifetime});
  function pdfOutputSource() {
    const signal = host.signal;
    if (!host.document || !signal || signal.aborted || !number(host.snapshot.pageCount)) return;
    return {
      app, signal, snapshot: host.snapshot, name: host.document.name, revision: host.document.revision,
      current: () => host.document?.revision, read: host.read, selected: selectedPdfPages(), page: host.page,
    };
  }
  function exportSelection(anchor: HTMLElement, split: boolean) {
    const source = pdfOutputSource();
    if (source) exportPdfPageRanges(source, anchor, split, pdfPageCaption);
  }
  const pdfExtractPages = button(local(['抽取选中页', 'Extract selected pages']), event => event.currentTarget instanceof HTMLElement && exportSelection(event.currentTarget,false), 'file-output');
  const pdfSplitPages = button(local(['按范围拆分', 'Split by range']), event => event.currentTarget instanceof HTMLElement && exportSelection(event.currentTarget,true), 'split');
  const reverseSelection=button(local(['选中页逆序','Reverse selected pages']),event=>
    event.currentTarget instanceof HTMLElement && reversePdfPages(event.currentTarget,selectedPdfPages()),'list-end');
  pdfOrganizeActions.append(pdfMovePages,pdfCopyPages,reverseSelection,pdfRotatePages,pdfDeletePages,pdfExtractPages,pdfSplitPages);
  let pdfWide: {section?:PdfNavigationSection;organizing:boolean;scroll:number}|undefined;
  const gridTools=element('div','pdf-grid-tools');
  const gridRange=input(local(['选择物理页码','Select physical page range']),'');
  gridRange.placeholder='1-2,5';
  const gridCount=element('span','pdf-grid-count');
  const gridError=element('span','pdf-grid-error');
  gridError.setAttribute('role','alert');
  const gridLabels=element('span','pdf-grid-labels');
  const gridZoom=input(local(['页面网格缩放','Page grid zoom']),'155','range');
  gridZoom.min='105';gridZoom.max='340';gridZoom.step='5';
  gridZoom.addEventListener('input',()=>navContent.style.setProperty('--pdf-card-width',gridZoom.value+'px'));
  function rangeText(pages:number[]):string {
    const spans:string[]=[];
    for(let i=0;i<pages.length;i++) {
      const first=pages[i];
      while(i+1<pages.length && pages[i+1]===itemAt(pages, i)+1)i++;
      spans.push(first===pages[i]?String(first):first+'-'+pages[i]);
    }
    return spans.join(',');
  }
  function openPdfGrid():void {
    if(pdfWide || host.document?.mode!=='edit')return;
    pdfWide={...optionalField('section', pane.section),organizing:pdfOrganizing,scroll:navigation.scrollTop};
    pane.section='thumbnails';
    workspace.setAttribute('data-pdf-grid','');
    syncDisplay();
    setPdfOrganization(true);
    navigation.scrollTop=0;
    navContent.querySelector<HTMLElement>('[aria-current=page]')?.focus({preventScroll:true});
  }
  function closePdfGrid(page?:number):void {
    if(!pdfWide)return;
    const prior=pdfWide;
    pdfWide=undefined;
    workspace.removeAttribute('data-pdf-grid');
    setPdfOrganization(prior.organizing);
    pane.section=prior.section;
    syncDisplay();
    navigation.scrollTop=prior.scroll;
    if(page!==undefined)host.reader?.jump(page);
    documentRoot.focus({preventScroll:true});
  }
  function applyGridRange():void {
    const total=number(host.snapshot.pageCount);
    const parts=gridRange.value.split(/[,，]/u).map(part=>pdfPageRange(part,total,total));
    const pages=parts.flat();
    if(parts.some(part=>!part.length)||new Set(pages).size!==pages.length) {
      gridError.textContent=local(['页码越界、重复或顺序错误，保留原选区。','Invalid or duplicate pages. Previous selection retained.']);
      gridRange.setAttribute('aria-invalid','true');
      pdfOrganizeActions.inert=true;
      gridLeft.disabled=gridRight.disabled=true;
      return;
    }
    pdfPageSelection.clear();
    for(const page of pages)pdfPageSelection.add(page);
    pdfPagePivot=pages.at(-1);
    syncPdfOrganization();
  }
  gridRange.addEventListener('change',applyGridRange);
  gridRange.addEventListener('keydown',event=>{
    if(event.isComposing)return;
    if(event.key==='Enter') {event.preventDefault();applyGridRange()}
    if(event.key==='Escape'){event.stopPropagation();syncPdfOrganization();gridRange.select()}
  });
  const gridLeft=button(local(['左旋所有选中页','Rotate selected pages left']),()=>app.act(()=>rotatePdfGroup(selectedPdfPages(),-90)));
  const gridRight=button(local(['右旋所有选中页','Rotate selected pages right']),()=>app.act(()=>rotatePdfGroup(selectedPdfPages(),90)));
  const closeGrid=button(local(['退出页面网格','Exit page grid']),()=>closePdfGrid());
  const enterGrid=button(local(['展开页面网格','Expand page grid']),openPdfGrid,'grid-2x2');
  gridTools.append(gridRange,gridCount,gridLeft,gridRight,gridZoom,gridLabels,gridError,closeGrid);
  gridTools.hidden=true;
  navContent.addEventListener('dblclick',event=>{
    const row=event.target instanceof Element && event.target.closest<HTMLElement>('[data-office-pdf-page]');
    if(!pdfWide || !row || event.metaKey || event.ctrlKey || event.shiftKey)return;
    event.preventDefault();
    closePdfGrid(Number(row.dataset.officePdfPage));
  }, { signal: lifetime });
  navigation.addEventListener('keydown',event=>{
    if(pdfWide && !event.defaultPrevented && !event.isComposing && event.key==='Escape') {
      event.preventDefault();event.stopPropagation();closePdfGrid();
    }
  }, { signal: lifetime });
  pdfOrganizeTools.append(pdfOrganizeButton,enterGrid,pdfSelectedCount,gridTools,pdfOrganizeActions);

  function syncPdfOrganization() {
    const selected = selectedPdfPages();
    gridTools.hidden=!pdfWide;
    enterGrid.hidden=!!pdfWide || host.snapshot.pdfLegacyPageReorderOnly===true;
    gridRange.value=rangeText(selected);
    gridRange.removeAttribute('aria-invalid');
    gridError.textContent='';
    pdfOrganizeActions.inert=false;
    gridCount.textContent='/ '+number(host.snapshot.pageCount);
    if(pdfWide) {
      const labels = pageLabels();
      gridLabels.textContent=selected.map(n=>n+' · '+(labels.get(n) || n)).join('、');
      gridLabels.title=gridLabels.textContent;
    }
    navContent.toggleAttribute('data-pdf-organizing', pdfOrganizing && obj(host.snapshot.pdfAccess).assemble !== false);
    pdfOrganizeButton.setAttribute('aria-pressed', String(pdfOrganizing));
    pdfOrganizeActions.hidden = pdfSelectedCount.hidden = !pdfOrganizing;
    const all=selected.length>0 && selected.length===number(host.snapshot.pageCount);
    pdfSelectedCount.textContent = `${selected.length} ${local(['页已选', 'selected'])}`+(all?' · '+keepOnePage:'');
    const canAssemble = obj(host.snapshot.pdfAccess).assemble !== false;
    pdfMovePages.disabled = pdfDeletePages.disabled = !canAssemble || !selected.length || selected.length >= number(host.snapshot.pageCount);
    if (all) pdfDeletePages.setAttribute('aria-description',keepOnePage);
    else pdfDeletePages.removeAttribute('aria-description');
    pdfSplitPages.disabled=number(host.snapshot.pageCount)<2;
    pdfSplitPages.title=pdfSplitPages.disabled?local(['拆分文件至少需要两页。','Splitting files needs at least two pages.']):pdfSplitPages.getAttribute('aria-label')??'';
    pdfCopyPages.disabled = !canAssemble || !selected.length;
    reverseSelection.disabled = !canAssemble || selected.length<2;
    pdfRotatePages.disabled=gridLeft.disabled=gridRight.disabled=pdfCopyPages.disabled;
    pdfCopyPages.hidden = pdfRotatePages.hidden = pdfDeletePages.hidden = pdfExtractPages.hidden = pdfSplitPages.hidden = host.snapshot.pdfLegacyPageReorderOnly === true;
    for (const thumb of navContent.querySelectorAll<HTMLElement>('[data-office-pdf-page]')) {
      if (pdfOrganizing) thumb.setAttribute('aria-pressed', String(pdfPageSelection.has(Number(thumb.dataset.officePdfPage))));
      else thumb.removeAttribute('aria-pressed');
    }
  }
  function selectPdfThumbnail(page: number, event: MouseEvent) {
    if (!pdfOrganizing) return false;
    const extend = event.metaKey || event.ctrlKey;
    if (!extend) pdfPageSelection.clear();
    if (event.shiftKey && pdfPagePivot !== undefined) {
      const end = Math.max(page, pdfPagePivot);
      for (let number = Math.min(page, pdfPagePivot); number <= end; number++) pdfPageSelection.add(number);
    } else {
      if (extend && pdfPageSelection.has(page)) pdfPageSelection.delete(page);
      else pdfPageSelection.add(page);
      pdfPagePivot = page;
    }
    syncPdfOrganization();
    return true;
  }

  function sync(edit: boolean) {
    pdfOrganizeTools.hidden = !edit || navContent.hidden;
    if (!pdfOrganizeTools.hidden) syncPdfOrganization();
    if(!edit && pdfWide) {
      pane.section=pdfWide.section;
      pdfWide=undefined;
      workspace.removeAttribute('data-pdf-grid');
      gridTools.hidden=true;
    }
    if (!edit && pdfOrganizing) {
      pdfOrganizing = false;
      stopPageReorder?.();
      navContent.removeAttribute('data-pdf-organizing');
      pdfPagePivot = undefined;
      pdfPageSelection.clear();
    }
  }

  function restore(pages: readonly number[], pivot?: number) {
    pdfPageSelection.clear();
    for (const page of pages) pdfPageSelection.add(page);
    pdfPagePivot = pivot;
  }

  return {
    root: pdfOrganizeTools,
    get expanded() { return !!pdfWide },
    get organizing() { return pdfOrganizing },
    capture: () => ({ pages: [...pdfPageSelection], pivot: pdfPagePivot }),
    restore, sync,
    selected: selectedPdfPages,
    selectThumbnail: selectPdfThumbnail,
    caption: pdfPageCaption,
    outputSource: pdfOutputSource,
    openGrid: openPdfGrid,
    confirmDeletion: confirmPdfPageDeletion,
    reverse: reversePdfPages,
  };
}
