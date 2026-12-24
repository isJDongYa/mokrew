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
import { button, element, field, input } from '@mokrew/workbench/ui/elements';
import { object, isList, numeric, stringValue } from '@mokrew/contracts/field-values';
import { officeLabel } from '@mokrew/workbench/ui/values';
import type { Caption } from '@mokrew/workbench/ui/values';
import type { Fields } from '@mokrew/contracts/field-values';
import type { Workbench } from '@mokrew/growth.web/ui/web';

function record(value: unknown): Fields {
  return object(value);
}
function records(value: unknown): Fields[] {
  return isList(value) ? value.map(record) : [];
}

export type PdfReadingQuality = {state:'available'|'uncertain'|'unavailable';caption:Caption};
export function pdfInferredReadingQuality(page: Fields): PdfReadingQuality | undefined {
  const order=record(page.readingOrder);
  if (order.source!=='geometry') return;
  if (!records(page.textItems).some(run=>typeof run.text==='string' && run.text.trim())) {
    return {state:'unavailable',caption:['无可选文字','No selectable text']};
  }
  return order.confidence==='low'
    ? {state:'uncertain',caption:['读序由版面推断，可能不准确','Reading order inferred from layout and may be inaccurate']}
    : {state:'available',caption:['文字读序由版面推断','Reading order inferred from layout']};
}

const semanticTags = new Map<string,keyof HTMLElementTagNameMap>([
  ['H','h2'],['H1','h1'],['H2','h2'],['H3','h3'],['H4','h4'],['H5','h5'],['H6','h6'],
  ['P','p'],['L','ul'],['LI','li'],['Lbl','span'],['Caption','caption'],['Table','table'],
  ['THead','thead'],['TBody','tbody'],['TFoot','tfoot'],['TR','tr'],['TH','th'],['TD','td'],['Figure','figure'],
  ['Link','span'],['Em','em'],['Strong','strong'],['Span','span'],['Ruby','ruby'],['RB','span'],['RT','rt'],['RP','rp'],
]);
const numberedLists = new Map([['Decimal','1'],['LowerRoman','i'],['UpperRoman','I'],['LowerAlpha','a'],['UpperAlpha','A']]);

function linesOf(items: Fields[]): string[] {
  const lines = new Map<unknown,string>();
  for (const item of items) {
    const line=item.readingLine ?? item.y;
    lines.set(line,(lines.get(line) ?? '')+stringValue(item.actualText ?? item.text));
  }
  return [...lines.values()].filter(Boolean);
}

function appendAccessibleFields(main: HTMLElement, snapshot: Fields, page: Fields, local: (caption:Caption)=>string) {
  const widgets=new Set(records(page.annotations).filter(item=>item.subtype==='Widget' && !(numeric(item.flags)&35)).map(item=>item.id));
  const fields=records(snapshot.formFields).filter(item=>item.terminal!==false && records(item.widgets).some(widget=>widgets.has(widget.id)));
  if (!fields.length) return;
  const section=element('section','pdf-accessible-fields');
  section.append(element('h2','',local(['表单字段','Form fields'])));
  for (const item of fields) {
    const label=stringValue(item.alternateName)||stringValue(item.name);
    if (!label) continue;
    const flags=numeric(item.flags);
    if (item.type==='Tx' && (flags & (1<<13))) {
      const masked=input(label,'','password');
      masked.readOnly=true;
      section.append(field(label,masked));
      continue;
    }
    if (item.type==='Btn' && !(flags & ((1<<15)|(1<<16)))) {
      const checkbox=input(label,'','checkbox');
      checkbox.checked=typeof item.value==='string' && Boolean(item.value) && item.value!=='Off';
      checkbox.disabled=true;
      section.append(field(label,checkbox));
      continue;
    }
    const shown=isList(item.value) ? item.value.map(stringValue).join(', ') : stringValue(item.value);
    const control=input(label,shown);
    control.readOnly=true;
    section.append(field(label,control));
  }
  if (section.children.length>1) main.append(section);
}

// Keep the grid in logical table coordinates. The DOM cell index skips slots
// occupied by earlier row spans and does not encode column spans.
function associateTableHeaders(table: HTMLTableElement, tableId: number, scopes: WeakMap<HTMLTableCellElement,string>) {
  const occupiedUntil:number[]=[];
  const byRow=new Map<number,HTMLTableCellElement[]>();
  const byColumn=new Map<number,HTMLTableCellElement[]>();
  const cells:{cell:HTMLTableCellElement;row:number;column:number}[]=[];
  let serial=0;
  for (const [row,tr] of Array.from(table.rows).entries()) {
    let column=0;
    for (const cell of tr.cells) {
      while ((occupiedUntil[column]??0)>row) column++;
      const scope=scopes.get(cell);
      if (scope) cell.id ||= 'pdf-reading-th-'+tableId+'-'+serial++;
      for (let x=column;x<column+cell.colSpan;x++) {
        occupiedUntil[x]=row+cell.rowSpan;
        if (scope==='column'||scope==='both') {
          const headers=byColumn.get(x) ?? [];
          headers.push(cell);
          byColumn.set(x,headers);
        }
      }
      if (scope==='row'||scope==='both') {
        for (let y=row;y<row+cell.rowSpan;y++) {
          const headers=byRow.get(y) ?? [];
          headers.push(cell);
          byRow.set(y,headers);
        }
      }
      if (cell.localName==='td' && !cell.headers && cell.textContent) cells.push({cell,row,column});
      column+=cell.colSpan;
    }
  }
  for (const {cell,row,column} of cells) {
    const linked=new Set<string>();
    for (let x=column;x<column+cell.colSpan;x++) {
      for (const header of byColumn.get(x) ?? []) if (header.parentElement instanceof HTMLTableRowElement && header.parentElement.rowIndex<row) linked.add(header.id);
    }
    for (let y=row;y<row+cell.rowSpan;y++) {
      for (const header of byRow.get(y) ?? []) linked.add(header.id);
    }
    if (linked.size) cell.headers=[...linked].join(' ');
    if (linked.size>1) {
      // Some readers announce only the nearest header on direct keyboard focus.
      // Keep cell content separately accessible, including links and inline language changes.
      cell.setAttribute('aria-labelledby',cell.headers);
    }
  }
}

function accessiblePage(main: HTMLElement, navigation: HTMLSelectElement, snapshot: Fields, page: Fields,
  local: (caption:Caption)=>string, pageCount:number, goTo:(page:number,id?:string)=>void): HTMLElement[] {
  type OrderedText = {item:Fields; index:number};
  const recordsByTag = new Map<string,OrderedText[]>();
  const untagged:Fields[]=[];
  for (const [index,item] of records(page.textItems).entries()) {
    if (typeof item.structureElementId!=='string') { untagged.push(item); continue; }
    const group=recordsByTag.get(item.structureElementId) ?? [];
    group.push({item,index});
    recordsByTag.set(item.structureElementId,group);
  }
  const elements=records(record(snapshot.logicalStructure).elements);
  const roots:Fields[]=[];
  const children=new Map<unknown,Fields[]>();
  elements.forEach(node=>{
    const id=node.treeParentId;
    if (!id) { roots.push(node); return; }
    const group=children.get(id) ?? [];
    group.push(node);
    children.set(id,group);
  });
  const localHeaders=new Map(elements.flatMap((node,index)=>typeof node.structureId==='string' ? [[node.structureId,'pdf-reading-cell-'+index]] : []));
  const scopes=new WeakMap<HTMLTableCellElement,string>();
  const pageId=stringValue(record(page.astSelection).nodeId).replace(/^pdf:page:/u,'');
  const markedHere=new Set(records(page.markedContent).flatMap(entry=>isList(entry.elementIds) ? entry.elementIds : []));
  const targets:HTMLElement[]=[];
  const attributesOf=(node:Fields,owner:string)=>record(
    records(node.effectiveAttributes ?? node.attributes).findLast(attribute=>attribute.owner===owner)?.values);

  function build(node:Fields,depth=0,parentRole=''): {entry:HTMLElement;index:number}|undefined {
    if (depth>80) return;
    const role=stringValue(record(node.effectiveRole).role ?? node.type);
    const attributes=attributesOf(node,'Table');
    const ordered=role==='L' ? numberedLists.get(stringValue(attributesOf(node,'List').ListNumbering)) : undefined;
    const layout=attributesOf(node,'Layout');
    const inlinePosition=role==='Span' && (layout.TextPosition==='Sup' || layout.TextPosition==='Sub')
      ? layout.TextPosition==='Sup' ? 'sup' : 'sub' : undefined;
    const type=inlinePosition ?? (ordered ? 'ol' : role==='Caption' && parentRole==='Figure' ? 'figcaption' : semanticTags.get(role) ?? 'div');
    const entry=element(type);
    const lang=stringValue(node.effectiveLanguage ?? node.language);
    if (lang) entry.lang=lang;
    if (layout.WritingMode==='RlTb' || layout.WritingMode==='RlBt') entry.dir='rtl';
    const kids=records(node.kids);
    const elementIndex=new Map<unknown,number>();
    const contentIndex=new Map<unknown,number>();
    kids.forEach((item,index)=>{
      if ((item.kind==='mcid' || item.kind==='marked-content' && !item.streamRef) && (!item.pageRef || item.pageRef===pageId)) contentIndex.set(item.mcid,index);
      if (item.kind==='element' && item.ref) elementIndex.set(item.ref,index);
    });
    const nested=(children.get(node.id) ?? []).flatMap(child=>{
      const result=build(child,depth+1,role);
      if (!result) return [];
      return [{...result,rank:typeof child.readingRank==='number'?child.readingRank:elementIndex.get(child.ref) ?? Infinity}];
    });
    const owned=recordsByTag.get(stringValue(node.id)) ?? [];
    const alternate=type==='figure' && markedHere.has(node.id)
      ? (stringValue(node.actualText)||stringValue(node.alternateDescription)).replace(/\0+$/u,'') : '';
    const blankCell=(type==='td'||type==='th') && (node.blankCell===true || pageId && node.pageRef===pageId && !kids.length);
    if (!nested.length && !owned.length && !alternate && !blankCell) return;
    if (entry instanceof HTMLOListElement && ordered) entry.type=ordered;
    if (typeof node.id==='string') entry.dataset.pdfReadingId=node.id;
    const destination=record(node.localTarget);
    const pageNumber=destination.page;
    if (role==='Link' && typeof pageNumber==='number' && Number.isSafeInteger(pageNumber)
        && pageNumber>0 && pageNumber<=pageCount) {
      entry.tabIndex=0;
      entry.setAttribute('role','link');
      const follow=()=>{ if (entry.isConnected) goTo(pageNumber,stringValue(destination.id)); };
      entry.addEventListener('click',follow);
      entry.addEventListener('keydown',event=>{
        if(event instanceof KeyboardEvent && event.key==='Enter' && !event.repeat) {
          event.preventDefault();
          follow();
        }
      });
    }
    if (type==='li' && nested.some(child=>child.entry.dataset.pdfListLabel!==undefined)) entry.classList.add('pdf-authored-list-label');
    if (role==='Lbl') entry.dataset.pdfListLabel='';
    if (role==='LBody') entry.classList.add('pdf-list-body');
    if (role==='Form') {
      const printField=attributesOf(node,'PrintField');
      const state=stringValue(printField.Checked ?? printField.checked);
      if (printField.Role==='cb' && ['on','off','neutral'].includes(state)) {
        entry.setAttribute('role','checkbox');
        entry.setAttribute('aria-readonly','true');
        entry.setAttribute('aria-checked',state==='neutral' ? 'mixed' : String(state==='on'));
        const description=stringValue(printField.Desc);
        if (description) entry.setAttribute('aria-label',description);
      }
    }
    if (type==='table' && typeof attributes.Summary==='string') entry.setAttribute('aria-description',attributes.Summary);
    if (entry instanceof HTMLTableCellElement) {
      if (type==='th' && typeof attributes.Short==='string') entry.abbr=attributes.Short;
      const scope=stringValue(attributes.Scope).toLowerCase();
      if (type==='th' && ['column','row','both'].includes(scope)) scopes.set(entry,scope);
      if (type==='th' && (scope==='row'||scope==='column')) entry.scope=scope==='column'?'col':'row';
      const headers=isList(attributes.Headers) ? attributes.Headers.map(value=>localHeaders.get(stringValue(value))).filter(Boolean) : [];
      if (headers.length) entry.headers=headers.join(' ');
      const id=localHeaders.get(stringValue(node.structureId));
      if (id) entry.id=id;
      for (const axis of ['Row','Col'] as const) {
        const count=numeric(attributes[axis+'Span']);
        if (Number.isSafeInteger(count) && count>1 && count<=1000) entry[axis==='Row'?'rowSpan':'colSpan']=count;
      }
    }
    const orderedParts = [
      ...owned.map(({item,index})=>({ index, content:stringValue(item.actualText ?? item.text), line:item.readingLine,
        rank:typeof item.readingRank==='number'?item.readingRank:contentIndex.get(record(item.semanticTag).mcid) ?? Infinity })),
      ...nested.map(child=>({index:child.index,content:child.entry,line:undefined,rank:child.rank})),
    ];
    // A block may interleave direct marked content and inline structure elements.
    if (owned.length) orderedParts.sort((a,b)=>a.rank-b.rank || a.index-b.index);
    let previous:unknown;
    for (const part of orderedParts) {
      if (part.line!==undefined && previous!==undefined && previous!==part.line) entry.append(element('br'));
      entry.append(part.content);
      previous=part.line;
    }
    if (alternate && !owned.length && !nested.length) {
      entry.setAttribute('role','img');
      entry.setAttribute('aria-label',alternate);
      const caption=element('figcaption','',alternate);
      caption.setAttribute('aria-hidden','true');
      entry.append(caption);
    }
    return {entry,index:orderedParts.reduce((index,part)=>Math.min(index,part.index),Infinity)};
  }
  for (const root of roots) {
    const branch=build(root);
    if (branch) main.append(branch.entry);
  }
  // Adjacent PDF glyphs are often separate Tj/TJ runs. Present one text
  // node per contiguous span without crossing language or markup boundaries.
  main.normalize();
  main.querySelectorAll('table').forEach((table,index)=>associateTableHeaders(table,index,scopes));
  for (const line of linesOf(untagged)) main.append(element('p','',line));
  appendAccessibleFields(main,snapshot,page,local);
  for (const entry of main.querySelectorAll<HTMLElement>('h1,h2,h3,h4,h5,h6,ol,ul')) {
    entry.tabIndex=-1;
    targets.push(entry);
    navigation.append(new Option(entry.matches('ol,ul') ? local(['列表','List'])+' · '+entry.children[0]?.textContent?.trim()
      : entry.textContent?.trim(),String(targets.length-1)));
  }
  return targets;
}

export function showPdfAccessibleReading(app: Workbench, source: HTMLButtonElement, current: number, pageCount:number,
  load: (page:number, signal:AbortSignal)=>Promise<Fields>, signal: AbortSignal, returnToPage:(page:number)=>void, restricted=false) {
  const local = (caption:Caption)=>officeLabel(app,caption);
  const originalPage=current;
  const title=local(['辅助阅读','Accessible reading']);
  const dialog=element('dialog','pdf-accessible-reading');
  dialog.setAttribute('aria-modal','true');
  const controls=element('div','pdf-accessible-reading-tools');
  const heading=element('strong','',title);
  const navigation=element('select');
  navigation.setAttribute('aria-label',local(['跳到标题或列表','Go to heading or list']));
  navigation.autofocus=true;
  const pageStatus=element('output');
  const quality=element('p','pdf-reading-quality');
  quality.setAttribute('role','status');
  const main=element('article','pdf-accessible-reading-content');
  if (restricted) {
    main.style.userSelect='none';
    for (const type of ['copy','cut','dragstart','contextmenu']) main.addEventListener(type,event=>event.preventDefault(),true);
  }
  const previous=button(local(['上一页','Previous page']),()=>void show(current-1),'chevron-left');
  const next=button(local(['下一页','Next page']),()=>void show(current+1),'chevron-right');
  const close=button(local(['关闭','Close']),()=>dialog.close(),'x');
  controls.append(heading,previous,pageStatus,next,navigation,close);
  dialog.append(controls,quality,main);
  dialog.setAttribute('aria-label',title);
  let targets:HTMLElement[]=[];
  let pending:AbortController|undefined;
  navigation.addEventListener('change',()=>{
    const target=targets[Number(navigation.value)];
    if (!target || navigation.value==='') return;
    target.focus();
    target.scrollIntoView({block:'start'});
    navigation.value='';
  });
  async function show(page:number, focusId?:string) {
    const restoreNavigationFocus=document.activeElement === navigation;
    current=page;
    pending?.abort();
    const controller=new AbortController();
    pending=controller;
    const cancellation=AbortSignal.any([controller.signal,signal]);
    targets=[];
    navigation.replaceChildren(new Option(local(['标题和列表','Headings and lists']),''));
    navigation.disabled=true;
    previous.disabled=page<=1;
    next.disabled=page>=pageCount;
    pageStatus.value=page+' / '+pageCount;
    quality.hidden=true;
    main.replaceChildren();
    dialog.setAttribute('aria-busy','true');
    try {
      const snapshot=await load(page,cancellation);
      if (cancellation.aborted) return;
      const first=records(snapshot.pages)[0] ?? {};
      const inferred=pdfInferredReadingQuality(first);
      quality.hidden=!inferred;
      quality.textContent=inferred ? local(inferred.caption) : '';
      main.lang=stringValue(snapshot.documentLanguage);
      targets=accessiblePage(main,navigation,snapshot,first,local,pageCount,(next,id)=>void show(next,id ?? ''));
      navigation.disabled=!targets.length;
      if (focusId!==undefined) {
        const item=Array.from(main.querySelectorAll<HTMLElement>('[data-pdf-reading-id]'))
          .find(element=>element.dataset.pdfReadingId===focusId) ?? main;
        if (!item.hasAttribute('tabindex')) item.tabIndex=-1;
        item.focus();
        item.scrollIntoView({block:'nearest'});
      }
      if (targets.length && restoreNavigationFocus && document.activeElement===document.body) {
        navigation.focus({preventScroll:true});
      }
      if (!main.childElementCount && !inferred) quality.textContent=local(['本页没有辅助阅读内容','No accessible reading content on this page']);
      if (!main.childElementCount) quality.hidden=false;
    } catch {
      if (!cancellation.aborted) {
        quality.hidden=false;
        quality.textContent=app.tr('pdfPageUnavailable');
      }
    } finally {
      if (!cancellation.aborted) dialog.removeAttribute('aria-busy');
    }
  }
  const remove=()=>{
    pending?.abort();
    dialog.remove();
    signal.removeEventListener('abort',remove);
    if (!signal.aborted) {
      if (current!==originalPage) returnToPage(current);
      source.focus({preventScroll:true});
    }
  };
  dialog.addEventListener('close',remove,{once:true});
  signal.addEventListener('abort',remove,{once:true});
  document.body.append(dialog);
  dialog.showModal();
  void show(current);
}
