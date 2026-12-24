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
import { optionalField, isList, isObject } from '@mokrew/contracts/field-values';
import { type PdfValue, isPdfRef } from '@mokrew/document/pdf/syntax/pdfValues';
import { extractPdfNamedDestinations } from './pdfDestinationStructure.js';
import { collectPdfNameTree, pdfStructureRefSnapshot, pdfStructureResolvedArray, pdfStructureResolvedDict } from './pdfDocumentStructureHelpers.js';
import { pdfStructureActionSnapshot } from './pdfActionStructure.js';
import type { PdfDocumentModel } from './pdfDocumentModel.js';

const definitions = {
  GoTo:['1.1'], GoToR:['1.1'], GoToE:['1.6'], GoToDp:['2.0'],
  Launch:['1.1'], Thread:['1.1'], URI:['1.1'], Sound:['1.2','2.0'], Movie:['1.2','2.0'],
  Hide:['1.2'], Named:['1.2'], SubmitForm:['1.2'], ResetForm:['1.2'], ImportData:['1.2'],
  JavaScript:['1.3'], SetOCGState:['1.5'], Rendition:['1.5'], Trans:['1.5'], GoTo3DView:['1.6'],
  RichMediaExecute:['2.0',undefined,'ADBE ExtensionLevel 3'], NOP:['1.2','1.2'], SetState:['1.2','1.2'],
};

const documentEvents: Record<string,string> = {
  WC:'before-close', WS:'before-save', DS:'after-save', WP:'before-print', DP:'after-print',
};
const pageEvents: Record<string,string> = { O:'page-open', C:'page-close' };
const annotationEvents: Record<string,string> = {
  E:'pointer-enter', X:'pointer-exit', D:'pointer-down', U:'pointer-up',
  Fo:'focus', Bl:'blur', PO:'page-open', PC:'page-close', PV:'page-visible', PI:'page-invisible',
};
const fieldEvents: Record<string,string> = { K:'keystroke', F:'format-value', V:'validate-value', C:'calculate-value' };

type Entries = Record<string, PdfValue>;
type Scope = 'document' | 'page' | 'annotation' | 'field' | 'outline' | 'name-tree' | 'presentation';
type Trigger = { scope: Scope; key: string; event: string; owner?: string; page?: number; name?: string };
type Action = NonNullable<ReturnType<typeof pdfStructureActionSnapshot>>;
type Continuation = { event:'after-action'; after:string; action:string; order:number };

function continuations(action:Action): Continuation[] {
  const chain=isList(action.linkedActions) ? [action,...action.linkedActions.filter(isObject)] : [];
  return chain.flatMap(node=>{
    const after=node.id;
    if (typeof after!=='string' || !isList(node.next)) return [];
    return node.next.flatMap((target:unknown,index:number): Continuation[] =>
      typeof target==='string' ? [{event:'after-action',after,action:target,order:index+1}] : []);
  });
}

export function extractPdfActionRegistry(document: PdfDocumentModel, signal?: AbortSignal) {
  const destinations = extractPdfNamedDestinations(document);
  const actions: {trigger:Trigger; action:Action; continuations?:Continuation[]}[] = [];
  let steps = 0;
  let limited = false;
  function available() {
    if (steps % 512 === 0) signal?.throwIfAborted();
    if (++steps <= 65_536 && actions.length < 4096) return true;
    limited=true;
    return false;
  }
  const ref = (value:PdfValue | undefined) => isPdfRef(value) ? pdfStructureRefSnapshot(value) : undefined;
  const get = (value:PdfValue | undefined) => pdfStructureResolvedDict(document,value)?.entries;
  function add(value:PdfValue | undefined, trigger:Trigger) {
    if (value === undefined || !available()) return;
    const action=pdfStructureActionSnapshot(document,value,destinations);
    if (!action) return;
    const followUp=continuations(action);
    if (action.limited===true) limited=true;
    actions.push({trigger,action,...(followUp.length ? {continuations:followUp} : {})});
  }
  function additional(container:PdfValue | undefined, events:Record<string,string>, owner:Omit<Trigger,'key'|'event'>, excluded?:Record<string,string>) {
    for (const [key,value] of Object.entries(get(container) ?? {})) {
      if (!available()) break;
      if (Object.hasOwn(excluded ?? {},key)) continue;
      add(value,{...owner,key,event:Object.hasOwn(events,key) ? events[key] ?? 'unrecognized' : 'unrecognized'});
    }
  }
  function follow(root:PdfValue | undefined, links:(value:Entries)=>(PdfValue|undefined)[], visit:(value:Entries,owner?:string)=>void) {
    const pending=[root];
    const visited=new Set<Entries>();
    while (pending.length && available()) {
      const value=pending.pop();
      const entries=get(value);
      if (!entries || visited.has(entries)) continue;
      visited.add(entries);
      visit(entries,ref(value));
      const children=links(entries);
      const count=Math.min(children.length,65_536-pending.length);
      if (count<children.length) limited=true;
      for (let index=count-1; index>=0; index--) pending.push(children[index]);
    }
  }
  function presentationActions(value:PdfValue | undefined, trigger:Trigger) {
    const items: PdfValue[] = pdfStructureResolvedArray(document,value);
    if (items.length) {
      for (const item of items) {
        if (!available()) break;
        add(item,trigger);
      }
    } else add(value,trigger);
  }
  const catalog = document.catalog.entries;
  add(catalog.OpenAction,{scope:'document',key:'OpenAction',event:'document-open'});
  additional(catalog.AA,documentEvents,{scope:'document'});
  for (const page of document.getPages()) {
    if (!available()) break;
    const pageNumber=page.pageNumber;
    const entries=page.dict.entries;
    additional(entries.AA,pageEvents,{scope:'page',page:pageNumber,...optionalField('owner', ref(page.pageRef))});
    for (const value of pdfStructureResolvedArray(document,entries.Annots)) {
      if (!available()) break;
      const annotation=get(value);
      if (!annotation) continue;
      const owner: Omit<Trigger,'key'|'event'>={scope:'annotation',page:pageNumber,...optionalField('owner', ref(value))};
      add(annotation.A,{...owner,key:'A',event:'activate'});
      additional(annotation.AA,annotationEvents,owner,fieldEvents);
    }
    follow(entries.PresSteps, step=>[step.Next,step.Prev],(step,owner)=>{
      presentationActions(step.NA,{scope:'presentation',page:pageNumber,...(owner !== undefined && { owner }),key:'NA',event:'step-forward'});
      presentationActions(step.PA,{scope:'presentation',page:pageNumber,...(owner !== undefined && { owner }),key:'PA',event:'step-backward'});
    });
  }
  const fields = pdfStructureResolvedArray(document,get(catalog.AcroForm)?.Fields);
  for (const field of fields) {
    if (!available()) break;
    follow(field,entry=>pdfStructureResolvedArray(document,entry.Kids),(entries,owner)=>{
      additional(entries.AA,fieldEvents,{scope:'field',...(owner !== undefined && { owner })},annotationEvents);
    });
  }
  follow(get(catalog.Outlines)?.First,item=>[item.First,item.Next],(entries,owner)=>{
    add(entries.A,{scope:'outline',...(owner !== undefined && { owner }),key:'A',event:'activate'});
  });
  const javaScript = get(catalog.Names)?.JavaScript;
  if (javaScript !== undefined) {
    for (const {name,value} of collectPdfNameTree(document,javaScript).entries) {
      if (!available()) break;
      add(value,{scope:'name-tree',key:'JavaScript',event:'document-open',name});
    }
  }
  return {
    definitions:Object.entries(definitions).map(([type,[since,deprecated,extension]])=>({
      type,since,...(deprecated ? since===deprecated ? {onlyVersion:since} : {deprecated} : {}),...(extension ? {extension} : {}),
    })),
    actions,limited,
  };
}
