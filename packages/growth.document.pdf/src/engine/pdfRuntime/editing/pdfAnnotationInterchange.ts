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
import { setOptionalField, omitUndefined, optionalField, isList } from '@mokrew/contracts/field-values';
import { finiteArray, isRectangle } from './pdfAnnotationCommands.js';
import { pdfPageAt } from '@mokrew/document/pdf/document/pdfPageTree';
import type { ParsedPdfDocument } from '../pdfTypes.js';
import type { ParsedPdfPage, PdfRefValue, PdfStreamValue, PdfValue } from '@mokrew/document/pdf/syntax/pdfValues';
import type { PdfDocumentModel } from '../document/pdfDocumentModel.js';
import { createHash } from 'node:crypto';
import { pdfExchangeIds } from '../document/pdfXfdf.js';
import { isPdfDict, isPdfRef, objectKey } from '@mokrew/document/pdf/syntax/pdfValues';
import { pdfNameValue, pdfNumberArray, resolvePdfValue } from '@mokrew/document/pdf/syntax/pdfValueAccessors';
import { decodePdfTextString } from '@mokrew/document/pdf/syntax/pdfTextString';
import { pdfAnnotationCanHavePopup } from '../document/pdfAnnotationTypes.js';
import { wrapPdfAuthoredContentDraft } from './pdfAuthoredContentDraft.js';
import { readPdfFileAttachmentBytes } from '../document/pdfAttachmentStructure.js';
import { type XfdfAnnotation, type XfdfRect, parsePdfXfdfAnnotations, serializePdfXfdfAnnotations, xfdfSubtype } from '../document/pdfXfdfAnnotations.js';
import { createPdfCaretAnnotationAppearanceStream, pdfCaretAnnotationStyle, PDF_CARET_SYMBOLS } from './pdfCaretAnnotationEditing.js';
import { createPdfFreeTextAppearanceStream, pdfFreeTextDefaultAppearance, pdfFreeTextStyle } from './pdfFreeTextEditing.js';
import { createPdfInkAppearanceStream } from './pdfInkEditing.js';
import { createPdfRedactAnnotationAppearanceStream, pdfRedactAnnotationStyle } from './pdfRedactAnnotationEditing.js';
import { createPdfShapeAnnotationAppearanceStream, PDF_SHAPE_ANNOTATION_TYPES, pdfShapeAnnotationStyle } from './pdfShapeAnnotationEditing.js';
import { createPdfStampAnnotationAppearanceStream, pdfStampAnnotationStyle } from './pdfStampAnnotationEditing.js';
import { createPdfNoteAppearance } from './pdfTextAnnotationEditing.js';
import { createPdfFileAttachmentAppearanceStream, createPdfFileAttachmentFileSpec, pdfFileAttachmentAnnotationStyle } from './pdfFileAttachmentAnnotationEditing.js';
import { validatePdfAttachmentContentType, validatePdfAttachmentFilename } from './pdfAttachmentEditing.js';
import { encodeFormValue as encodeText } from './pdfTextAppearanceEditing.js';
import { createPdfTextMarkupAppearanceStream, PDF_TEXT_MARKUP_TYPES, pdfTextMarkupRect, validatePdfTextMarkupQuadPoints } from './pdfTextMarkupEditing.js';
import { setPdfNormalAppearance } from './pdfSessionMutationValues.js';
import { maxPdfObjectNumber, pdfDict as dict, pdfName as name, pdfRef as ref } from '@mokrew/document/pdf/syntax/pdfObjectValues';

type Entries = Record<string, PdfValue>;
type PageAnnotation = {
  page: ParsedPdfPage;
  ref?: PdfRefValue;
  id: string;
  subtype: string;
  name?: string;
  entries: Entries;
  get(key: string): PdfValue | undefined;
};
type ImportedAnnotation = {
  item: XfdfAnnotation;
  page: ParsedPdfPage;
  target: PdfRefValue;
  current?: PageAnnotation;
  parent?: PdfRefValue;
  popup?: PdfRefValue;
  reply?: PdfValue;
};
export type AnnotationImport = {dataBase64: string; pageNumbers?: readonly number[]};
export type AnnotationExport = {
  pageNumbers?: readonly number[];
  annotationIds?: readonly string[];
  includeThreads?: boolean;
  preview?: boolean;
};
function refId(value: PdfRefValue): string;
function refId(value: PdfValue | undefined): string | undefined;
function refId(value: PdfValue | undefined) {
  return isPdfRef(value) ? objectKey(value.objectNumber, value.generationNumber) : undefined;
}
function locked(item: PageAnnotation) {
  const flags = item.get('F');
  return typeof flags === 'number' && (flags & (64|128|512)) !== 0;
}
const identity = (page: number, name: string | undefined) => JSON.stringify([page, name]);
const geometryFields = [['quadPoints', 'QuadPoints'], ['linePoints', 'L'], ['vertices', 'Vertices'], ['inset', 'RD']] as const;
const textFields = [['name', 'NM'], ['title', 'T'], ['subject', 'Subj'], ['contents', 'Contents'],
  ['createdAt', 'CreationDate'], ['modifiedAt', 'M'], ['state', 'State'], ['stateModel', 'StateModel'],
  ['richText', 'RC'], ['defaultAppearance', 'DA'], ['defaultStyle', 'DS'], ['overlayText', 'OverlayText']] as const;
const numberFields = [['flags', 'F'], ['opacity', 'CA'], ['justification', 'Q']] as const;
const booleanFields = [['open', 'Open'], ['repeat', 'Repeat']] as const;
const nameFields = [['iconName', 'Name'], ['symbol', 'Sy'], ['intent', 'IT'], ['replyType', 'RT']] as const;
function rgb(value: PdfValue | undefined, fallback: number[]): number[];
function rgb(value: PdfValue | undefined): number[] | undefined;
function rgb(value: PdfValue | undefined, fallback?: number[]) {
  if (!finiteArray(value)) return fallback;
  if (value.length===3) return value;
  const [gray,,,black]=value;
  if (value.length===1 && gray!==undefined) return [gray,gray,gray];
  if (value.length===4 && black!==undefined) return value.slice(0,3).map(channel=>(1-channel)*(1-black));
  return fallback;
}
const resolve = (document: Pick<PdfDocumentModel, "objects">, value: PdfValue | undefined) => resolvePdfValue(document.objects, value);
const comparisons = (value: unknown) => JSON.stringify(value, (_key, item:unknown) => typeof item === 'number' ? Number(item.toFixed(6)) : item);

function pageAnnotations(document: Pick<PdfDocumentModel, "objects">, pages: ParsedPdfPage[]) {
  const byPage = new Map<number, PageAnnotation[]>();
  for (const page of pages) {
    const array = resolve(document, page.dict.entries.Annots);
    byPage.set(page.pageNumber, !isList(array) ? [] : array.flatMap((value, index) => {
      const annotation = resolve(document, value);
      if (!isPdfDict(annotation)) return [];
      const { entries } = annotation;
      const get = (key: string) => resolve(document, entries[key]);
      const subtype = pdfNameValue(get('Subtype'));
      return subtype ? [{ page, ...(isPdfRef(value) ? { ref: value } : {}), id: 'annot:' + (refId(value)?.replace(' ', ':') ?? page.pageNumber + ':' + index),
        subtype, ...optionalField('name', decodePdfTextString(get('NM'))), get, entries }] : [];
    }));
  }
  return byPage;
}

function unboundAppearance(appearance: PdfStreamValue, rendered: XfdfRect, target: XfdfRect) {
  if (rendered.every((value, index) => value === target[index])) return appearance;
  const dx = Number((rendered[0] - target[0]).toFixed(6));
  const dy = Number((rendered[1] - target[1]).toFixed(6));
  return wrapPdfAuthoredContentDraft(appearance, [
    { operator: 'q', operands: [] },
    { operator: 'cm', operands: [1, 0, 0, 1, dx, dy] },
  ], [{ operator: 'Q', operands: [] }],
  { ...appearance.dict.entries, BBox: [0, 0, target[2] - target[0], target[3] - target[1]] });
}

function buildAnnotation(data: XfdfAnnotation, entries: Entries, original: Entries) {
  Object.assign(entries, { Type: name('Annot'), Subtype: name(data.subtype), Rect: data.rect });
  for (const [field, key] of textFields) if (data[field] !== undefined) entries[key] = encodeText(data[field]);
  for (const [field, key] of [...geometryFields, ...numberFields, ...booleanFields]) if (data[field] !== undefined) entries[key] = data[field];
  for (const [field, key] of nameFields) if (data[field] !== undefined) entries[key] = name(data[field]);
  if (data.color) entries.C = data.color;
  if (data.interiorColor) entries.IC = data.interiorColor;
  if (data.lineEndings) entries.LE = data.lineEndings.map(name);
  if (data.inkList) entries.InkList = data.inkList;
  if (data.inReplyTo && !entries.RT) entries.RT = name('R');
  if (data.stateModel && data.flags === undefined) entries.F = 2;
  entries.F ??= data.subtype === 'Popup' ? 0 : 4;
  if (data.width !== undefined || data.style !== undefined || data.dash) {
    if (data.style !== undefined && !['S', 'D', 'B', 'I', 'U'].includes(data.style)) throw new TypeError('Unsupported XFDF border style: ' + data.style);
    const previous = isPdfDict(original.BS) ? original.BS.entries : {};
    const style = data.style ?? pdfNameValue(previous.S) ?? (data.dash ? 'D' : 'S');
    const bs: Entries = { ...previous, Type: name('Border'), W: data.width ?? previous.W ?? 1, S: name(style) };
    if (data.dash) bs.D = data.dash;
    else if (style !== 'D') delete bs.D;
    entries.BS = dict(bs);
  }
  const resolved: Entries = { ...original, ...entries };
  if (!data.width && !data.style && !data.dash && original.BS) resolved.BS = original.BS;
  for (const key of ['C', 'IC', 'LE', 'L', 'Vertices', 'InkList', 'CA', 'DA']) {
    if (entries[key] === original[key] || isPdfRef(entries[key])) {
      const value = original[key];
      if (value !== undefined) resolved[key] = value;
      else delete resolved[key];
    }
  }
  return resolved;
}

function appearanceFor(data: XfdfAnnotation, entries: Entries, source: Entries) {
  const type = data.subtype;
  const rect = data.rect;
  const opacity = typeof source.CA === 'number' ? source.CA : 1;
  const border = isPdfDict(source.BS) ? source.BS.entries : undefined;
  const width = typeof border?.W === 'number' ? border.W : undefined;
  if (type === 'Popup' || data.stateModel) return undefined;
  if (PDF_TEXT_MARKUP_TYPES.includes(type)) {
    if (!data.quadPoints) throw new TypeError('Missing XFDF markup quadrilaterals');
    validatePdfTextMarkupQuadPoints(data.quadPoints);
    const appearance = createPdfTextMarkupAppearanceStream(type, data.quadPoints, rgb(source.C, [1, .92, .2]), source.CA ?? .35);
    return unboundAppearance(appearance, pdfTextMarkupRect(data.quadPoints), rect);
  }
  if (PDF_SHAPE_ANNOTATION_TYPES.includes(type)) {
    const style = pdfShapeAnnotationStyle(omitUndefined({ shapeType: type, width, color: rgb(source.C),
      fillColor: rgb(source.IC), opacity }), source);
    return createPdfShapeAnnotationAppearanceStream({ ...style, rect });
  }
  if (type === 'Ink') {
    return createPdfInkAppearanceStream({ rect, ...optionalField('inkList', data.inkList), color: rgb(source.C) ?? [.15, .35, .8],
      opacity, width: width ?? 1 });
  }
  if (type === 'Text') {
    entries.Name ??= name(data.inReplyTo ? 'Comment' : 'Note');
    return createPdfNoteAppearance(rect, rgb(source.C, [1, .82, 0]), opacity, Boolean(data.inReplyTo));
  }
  if (type === 'FreeText') {
    const style = pdfFreeTextStyle(omitUndefined({ text: decodePdfTextString(source.Contents) ?? '', color: rgb(source.C), fillColor: rgb(source.IC), opacity }), source);
    entries.DA ??= pdfFreeTextDefaultAppearance(style);
    return createPdfFreeTextAppearanceStream(style);
  }
  if (type === 'Stamp') {
    const style = pdfStampAnnotationStyle({ ...optionalField('color', rgb(source.C)), opacity }, source);
    entries.Name ??= name(style.stampName);
    return createPdfStampAnnotationAppearanceStream(style);
  }
  if (type === 'Caret') {
    if (data.symbol && !PDF_CARET_SYMBOLS.includes(data.symbol)) throw new TypeError('Unsupported XFDF caret symbol: ' + data.symbol);
    const style = pdfCaretAnnotationStyle({ ...optionalField('color', rgb(source.C)), opacity }, source);
    entries.Sy ??= name(style.symbol);
    return createPdfCaretAnnotationAppearanceStream(style);
  }
  if (type === 'Redact') {
    return createPdfRedactAnnotationAppearanceStream(pdfRedactAnnotationStyle({ ...optionalField('color', rgb(source.C)), opacity }, source));
  }
  if (type === 'FileAttachment') {
    const style = pdfFileAttachmentAnnotationStyle({}, source);
    entries.Name ??= name(style.iconName);
    return createPdfFileAttachmentAppearanceStream(style);
  }
  return undefined;
}

function readAnnotationImport(model: PdfDocumentModel,command: AnnotationImport) {
  const base64 = command.dataBase64;
  if (typeof base64 !== 'string' || !base64 || base64.length > 12_000_000 || !/^[A-Za-z0-9+/]+={0,2}$/u.test(base64)) {
    throw new TypeError('A supported XFDF annotation file is required');
  }
  const bytes=Buffer.from(base64,'base64');
  if(bytes.toString('base64').replace(/=+$/u,'')!==base64.replace(/=+$/u,''))throw new TypeError('Invalid XFDF encoding');
  const items = parsePdfXfdfAnnotations(bytes,model);
  const anonymous=new Map<string,number>();
  for(const item of items){
    if(item.name)continue;
    const key=createHash('sha256').update(JSON.stringify(item)).digest('hex');
    const index=(anonymous.get(key)??0)+1;
    anonymous.set(key,index);
    item.name='mokrew-anonymous-'+key+'-'+index;
  }
  if (!items.length) throw new TypeError('XFDF contains no annotations');
  return items;
}

export function previewPdfAnnotationImport(model: PdfDocumentModel, command: AnnotationImport) {
  const items=readAnnotationImport(model,command);
  const pages=model.getPages();
  const existing=pageAnnotations(model,pages);
  const targets=new Map<string,PageAnnotation|null>(),incoming=new Map<string,XfdfAnnotation|null>();
  for(const [page,entries] of existing)for(const entry of entries){
    const name=entry.name||entry.ref&&'mokrew-'+refId(entry.ref).replace(' ','-');
    if(!name)continue;
    const key=identity(page,name);
    targets.set(key,targets.has(key)?null:entry);
  }
  for(const item of items){
    const key=identity(item.pageNumber,item.name);
    incoming.set(key,incoming.has(key)?null:item);
  }
  const rows=items.map(item=>{
    const key=identity(item.pageNumber,item.name),current=targets.get(key);
    const replyKey=item.inReplyTo&&identity(item.pageNumber,item.inReplyTo);
    const parent=replyKey&&(incoming.has(replyKey)?incoming.get(replyKey):targets.get(replyKey));
    const reason=!pages[item.pageNumber-1]?'missing-page':
      current===null||incoming.get(key)===null?'duplicate':
      current&&(current.subtype!==item.subtype||!current.ref)?'type':
      current&&locked(current)?'locked':
      replyKey&&(!parent||!pdfAnnotationCanHavePopup(parent.subtype))?'missing-parent':undefined;
    return {page:item.pageNumber,name:item.name,author:item.title,subtype:item.subtype,
      reply:item.inReplyTo,result:reason?'conflict':current?'update':'add',...(reason?{reason}:{})};
  });
  try { buildPdfAnnotationImport(model,command);return {rows,ready:true} }
  catch (error) { return {rows,ready:false,error:error instanceof Error?error.message:String(error)} }
}

export function buildPdfAnnotationImport(model: PdfDocumentModel, command: AnnotationImport) {
  const items=readAnnotationImport(model,command);
  const scope=command.pageNumbers;
  if (scope!==undefined && (!isList(scope) || !scope.length || new Set(scope).size!==scope.length || !scope.every(page=>Number.isSafeInteger(page) && page>0))) {
    throw new RangeError('Choose the XFDF annotation pages to import');
  }
  if(scope?.some(page=>page>model.getPages().length||!items.some(item=>item.pageNumber===page)))
    throw new RangeError('选择的批注页不在交换文件或目标文档中。');
  const selected=scope ? items.filter(item=>scope.includes(item.pageNumber)) : items;
  if (!selected.length) throw new RangeError('No XFDF annotations match the selected pages');
  const pages = model.getPages();
  const byPage = pageAnnotations(model, pages);
  const existing = new Map<string, PageAnnotation | null>();
  const byRef = new Map<string, PageAnnotation>();
  for (const entry of [...byPage.values()].flat()) {
    if (entry.ref) byRef.set(refId(entry.ref), entry);
    const name=entry.name||entry.ref&&'mokrew-'+refId(entry.ref).replace(' ','-');
    if (!name) continue;
    const key = identity(entry.page.pageNumber, name);
    existing.set(key, existing.has(key) ? null : entry);
  }
  const byName = new Map<string, ImportedAnnotation>();
  const planned = new Map<string, ImportedAnnotation>();
  const additions = new Map<number, PdfRefValue[]>();
  const objectChanges: {ref: PdfRefValue; value: PdfValue}[] = [];
  const add = (ref: PdfRefValue, value: PdfValue) => objectChanges.push({ ref, value });
  let ordinal = maxPdfObjectNumber(model);
  const next = () => ref(++ordinal);
  function bind(item: XfdfAnnotation, parent?: PdfRefValue, existingPopup?: PageAnnotation) {
    const page = pages[item.pageNumber - 1];
    if (!page || !isPdfRef(page.pageRef)) throw new RangeError('XFDF annotation page does not exist: ' + item.pageNumber);
    const key = item.name ? identity(item.pageNumber, item.name) : undefined;
    if (key && (byName.has(key) || existing.get(key) === null)) throw new TypeError('Ambiguous XFDF annotation name: ' + item.name);
    const current = key ? existing.get(key) ?? existingPopup : existingPopup;
    if (current && (current.subtype !== item.subtype || !current.ref)) throw new TypeError('XFDF annotation name is already used: ' + item.name);
    if (current && locked(current)) throw new Error('A read-only or locked annotation cannot be changed: ' + item.name);
    if(parent && current && refId(current.entries.Parent)!==refId(parent))
      throw new TypeError('XFDF popup belongs to a different annotation');
    const target = current?.ref ?? next();
    if(planned.has(refId(target)))throw new TypeError('Duplicate XFDF annotation target');
    const entry: ImportedAnnotation = omitUndefined({ item, parent, target, current, page });
    planned.set(refId(target), entry);
    if (key) byName.set(key, entry);
    if (!current) {
      const refs = additions.get(page.pageNumber) ?? [];
      refs.push(target);
      additions.set(page.pageNumber, refs);
    }
    if (item.popup) {
      if (!pdfAnnotationCanHavePopup(item.subtype)) throw new TypeError('XFDF annotation type cannot have a popup: ' + item.subtype);
      const popupKey = refId(current?.entries.Popup);
      entry.popup = bind(item.popup, target, popupKey ? byRef.get(popupKey) : undefined);
    }
    return target;
  }
  selected.forEach(item => bind(item));
  for (const entry of planned.values()) {
    const { item, current } = entry;
    if (item.inReplyTo) {
      const key = identity(item.pageNumber, item.inReplyTo);
      const parent = byName.get(key);
      const known = existing.get(key);
      setOptionalField(entry, 'reply', parent?.target ?? known?.ref);
      const parentType = parent?.item.subtype ?? known?.subtype;
      if (!entry.reply || !parentType || !pdfAnnotationCanHavePopup(parentType)) {
        throw new TypeError('Unknown XFDF annotation reply target: ' + item.inReplyTo);
      }
    } else {
      setOptionalField(entry, 'reply', current?.entries.IRT);
    }
  }
  for (const entry of planned.values()) {
    const visited = new Set([refId(entry.target)]);
    let key = refId(entry.reply);
    while (key) {
      if (visited.has(key)) throw new TypeError('Circular XFDF annotation reply');
      visited.add(key);
      key = refId(planned.has(key) ? planned.get(key)?.reply : byRef.get(key)?.entries.IRT);
    }
  }
  for (const entry of planned.values()) {
    const { item, parent, target, current, page, popup, reply } = entry;
    const source: Entries = {};
    if (current) for (const key of Object.keys(current.entries)) {
      const value = current.get(key);
      if (value !== undefined) source[key] = value;
    }
    const entries: Entries = { ...current?.entries, P: page.pageRef };
    const prepared = buildAnnotation(item, entries, source);
    if (parent) entries.Parent = parent;
    if (popup) entries.Popup = popup;
    if (reply) entries.IRT = reply;
    if (item.attachment) {
      const { filename, contentType, bytes } = item.attachment;
      validatePdfAttachmentFilename(filename);
      validatePdfAttachmentContentType(contentType);
      const stored = current && readPdfFileAttachmentBytes(model, entries.FS);
      if (!stored || stored.filename !== filename || stored.contentType !== contentType
        || !Buffer.from(bytes).equals(stored.bytes)) {
        entries.FS = createPdfFileAttachmentFileSpec({ filename, ...(contentType !== undefined && { contentType }), dataBase64: Buffer.from(bytes).toString('base64') }, { nextRef: next, addObject: add });
      }
    }
    const rebuild = !entries.AP || ['Rect', 'C', 'IC', 'CA', 'BS', 'L', 'LE', 'Vertices', 'InkList', 'QuadPoints', 'DA', 'Name', 'Sy']
      .concat(item.subtype === 'FreeText' ? ['Contents'] : []).some(key => comparisons(prepared[key]) !== comparisons(source[key]));
    if (rebuild) {
      const appearance = appearanceFor(item, entries, prepared);
      if (appearance) {
        const appearanceRef = next();
        add(appearanceRef, appearance);
        setPdfNormalAppearance(model, entries, appearanceRef);
      }
    }
    add(target, dict(entries));
  }
  for (const [pageNumber, refs] of additions) {
    const page = pdfPageAt(pages, pageNumber);
    const previous = resolve(model, page.dict.entries.Annots);
    add(page.pageRef, dict({ ...page.dict.entries, Annots: [...(isList(previous) ? previous : []), ...refs] }));
  }
  return { objects: objectChanges };
}

export function exportPdfAnnotations(document: ParsedPdfDocument, selection: AnnotationExport, filename: string) {
  const all = pageAnnotations(document, document.pages);
  const pages = selection?.pageNumbers;
  if (!isList(pages) || !pages.length || pages.some(page => !Number.isSafeInteger(page) || !all.has(page))) {
    throw new RangeError('PDF annotation export requires valid selected pages');
  }
  const active = new Set(pages);
  const index = [...all.values()].flat();
  const byRef = new Map(index.filter(item => item.ref).map(item => [refId(item.ref), item]));
  const requested = selection?.annotationIds;
  if (requested !== undefined && (!isList(requested) || !requested.length
    || requested.some(id => typeof id !== 'string' || !index.some(item => item.id === id && active.has(item.page.pageNumber))))) {
    throw new RangeError('PDF annotation export selection no longer exists');
  }
  const ids = requested && new Set(requested);
  const selected = new Set(index.filter(item => active.has(item.page.pageNumber)
    && (ids ? ids.has(item.id) : !['Popup', 'Widget', 'Link'].includes(item.subtype))));
  for (const entry of selected) {
    const relation = refId(entry.entries.IRT ?? entry.entries.Parent);
    if (!relation) continue;
    const parent = byRef.get(relation);
    if (!parent || parent.page !== entry.page) throw new Error('An exported reply or popup has no parent on the same page');
    selected.add(parent);
  }
  if(selection?.includeThreads===true){
    // Only follow actual reply references. A matching author or name alone
    // never brings another discussion into a filtered export.
    const children=new Map<PageAnnotation, PageAnnotation[]>();
    for(const item of index){
      const parent=byRef.get(refId(item.entries.IRT));
      if(!parent||parent.page!==item.page)continue;
      const replies=children.get(parent) ?? [];
      replies.push(item);
      children.set(parent,replies);
    }
    for(const entry of selected)for(const child of children.get(entry)??[])selected.add(child);
  }
  const unsupported = [...selected].filter(item => !xfdfSubtype(item.subtype.toLowerCase()));
  if (unsupported.length) throw new TypeError('XFDF export cannot represent these annotations: ' + [...new Set(unsupported.map(item => item.subtype))].join(', '));
  const output = index.filter(item => selected.has(item) && item.subtype !== 'Popup');
  if (!output.length) throw new Error('There are no annotations in the selected export range');
  const named = new Map<string, string>();
  for (const item of index) if (item.ref) {
    const key = refId(item.ref);
    named.set(key, item.name || 'mokrew-' + key.replace(' ', '-'));
  }
  function snapshot(entry: PageAnnotation, parent: boolean): XfdfAnnotation {
    const { get, page } = entry;
    const subtype = xfdfSubtype(entry.subtype.toLowerCase());
    if (!subtype) throw new TypeError('Unsupported XFDF annotation: ' + entry.subtype);
    const rect = pdfNumberArray(get('Rect'));
    if (!isRectangle(rect)) throw new TypeError('PDF annotation has no valid rectangle: ' + entry.id);
    const item: XfdfAnnotation = { subtype, pageNumber: page.pageNumber, rect };
    for (const [field, key] of textFields) setOptionalField(item, field, decodePdfTextString(get(key)));
    for (const [field, key] of numberFields) {
      const value = get(key);
      if (typeof value === 'number') item[field] = value;
    }
    for (const [field, key] of booleanFields) {
      const value = get(key);
      if (typeof value === 'boolean') item[field] = value;
    }
    for (const [field, key] of nameFields) setOptionalField(item, field, pdfNameValue(get(key)) || undefined);
    for (const [field, key] of geometryFields) setOptionalField(item, field, pdfNumberArray(get(key)) ?? undefined);
    if (entry.ref) setOptionalField(item, 'name', named.get(refId(entry.ref)) ?? item.name);
    setOptionalField(item, 'color', pdfNumberArray(get('C')) ?? undefined);
    setOptionalField(item, 'interiorColor', pdfNumberArray(get('IC')) ?? undefined);
    const endings = get('LE');
    if (isList(endings) && endings.length === 2) {
      const label = (value: PdfValue | undefined) => pdfNameValue(resolve(document, value)) ?? 'None';
      item.lineEndings = [label(endings[0]),label(endings[1])];
    }
    const strokes = get('InkList');
    if (isList(strokes)) item.inkList = strokes.map(path => pdfNumberArray(resolve(document, path))).filter(finiteArray);
    const bs = get('BS');
    if (isPdfDict(bs)) {
      const width = resolve(document, bs.entries.W);
      if (typeof width === 'number') item.width = width;
      setOptionalField(item, 'style', pdfNameValue(resolve(document, bs.entries.S)) ?? undefined);
      setOptionalField(item, 'dash', pdfNumberArray(resolve(document, bs.entries.D)) ?? undefined);
    }
    const replyKey = refId(entry.entries.IRT);
    if (replyKey) setOptionalField(item, 'inReplyTo', named.get(replyKey));
    if (subtype === 'FileAttachment') {
      const file = readPdfFileAttachmentBytes(document, entry.entries.FS);
      if (!file) throw new TypeError('PDF file attachment has no embedded resource: ' + entry.id);
      item.attachment = file;
    }
    const popup = byRef.get(refId(entry.entries.Popup));
    if (!parent && popup?.subtype === 'Popup' && popup.page === page) item.popup = snapshot(popup, true);
    return item;
  }
  const entries=output.map(item=>snapshot(item,false));
  const xfdf=serializePdfXfdfAnnotations(entries,filename,pdfExchangeIds(document.model));
  if(selection.preview===true) return {xfdf,rows:entries.map(item=>({
    page:item.pageNumber,name:item.name,author:item.title,subtype:item.subtype,reply:item.inReplyTo,
  }))};
  return xfdf;
}
