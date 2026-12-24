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
import { itemAt, isList } from '@mokrew/contracts/field-values';
import { certifiedFillPages } from './pdfCertifiedFields.js';
import { isDeepStrictEqual } from 'node:util';
import { PdfObjectParser } from '@mokrew/document/pdf/syntax/objectParser/pdfObjectParser';
import { parsePdfIndirectObjectAt } from '@mokrew/document/pdf/syntax/objectParser/pdfIndirectObjectParser';
import { pdfNameValue } from '@mokrew/document/pdf/syntax/pdfValueAccessors';
import { isPdfDict, isPdfRef, isPdfStream, objectKey } from '@mokrew/document/pdf/syntax/pdfValues';
import type { PdfDocumentModel } from './pdfDocumentModel.js';

const annotationTypes = new Set([
  'Text', 'Link', 'FreeText', 'Line', 'Square', 'Circle', 'Polygon', 'PolyLine', 'Highlight', 'Underline',
  'Squiggly', 'StrikeOut', 'Stamp', 'Caret', 'Ink', 'Popup', 'FileAttachment', 'Redact', 'Projection',
]);
const annotationLinks = new Set(['P', 'Parent', 'Popup', 'IRT', 'Dest', 'A', 'AA', 'StructParent', 'OC']);
const allowedRelationLinks = new Set(['Parent', 'Popup', 'IRT']);
const layoutKeys = ['Contents', 'Resources', 'MediaBox', 'CropBox', 'BleedBox', 'TrimBox', 'ArtBox', 'Rotate', 'UserUnit', 'Group'];

type Status = 'permitted-form-fill' | 'unchanged' | 'permitted-annotations' | 'forbidden-annotations' | 'forbidden-page-content' | 'approval-signatures' | 'inconclusive';
type Scope = { status: Status; pages?: number[]; annotationObjects?: number };
type Ref = { objectNumber: number; generationNumber: number };
type Dict = { entries: Record<string, unknown> };
type Page = { pageRef: Ref; pageNumber: number; dict: Dict; resources: unknown; mediaBox: unknown; cropBox: unknown; rotation: number };
type Witness = { pages: Map<string, number>; arrays: Set<string>; roots: Set<string>; objects: Set<string> };
type XrefEntry = { kind: string; offset?: number; objectStreamNumber?: number; objectStreamGenerationNumber?: number };
type Section = { kind: string; startOffset: number; endOffset?: number; entries: Map<string, XrefEntry> };
type Revision = { startOffset: number; sections: Section[] };

function reference(value: unknown): string | undefined {
  if (!isPdfRef(value)) return undefined;
  const ref = value;
  return objectKey(ref.objectNumber, ref.generationNumber);
}

function valueWithoutSource(value: unknown): unknown {
  if (!isPdfStream(value)) return value;
  const { dict, data } = value;
  return { dict, data };
}

function scopeBudget(signal: Pick<AbortSignal,'throwIfAborted'> | undefined) {
  let steps = 0;
  return () => {
    if (steps % 1024 === 0) signal?.throwIfAborted();
    if (++steps > 1_000_000) throw new RangeError('PDF certification scope exceeds the analysis limit');
  };
}

function reachable(document: PdfDocumentModel, roots: unknown[], step: () => void, startAtAnnotation = false): Set<string> {
  const found = new Set<string>();
  const pending = roots.map(value => ({ value, annotation: startAtAnnotation }));
  while (pending.length) {
    step();
    const next = pending.pop();
    if (!next) break;
    const { value, annotation } = next;
    const key = reference(value);
    if (key) {
      if (found.has(key)) continue;
      found.add(key);
      pending.push({ value: document.objects.get(key)?.value, annotation });
    } else if (isList(value)) {
      for (const entry of value) pending.push({ value: entry, annotation });
    } else if (isPdfStream(value)) {
      pending.push({ value: value.dict, annotation: false });
    } else if (isPdfDict(value)) {
      for (const [name, entry] of Object.entries(value.entries)) {
        if (!annotation || !annotationLinks.has(name)) pending.push({ value: entry, annotation: false });
      }
    }
  }
  return found;
}

function annotationEntries(document: PdfDocumentModel, raw: unknown): { key: string; subtype: string | null }[] {
  if (raw === undefined) return [];
  const array = reference(raw);
  const items: unknown = array ? document.objects.get(array)?.value : raw;
  if (!isList(items)) throw new Error('Invalid annotation array');
  return items.map(ref => {
    const key = reference(ref);
    const resolved: unknown = key && document.objects.get(key)?.value;
    if (!key || !isPdfDict(resolved)) throw new Error('Ambiguous annotation identity');
    return { key, subtype: pdfNameValue(document.resolve((resolved).entries.Subtype)) };
  });
}

function annotationScope(document: PdfDocumentModel, pages: Page[], step: () => void): Witness {
  const witness: Witness = { pages: new Map<string, number>(), arrays: new Set<string>(), roots: new Set<string>(), objects: new Set<string>() };
  const roots: unknown[] = [];
  for (const page of pages) {
    step();
    const pageKey = reference(page.pageRef);
    if (!pageKey) throw new Error('Ambiguous page reference');
    witness.pages.set(pageKey, page.pageNumber);
    const annots = page.dict.entries.Annots;
    const array = reference(annots);
    if (array) witness.arrays.add(array);
    for (const { key, subtype } of annotationEntries(document, annots)) {
      step();
      if (!subtype || !annotationTypes.has(subtype)) continue;
      if (witness.roots.has(key)) throw new Error('PDF annotation has more than one owner');
      witness.roots.add(key);
      const source = document.objects.get(key);
      if (!source) throw new Error('PDF annotation has no source object');
      roots.push({ kind: 'ref', objectNumber: source.objectNumber, generationNumber: source.generationNumber });
    }
  }
  witness.objects = reachable(document, roots, step, true);
  return witness;
}

function outsideAnnotationGraph(document: PdfDocumentModel, key: string, witness: Witness, step: () => void): boolean {
  const checked = new Set<string>();
  const owners = [key];
  while (owners.length) {
    step();
    const owned = owners.pop();
    if (owned === undefined || checked.has(owned)) continue;
    checked.add(owned);
    const edges = (document.objectReferences.incoming.get(owned) ?? []);
    for (const { fromKey, path } of edges) {
      if (!fromKey) return true;
      const name = path[0] ?? '';
      if (witness.pages.has(fromKey)) {
        if (name !== 'Annots') return true;
        continue;
      }
      if (!witness.arrays.has(fromKey) && !witness.objects.has(fromKey)) return true;
      if (witness.roots.has(fromKey) && annotationLinks.has(name) &&
          (!allowedRelationLinks.has(name) || !witness.roots.has(owned))) return true;
      owners.push(fromKey);
    }
  }
  return false;
}

function structuralKeys(document: PdfDocumentModel): Set<string> {
  const keys = new Set<string>();
  const xrefOffsets = new Set<number>((document.xref.sections)
    .filter(section => section.kind === 'stream').map(section => section.startOffset));
  for (const [key, source] of document.objectSources) {
    if (source.kind === 'in-use' && xrefOffsets.has(source.offset) && !document.objectReferences.incoming.get(key)?.length) {
      keys.add(key);
    }
  }
  for (const entry of (document.xref.entries).values()) {
    if (entry.kind !== 'compressed') continue;
    const key = objectKey(entry.objectStreamNumber, 0);
    if (!document.objectReferences.incoming.get(key)?.length) keys.add(key);
  }
  return keys;
}

function changedObjects(before: PdfDocumentModel, after: PdfDocumentModel, step: () => void) {
  const beforeStructural = structuralKeys(before);
  const afterStructural = structuralKeys(after);
  const all = new Set<string>([...before.objects.keys(), ...after.objects.keys()]);
  const changed = new Set<string>();
  for (const key of all) {
    step();
    const old = before.objects.get(key);
    const current = after.objects.get(key);
    if ((!old || beforeStructural.has(key)) && (!current || afterStructural.has(key))) continue;
    if (!isDeepStrictEqual(valueWithoutSource(old?.value), valueWithoutSource(current?.value))) changed.add(key);
  }
  return changed;
}

function comparableTrailer(document: PdfDocumentModel) {
  const entries = { ...document.trailer.entries };
  const isStream = pdfNameValue(entries.Type) === 'XRef';
  for (const name of ['Size', 'Prev', 'XRefStm']) delete entries[name];
  if (isStream) for (const name of ['Type', 'W', 'Index', 'Length', 'Filter', 'DecodeParms']) delete entries[name];
  if (isList(entries.ID) && entries.ID.length === 2) entries.ID = entries.ID.slice(0, 1);
  return entries;
}

function changedProtectedAnnotation(referenceKey: string, before: PdfDocumentModel, after: PdfDocumentModel): boolean {
  const old: unknown = before.objects.get(referenceKey)?.value;
  const current: unknown = after.objects.get(referenceKey)?.value;
  const read = (value: unknown) => isPdfDict(value) ? value.entries : {};
  for (const name of ['A', 'AA', 'Dest', 'OC', 'StructParent']) {
    if (!isDeepStrictEqual(read(old)[name], read(current)[name])) return true;
  }
  return false;
}

function isTimestampAppProvenance(value: unknown): boolean {
  if (!isPdfDict(value)) return false;
  const { entries } = value;
  if (Object.keys(entries).length !== 1 || !isPdfDict(entries.App)) return false;
  const app = (entries.App).entries;
  return Object.keys(app).length === 3 && Boolean(pdfNameValue(app.Name))
    && typeof app.REx === 'string' && app.REx.length > 0 && app.REx.length <= 128
    && isList(app.OS) && app.OS.length > 0 && app.OS.length <= 8
    && app.OS.every(system => typeof system === 'string' && system.length > 0 && system.length <= 128);
}

function timestampOnlyChange(before: PdfDocumentModel, after: PdfDocumentModel, changed: Set<string>, timestampKey: string) {
  if (before.objects.has(timestampKey) || !changed.has(timestampKey)) return false;
  const stamp = after.objects.get(timestampKey)?.value;
  const timestampKeys = new Set(['Type', 'Filter', 'SubFilter', 'ByteRange', 'Contents', 'V', 'Prop_Build']);
  if (!isPdfDict(stamp) || Object.keys(stamp.entries).some(key => !timestampKeys.has(key))) return false;
  if (stamp.entries.Prop_Build !== undefined && !isTimestampAppProvenance(stamp.entries.Prop_Build)) return false;
  const oldCatalog = before.catalog.entries;
  const currentCatalog = after.catalog.entries;
  const { AcroForm: oldFormRef, ...oldOther } = oldCatalog;
  const { AcroForm: currentFormRef, ...currentOther } = currentCatalog;
  if (!isDeepStrictEqual(oldOther, currentOther) || (reference(oldFormRef) !== reference(currentFormRef))) return false;
  const oldForm = before.resolve(oldFormRef);
  const currentForm = after.resolve(currentFormRef);
  if (!isPdfDict(currentForm) || oldFormRef !== undefined && !isPdfDict(oldForm)) return false;
  const { Fields: oldFields, SigFlags: oldFlags = 0, ...oldFormOther } = isPdfDict(oldForm) ? oldForm.entries : {};
  const { Fields: currentFields, SigFlags: currentFlags, ...currentFormOther } = currentForm.entries;
  if (typeof oldFlags !== 'number' || !Number.isSafeInteger(oldFlags) || currentFlags !== (oldFlags | 3) || !isDeepStrictEqual(oldFormOther, currentFormOther)) return false;
  const previous = oldFormRef === undefined ? [] : before.resolve(oldFields);
  const latest = after.resolve(currentFields);
  if (!isList(previous) || !isList(latest) || latest.length !== previous.length + 1 ||
      !isDeepStrictEqual(latest.slice(0, -1), previous)) return false;
  const fieldKey = reference(latest.at(-1));
  const field = fieldKey && after.objects.get(fieldKey)?.value;
  if (!fieldKey || before.objects.has(fieldKey) || !changed.has(fieldKey) || !isPdfDict(field) ||
      pdfNameValue(field.entries.FT) !== 'Sig' || reference(field.entries.V) !== timestampKey ||
      typeof field.entries.T !== 'string' || !field.entries.T || Object.keys(field.entries).some(key => !['FT','T','V'].includes(key))) return false;
  const adjusted = reference(currentFormRef) ?? reference(after.trailer.entries.Root);
  return changed.size === 3 && !!adjusted && changed.has(adjusted);
}

// Describe the observed delta separately from trust, field locks and authorisation.
// Restrict this observation to one previously empty field and one newly signed dictionary.
function approvalOnlyChange(before: PdfDocumentModel, after: PdfDocumentModel, changed: Set<string>, signature: string) {
  if (changed.size !== 2 || !changed.has(signature) || before.objects.has(signature)) return false;
  const incoming = after.objectReferences.incoming.get(signature);
  const field = incoming?.[0]?.fromKey;
  if (incoming?.length !== 1 || !field || field === signature || !changed.has(field) ||
      !isDeepStrictEqual(itemAt(incoming,0).path, ['V'])) return false;
  const old = before.objects.get(field)?.value, current = after.objects.get(field)?.value;
  if (!isPdfDict(old) || !isPdfDict(current) || pdfNameValue(old.entries.FT) !== 'Sig' || old.entries.V !== undefined) return false;
  const { V, ...rest } = current.entries;
  if (reference(V) !== signature || !isDeepStrictEqual({...old.entries}, rest)) return false;
  const value = after.objects.get(signature)?.value;
  if (!isPdfDict(value) || pdfNameValue(value.entries.Type) !== 'Sig') return false;
  for (const [key, item] of Object.entries(value.entries)) {
    if (key === 'ByteRange') {
      if (!isList(item) || item.length !== 4 || !item.every(Number.isSafeInteger)) return false;
    } else if (key === 'Type' || key === 'Filter' || key === 'SubFilter') {
      if (!pdfNameValue(item)) return false;
    } else if (!['M', 'Name', 'Reason', 'Contents', 'Location', 'ContactInfo'].includes(key) || typeof item !== 'string') {
      return false;
    }
  }
  return true;
}

function verifyRevision(before: PdfDocumentModel, after: PdfDocumentModel, permission: 1 | 2 | 3, step: () => void,
  verifiedTimestamp?: string, verifiedApproval?: string): Scope {
  const beforeTree = before.getPageTree(), afterTree = after.getPageTree();
  const beforePages = beforeTree.pages, afterPages = afterTree.pages;
  if (beforeTree.repairs.length || afterTree.repairs.length || !beforePages.length || beforePages.length !== afterPages.length ||
      !beforePages.every((page, index) => reference(page.pageRef) === reference(itemAt(afterPages, index).pageRef))) return { status: 'inconclusive' };

  const changed = changedObjects(before, after, step);
  const contentPages: number[] = [];
  for (const [index, page] of afterPages.entries()) {
    step();
    const old = itemAt(beforePages, index);
    const nodeChange = layoutKeys.some(name => !isDeepStrictEqual(old.dict.entries[name], page.dict.entries[name]));
    const inheritedChange = old.rotation !== page.rotation ||
      !isDeepStrictEqual(old.cropBox, page.cropBox) || !isDeepStrictEqual(old.mediaBox, page.mediaBox) ||
      !isDeepStrictEqual(old.resources, page.resources);
    const dependencies = reachable(after, [page.resources, ...layoutKeys.map(name => page.dict.entries[name])], step);
    if (nodeChange || inheritedChange || [...dependencies].some(key => changed.has(key))) contentPages.push(page.pageNumber);
  }
  if (contentPages.length) return { status: 'forbidden-page-content', pages: contentPages };
  if (!isDeepStrictEqual(comparableTrailer(before), comparableTrailer(after))) return { status: 'inconclusive' };
  if (!changed.size) return { status: 'unchanged' };
  if (verifiedTimestamp && timestampOnlyChange(before, after, changed, verifiedTimestamp)) return { status: 'unchanged' };
  if (verifiedApproval && approvalOnlyChange(before, after, changed, verifiedApproval)) return { status: 'approval-signatures' };

  if (permission===2) {
    const pages=certifiedFillPages(before,after,changed);
    if(pages) return {status:'permitted-form-fill',pages};
  }

  const old = annotationScope(before, beforePages, step);
  const current = annotationScope(after, afterPages, step);
  const ordinary = (set: Witness, key: string) => set.objects.has(key) || set.arrays.has(key);
  const affectedPages = new Set<number>();
  for (const [index, page] of afterPages.entries()) {
    step();
    const key = reference(page.pageRef);
    if (!key) return { status: 'inconclusive' };
    const { Annots: oldAnnots, ...oldEntries } = itemAt(beforePages, index).dict.entries;
    const { Annots: currentAnnots, ...currentEntries } = page.dict.entries;
    if (!changed.has(key) && !changed.has(reference(currentAnnots) ?? '') && !changed.has(reference(oldAnnots) ?? '')) continue;
    if (!isDeepStrictEqual(oldEntries, currentEntries)) return { status: 'inconclusive' };
    const unknown = (document: PdfDocumentModel, raw: unknown, witness: Witness) =>
      annotationEntries(document, raw).filter(entry => !witness.roots.has(entry.key));
    if (!isDeepStrictEqual(unknown(before, oldAnnots, old), unknown(after, currentAnnots, current))) return { status: 'inconclusive' };
    changed.delete(key);
    affectedPages.add(page.pageNumber);
  }
  const annotationObjects = changed.size;
  for (const key of changed) {
    step();
    const older = ordinary(old, key), newer = ordinary(current, key);
    if ((!older && !newer) || (older && outsideAnnotationGraph(before, key, old, step)) ||
        (newer && outsideAnnotationGraph(after, key, current, step)) ||
        ((old.roots.has(key) || current.roots.has(key)) && changedProtectedAnnotation(key, before, after))) return { status: 'inconclusive' };
  }
  const verdict = permission === 3 ? 'permitted-annotations' : 'forbidden-annotations';
  return { status: verdict, ...(affectedPages.size ? { pages: [...affectedPages] } : {}), annotationObjects };
}

function revisionEnd(bytes: Buffer, revision: Revision) {
  const section = revision.sections[0];
  if (!section) return undefined;
  const offset = section.endOffset ?? parsePdfIndirectObjectAt(bytes, revision.startOffset)?.endOffset;
  if (offset === undefined) return undefined;
  const tail = bytes.toString('latin1',offset,offset + 65_536);
  const parser = new PdfObjectParser(tail);
  parser.skipTrivia();
  const end = /^startxref[\x00\t\n\f\r ]+(\d+)[\x00\t\n\f\r ]+%%EOF(?:\r\n|\r|\n|$)/u.exec(tail.slice(parser.position()));
  if (end && Number(end[1]) === revision.startOffset) return offset+parser.position()+end[0].length;
  return undefined;
}

export function assessCertifiedPdfChangeScope(
  covered: PdfDocumentModel, current: PdfDocumentModel, permission: 1 | 2 | 3,
  laterRevisions: number, unsignedSuffix: boolean, readRevision: (end: number) => PdfDocumentModel, signal?: Pick<AbortSignal,'throwIfAborted'>,
  verifiedTimestamps?: ReadonlyMap<number, string>, verifiedApprovals?: ReadonlyMap<number, string>,
): Scope {
  signal?.throwIfAborted();
  if (unsignedSuffix || current.security.encrypted || current.xref.repairs?.length) return { status: 'inconclusive' };
  if (!laterRevisions) return { status: 'unchanged' };
  if (laterRevisions > 12 || (laterRevisions-1)*current.originalBytes.length > 240_000_000) return { status: 'inconclusive' };

  const step = scopeBudget(signal);
  const pages = new Set<number>();
  let annotationObjects = 0;
  let status: Scope['status'] = 'unchanged';
  let before = covered;
  const revisions = current.xref.revisions;
  try {
    for (let index=laterRevisions-1; index>=0; index--) {
      step();
      const revision = revisions[index];
      if (!revision) return { status: 'inconclusive' };
      const end = index === 0 ? current.originalBytes.length : revisionEnd(current.originalBytes, revision);
      if (end === undefined || end <= before.originalBytes.length) return { status: 'inconclusive' };
      const after = index === 0 ? current : readRevision(end);
      if (after.xref.revisions[0]?.startOffset !== revision.startOffset) return { status: 'inconclusive' };
      const number = revisions.length - index;
      const scope = verifyRevision(before, after, permission, step, verifiedTimestamps?.get(number), verifiedApprovals?.get(number));
      if (scope.status === 'forbidden-page-content' || scope.status === 'forbidden-annotations') return scope;
      if (scope.status === 'approval-signatures') {
        status = status === 'unchanged' || status === 'approval-signatures' ? scope.status : 'inconclusive';
      } else if (status === 'approval-signatures' && scope.status !== 'unchanged') {
        status = 'inconclusive';
      }
      if (scope.status === 'inconclusive') status = 'inconclusive';
      if ((scope.status === 'permitted-annotations' || scope.status === 'permitted-form-fill') && status !== 'inconclusive') {
        status = scope.status;
        for (const page of scope.pages ?? []) pages.add(page);
        annotationObjects += scope.annotationObjects ?? 0;
      }
      before = after;
    }
  } catch {
    signal?.throwIfAborted();
    return { status: 'inconclusive' };
  }
  if(status==='permitted-form-fill')return {status,pages:[...pages]};
  return status === 'permitted-annotations'
    ? { status, ...(pages.size ? { pages: [...pages] } : {}), annotationObjects }
    : { status };
}

export function requirePermittedCertifiedChange(before: PdfDocumentModel, after: PdfDocumentModel, permission: 2 | 3) {
  if (after.security.encrypted || after.xref.repairs?.length) throw new Error('The certified PDF revision cannot be verified.');
  const scope = verifyRevision(before, after, permission, scopeBudget(undefined));
  if (permission===2) {
    if(scope.status!=='unchanged' && scope.status!=='permitted-form-fill') throw new Error('认证签名不允许本次字段值以外的修改。');
    return;
  }
  if (scope.status !== 'unchanged' && scope.status !== 'permitted-annotations') {
    throw new Error('This PDF certification permits only annotation changes.');
  }
}
