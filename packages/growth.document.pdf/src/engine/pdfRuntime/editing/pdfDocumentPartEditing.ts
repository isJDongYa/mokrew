import { pdfPageAt } from '@mokrew/document/pdf/document/pdfPageTree';
import type { PdfDocumentModel } from '../document/pdfDocumentModel.js';
import { pdfDocumentPartIndex } from '../document/pdfDocumentPartStructure.js';
import { isPdfRef } from '@mokrew/document/pdf/syntax/pdfValues';

export function planPdfDocumentPartRanges(model: PdfDocumentModel, changes: any[], pages = model.getPages()) {
  if (!Array.isArray(changes) || !changes.length || changes.length > pages.length) {
    throw new TypeError('PDF document parts require a range edit');
  }
  const tree = pdfDocumentPartIndex(model);
  if (!tree?.nodes.length || tree.snapshot.issues.length) throw new Error('PDF document part tree is not editable');
  const leaves = tree.nodes.filter(node => node.pageStart !== undefined && node.childGroups.length === 0);
  const byId = new Map(leaves.map(node => [node.id, { start: node.pageStart, end: node.pageEnd }]));
  const seen = new Set();
  for (const { id, start, end } of changes) {
    if (!byId.has(id) || seen.has(id) || !Number.isSafeInteger(start) || !Number.isSafeInteger(end) || start < 1 || start > end || end > pages.length) {
      throw new RangeError('PDF document part range must identify one leaf and a valid ordered page interval');
    }
    seen.add(id);
    byId.set(id,{ start, end });
  }
  const assignments = new Map();
  const intervals = [];
  let next = 1;
  for (const leaf of leaves) {
    const { start, end } = byId.get(leaf.id) as Record<string, any>;
    if (start !== next) throw new RangeError('PDF document parts must cover every page once in tree order');
    next = end + 1;
    const leafRef = tree.references.get(leaf.id);
    const first = pages[start - 1]?.pageRef;
    const last = pages[end - 1]?.pageRef;
    if (![leafRef,first,last].every(isPdfRef)) throw new Error('PDF document part range requires indirect page and part objects');
    intervals.push({ leafRef, first, last });
    for (let page = start; page <= end; page++) assignments.set(pdfPageAt(pages,page).pageRef, leafRef);
  }
  if (next !== pages.length + 1) throw new RangeError('PDF document parts must cover every page once in tree order');
  return { assignments, intervals };
}

export function writePdfDocumentPartRanges(context: Record<string, any>, ranges: any[]) {
  const { model, pendingDict, replaceEntries, virtualPages, sameRef } = context;
  const { assignments, intervals } = planPdfDocumentPartRanges(model, ranges, virtualPages);
  for (const { leafRef, first, last } of intervals) {
    const node = pendingDict(leafRef);
    const entries = { ...node.entries };
    if (sameRef(entries.Start, first) && sameRef(entries.End ?? entries.Start, last)) continue;
    entries.Start = first;
    if (sameRef(first,last) && entries.End === undefined) delete entries.End;
    else entries.End = last;
    replaceEntries(leafRef, entries);
  }
  for (const [pageRef, leafRef] of assignments) {
    const page = pendingDict(pageRef);
    if (!sameRef(page?.entries.DPart,leafRef)) replaceEntries(pageRef,{ ...page.entries, DPart:leafRef });
  }
}
