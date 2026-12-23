import type { PdfDocumentMutation, PdfValue } from '../syntax/valueTypes.js';
import { PdfParseBudget } from './pdfParseBudget.js';
import { parsePdfDocumentHeader } from './pdfVersion.js';
import { findLatestXrefMarker, parseClassicXrefSection } from './xref/classic.js';
import { buildPdfXrefRevisions, mergePdfXrefEntries } from './xref/revisions.js';
import { parsePdfObjectGraphFromXref } from './pdfObjectGraph.js';
import { recoverPdfPageTree } from './pdfPageTree.js';
import { createPdfIncrementalUpdate } from './pdfIncrementalUpdate.js';
import { resolvePdfValue, pdfNameValue } from '../syntax/pdfValueAccessors.js';
import { isPdfDict, isPdfRef } from '../syntax/pdfValues.js';

// The desktop print device returns a fresh PDF with one classic cross-reference
// table. Never repair, decrypt or load external data while annotating print output.
export function parsePrintedPages(input: Uint8Array) {
  const budget = new PdfParseBudget(input.byteLength);
  const originalBytes = Buffer.from(input);
  const header = parsePdfDocumentHeader(originalBytes);
  const marker = findLatestXrefMarker(originalBytes);
  if (!marker || header.version === 'unknown' || !Number.isSafeInteger(marker.offset)
    || marker.offset <= 0 || marker.offset >= marker.keywordOffset)
    throw new Error('Invalid PDF print header or cross-reference offset.');
  const section = parseClassicXrefSection(originalBytes, marker.offset, { kind: 'startxref' }, { parseBudget: budget });
  if (!section || section.endOffset > marker.keywordOffset)
    throw new Error('Expected the print device to supply a cross-reference table.');
  const { trailer } = section;
  if (['Encrypt', 'Prev', 'XRefStm'].some(key => Object.hasOwn(trailer.entries, key)))
    throw new Error('The print device must supply a fresh unprotected PDF.');
  const sections = [section];
  const revisions = buildPdfXrefRevisions(sections);
  const xref = { entries: mergePdfXrefEntries(sections, revisions), revisions };
  const { objects } = parsePdfObjectGraphFromXref(originalBytes, xref, budget);
  const resolve = (value: unknown) => resolvePdfValue(objects, value as PdfValue | undefined);
  const catalog = resolve(trailer.entries.Root);
  if (!isPdfRef(trailer.entries.Root) || !isPdfDict(catalog) || pdfNameValue(catalog.entries.Type) !== 'Catalog')
    throw new Error('Invalid PDF print catalog.');
  budget.check('page-tree', 'Root');
  const { pages } = recoverPdfPageTree(objects, catalog, true);
  budget.check('ast', 'Root');
  return { originalBytes, header, xref, trailer, objects, resolve, catalog, pages };
}

type PrintedDocument = ReturnType<typeof parsePrintedPages>;
export function compilePrintedPages(document: PrintedDocument & {
  objectsToWrite: readonly { ref: { objectNumber: number; generationNumber: number }; value: unknown }[];
  trailerEntries: Record<string, unknown>;
}) {
  return createPdfIncrementalUpdate(document, {
    objects: document.objectsToWrite as PdfDocumentMutation['objects'], trailerEntries: document.trailerEntries as Record<string, PdfValue>,
  });
}
