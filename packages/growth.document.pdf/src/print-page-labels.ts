import { applyPdfDocumentAstMutation, compilePdfDocumentAst, parsePdfDocumentAst } from './engine/pdfRuntime/document/pdfDocumentAst.js';
import { pdfPageLabelNumberTree } from './engine/pdfRuntime/editing/pdfPageLabelEditing.js';
import { pdfDict, pdfName } from './engine/pdfRuntime/editing/pdfSessionMutationValues.js';
import { isPdfRef } from './engine/pdfRuntime/syntax/pdfValues.js';

import type { PrintedPage } from '@mokrew/contracts/document-engine';

export function labelPrintedPdf(bytes: Uint8Array, plan: readonly PrintedPage[]): Uint8Array {
  const ast = parsePdfDocumentAst(bytes);
  const pdf = ast.model;
  const pages = pdf.getPages();
  if (pages.length !== plan.length) throw new Error('The PDF does not match the print preview page count.');
  for (const [index, { label, width, height }] of plan.entries()) {
    const [left, bottom, right, top] = pages[index].mediaBox;
    // Chromium rounds a requested CSS paper size when converting it to PDF points.
    if (Math.abs(right - left - width * .75) > 1 || Math.abs(top - bottom - height * .75) > 1) {
      throw new Error('The PDF does not match the print preview paper size for page ' + (label || index + 1) + '.');
    }
  }
  const root = pdf.trailer.entries.Root;
  if (!isPdfRef(root)) throw new Error('The printed PDF has no editable catalog.');
  if (plan.every((page, index) => page.label === String(index + 1))) return bytes;
  const ranges = plan.map(({ label }, pageIndex) => ({ pageIndex, prefix: label, style: null, start: 1 }));
  const labels = pdfPageLabelNumberTree(ranges, { dict: pdfDict, name: pdfName });
  const catalog = pdfDict({ ...pdf.catalog.entries, PageLabels: labels });
  return compilePdfDocumentAst(applyPdfDocumentAstMutation(ast, { objects: [{ ref: root, value: catalog }] }));
}
