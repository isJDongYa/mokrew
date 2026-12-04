import { pdfDict, pdfName, pdfRef } from './engine/pdfRuntime/editing/pdfSessionMutationValues.js';
import { createPdfFile } from './engine/pdfRuntime/document/pdfIncrementalUpdate.js';

export function createBlankPdf(): Uint8Array {
  const catalog = pdfRef(1), pages = pdfRef(2), page = pdfRef(3);
  const pointsPerMillimeter = 72 / 25.4;
  return createPdfFile([
    { ref: catalog, value: pdfDict({ Type: pdfName('Catalog'), Pages: pages }) },
    { ref: pages, value: pdfDict({ Type: pdfName('Pages'), Count: 1, Kids: [page] }) },
    { ref: page, value: pdfDict({ Type: pdfName('Page'), Parent: pages,
      MediaBox: [0, 0, 210 * pointsPerMillimeter, 297 * pointsPerMillimeter], Resources: pdfDict({}) }) },
  ], catalog, undefined);
}
