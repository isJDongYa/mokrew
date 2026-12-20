import type { Fields } from '@mokrew/contracts/field-values';
import { captureDocumentRevision } from '@mokrew/document/ui/document-output';
import { officeLabel, type Caption } from '@mokrew/workbench/ui/values';
import type { PdfOutputHost } from './pdf-output.js';

export function capturePdfSource(host: PdfOutputHost,
  changed: Caption = ['文档已更改，请重新导出', 'The document changed. Export again.']) {
  const document = host.document;
  if (!document) throw new DOMException('Document closed', 'AbortError');
  const source = captureDocumentRevision(host, officeLabel(host.app, changed));
  async function read(fields: Fields, cancel?: AbortSignal) {
    const signal = cancel ? AbortSignal.any([source.signal, cancel]) : source.signal;
    signal.throwIfAborted();
    source.check();
    const result = await host.read(fields, signal);
    signal.throwIfAborted();
    source.check(result.document);
    return result.content;
  }
  return { ...source, name: document.name, read };
}
