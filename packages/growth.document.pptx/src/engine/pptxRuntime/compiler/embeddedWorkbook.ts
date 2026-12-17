import { posix } from 'node:path';
import { writeChartWorkbook } from '@mokrew/document/drawing/chart-workbook';
import { updateOoxmlContentTypes } from '@mokrew/document/opc/ooxml/contentTypes';
import { updateOoxmlRelationships } from '@mokrew/document/opc/ooxml/relationships';
import { workbookPreview, type EmbeddedWorkbookEdit } from '../presentation/embeddedWorkbookPreview.js';

export function compileWorkbook(bytes: Uint8Array, edit?: EmbeddedWorkbookEdit) {
  return edit ? Buffer.from(writeChartWorkbook(bytes, edit.changes, { hostFormat:'pptx' })) : bytes;
}

export function publishWorkbook(entries: Map<string, Uint8Array>, edit: EmbeddedWorkbookEdit) {
  const bytes = entries.get(edit.part);
  if (!bytes) throw new Error('Missing embedded workbook');
  const book = compileWorkbook(bytes, edit);
  const preview = workbookPreview(edit);
  if (edit.preview !== edit.originalPreview) {
    if (entries.has(edit.preview)) throw new Error('Embedded workbook preview path is already occupied');
    updateOoxmlContentTypes(entries, { overrides: { [edit.preview]: 'image/png' } });
    updateOoxmlRelationships(entries, edit.owner, { upsert: [{ id: edit.relationshipId,
      type: edit.relationshipType, target: posix.relative(posix.dirname(edit.owner), edit.preview) }] });
  }
  entries.set(edit.part, book);
  entries.set(edit.preview, preview);
}
