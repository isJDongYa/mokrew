import { writeArchiveText } from '@mokrew/document/opc/opc/package';
import { serializeOoxmlXml } from '@mokrew/document/opc/ooxml/xmlAst';
import { writePptxDrawingModificationId } from '../presentation/drawingModificationId.js';
import { requiredShape, slideEditContext } from '../presentation/editorXmlSupport.js';

export function writePptxDrawingRevisions(entries: Map<string, unknown>, slideId: string, ids: Map<string, number>) {
  const context = slideEditContext(entries as Parameters<typeof slideEditContext>[0], slideId);
  for (const [shapeId, id] of ids) {
    writePptxDrawingModificationId(requiredShape(context.slideRoot, shapeId), id);
  }
  writeArchiveText(entries, context.slide.partPath, serializeOoxmlXml(context.slideDocument));
}
