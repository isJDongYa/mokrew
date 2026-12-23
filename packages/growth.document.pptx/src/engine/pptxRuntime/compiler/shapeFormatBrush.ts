import { serializeOoxmlXml } from '@mokrew/document/opc/ooxml/xmlAst';
import { writeArchiveText } from '@mokrew/document/opc/opc/package';
import { applyPptxShapeFormat, pptxDrawingFormatProperties } from '../ast/shapeFormatPainter.js';
import { requiredShape, firstChild, slideEditContext } from '../presentation/editorXmlSupport.js';
import { relationshipReferences } from '../presentation/editorSlideLifecycle.js';
import { writePptxClipboardDependencies } from './clipboardPaste.js';

export function writePptxClipboardFormat(entries: Map<string, Uint8Array>, edit: Extract<import('../presentationTypes.js').ShapeStructureEdit, {kind:'paintClipboardFormat'}>) {
  const context = slideEditContext(entries, edit.slideId);
  const shape = requiredShape(context.slideRoot, edit.shapeId);
  const removed = [...new Set([...relationshipReferences(pptxDrawingFormatProperties(shape)),
    ...relationshipReferences(firstChild(shape, 'style'))])];
  writePptxClipboardDependencies(entries, context, edit);
  applyPptxShapeFormat(shape, edit.format, context.inspection.profile);
  writeArchiveText(entries, context.slide.partPath, serializeOoxmlXml(context.slideDocument));
  return removed;
}
