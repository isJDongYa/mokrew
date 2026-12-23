import { cloneOoxmlNode, serializeOoxmlXml } from '@mokrew/document/opc/ooxml/xmlAst';
import { writeArchiveText } from '@mokrew/document/opc/opc/package';
import { firstDescendant, slideEditContext } from '../presentation/editorXmlSupport.js';
import { writePptxContentDrawing } from './placeholderContent.js';
import { createPptxTableGraphicFrame } from '../presentation/tableCreation.js';

export function writePptxDrawingInsertion(entries: Map<string, Uint8Array>, insertion: Extract<import('../presentationTypes.js').ShapeStructureEdit, {kind:'insertDrawing' | 'insertTable'}>) {
  const { slideId } = insertion;
  const context = slideEditContext(entries, slideId);
  const tree = firstDescendant(context.slideRoot, 'spTree');
  if (!tree) throw new Error(`PPTX slide shape tree is missing: ${context.slide.partPath}`);
  const drawing = insertion.kind === 'insertTable' ? createPptxTableGraphicFrame(context.inspection.profile, insertion.table) : cloneOoxmlNode(insertion.syntax);
  writePptxContentDrawing(tree, drawing, insertion.placeholder);
  writeArchiveText(entries, context.slide.partPath, serializeOoxmlXml(context.slideDocument));
}
