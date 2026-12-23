import { cloneOoxmlNode, serializeOoxmlXml } from '@mokrew/document/opc/ooxml/xmlAst';
import { writeArchiveText } from '@mokrew/document/opc/opc/package';
import { firstDescendant, slideEditContext } from '../presentation/editorXmlSupport.js';
import { writePptxContentDrawing } from './placeholderContent.js';
import { createPptxTableGraphicFrame } from '../presentation/tableCreation.js';

export function writePptxDrawingInsertion(entries: Map<string, Uint8Array>, insertion: Record<string, any>) {
  const { slideId, table, syntax } = insertion;
  const context = slideEditContext(entries, slideId);
  const tree = firstDescendant(context.slideRoot, 'spTree');
  if (!tree) throw new Error(`PPTX slide shape tree is missing: ${context.slide.partPath}`);
  const drawing = table ? createPptxTableGraphicFrame(context.inspection.profile, table) : cloneOoxmlNode(syntax);
  writePptxContentDrawing(tree, drawing, insertion.placeholder);
  writeArchiveText(entries, context.slide.partPath, serializeOoxmlXml(context.slideDocument));
}
