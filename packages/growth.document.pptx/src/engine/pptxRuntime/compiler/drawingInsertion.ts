// @ts-nocheck
import { cloneOoxmlNode, serializeOoxmlXml } from '@mokrew/document/opc/ooxml/xmlAst';
import { writeArchiveText } from '@mokrew/document/opc/opc/package';
import { firstDescendant, insertBeforeNamedChildren, slideEditContext } from '../presentation/editorXmlSupport.js';
import { createPptxTableGraphicFrame } from '../presentation/tableCreation.js';

export function writePptxDrawingInsertion(entries, insertion) {
  const { slideId, table, syntax } = insertion;
  const context = slideEditContext(entries, slideId);
  const tree = firstDescendant(context.slideRoot, 'spTree');
  if (!tree) throw new Error(`PPTX slide shape tree is missing: ${context.slide.partPath}`);
  const drawing = table ? createPptxTableGraphicFrame(context.inspection.profile, table) : cloneOoxmlNode(syntax);
  insertBeforeNamedChildren(tree, drawing, ['extLst']);
  writeArchiveText(entries, context.slide.partPath, serializeOoxmlXml(context.slideDocument));
}
