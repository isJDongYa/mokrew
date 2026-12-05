// @ts-nocheck
import { serializeOoxmlXml } from '@mokrew/document/opc/ooxml/xmlAst';
import { writeArchiveText } from '@mokrew/document/opc/opc/package';
import { firstDescendant, insertBeforeNamedChildren, slideEditContext } from '../presentation/editorXmlSupport.js';
import { createPptxTableGraphicFrame } from '../presentation/tableCreation.js';

export function writePptxTableInsertion(entries, insertion) {
  const { slideId, table } = insertion;
  const context = slideEditContext(entries, slideId);
  const tree = firstDescendant(context.slideRoot, 'spTree');
  if (!tree) throw new Error(`PPTX slide shape tree is missing: ${context.slide.partPath}`);
  const frame = createPptxTableGraphicFrame(context.inspection.profile, table);
  insertBeforeNamedChildren(tree, frame, ['extLst']);
  writeArchiveText(entries, context.slide.partPath, serializeOoxmlXml(context.slideDocument));
}
