import { writeArchiveText } from '@mokrew/document/opc/opc/package';
import { getOoxmlAttribute, ooxmlName, serializeOoxmlXml, setOoxmlAttribute } from '@mokrew/document/opc/ooxml/xmlAst';
import { modelPerspective, type PptxModel3d } from '../ast/model3d.js';
import { elementChildrenInNamespace, pairedModelDrawing, requiredShape, shapeIdentity, slideEditContext } from '../presentation/editorXmlSupport.js';

// Change the primary frame only. The fallback bitmap may be shared with a
// different model, and remains a static preview of the originally saved view.
export function writePptxModelCamera(entries: Map<string, Uint8Array>, slideId: string, shapeId: string, model: PptxModel3d) {
  const field = modelPerspective(model);
  if (field === undefined) throw new Error('Missing PPTX model camera');
  const context = slideEditContext(entries, slideId);
  const fallback = requiredShape(context.slideRoot,shapeId);
  const pair = pairedModelDrawing(context.slideRoot,fallback);
  if (!pair || shapeIdentity(pair.frame) !== model.primaryDrawingId
    || getOoxmlAttribute(pair.model,context.inspection.profile.relationshipAttributes,'embed') !== model.sources.embedded?.relationshipId) {
    throw new Error('PPTX model camera source changed');
  }
  const ns = pair.model.name.namespaceUri;
  const cameras = elementChildrenInNamespace(pair.model,'camera',ns);
  const lenses = elementChildrenInNamespace(cameras[0],'perspective',ns);
  if (cameras.length !== 1 || lenses.length !== 1) throw new Error('Ambiguous PPTX model camera');
  setOoxmlAttribute(lenses[0],ooxmlName('','fov',''),String(Math.round(field * 60_000)));
  writeArchiveText(entries,context.slide.partPath,serializeOoxmlXml(context.slideDocument));
}
