import { posix } from 'node:path';
import { createOfficeFileAttachment } from '@mokrew/document/opc/ooxml/embeddedFile';
import { updateOoxmlContentTypes } from '@mokrew/document/opc/ooxml/contentTypes';
import { updateOoxmlRelationships } from '@mokrew/document/opc/ooxml/relationships';
import { OOXML_NAMESPACE } from '@mokrew/document/opc/ooxml/namespaces';
import { ooxmlName, serializeOoxmlXml, setOoxmlAttribute } from '@mokrew/document/opc/ooxml/xmlAst';
import { writeArchiveText } from '@mokrew/document/opc/opc/package';
import { applyPptxAddImageEdit } from './editorShapesMedia.js';
import { allocatePart, allocateRelationshipId, allocateShapeId, findParent, firstChildInNamespace,
  relativeTarget, relationshipPart, requiredShape, slideEditContext } from './editorXmlSupport.js';

type Bounds = { x: number; y: number; width: number; height: number };
type Insertion = { slideId: string; fileName: string; base64: string; previewBase64: string; bounds: Bounds };
type XmlNode = ReturnType<typeof requiredShape>;
const mediaLimit = 20 * 1024 * 1024;
const oleContentType = 'application/vnd.openxmlformats-officedocument.oleObject';
const oleGraphicUri = 'http://schemas.openxmlformats.org/presentationml/2006/ole';
const attribute = (localName: string, value: string) => ({ name: ooxmlName('', localName, ''), value });

export function applyPptxAddAttachmentEdit(entries: Map<string, Uint8Array>, command: Insertion): string[] {
  const { fileName, base64, slideId } = command;
  if (typeof fileName !== 'string' || !fileName.trim() || !fileName.isWellFormed() || fileName.length > 255
    || /[\\/\x00-\x1f\x7f\uFFFE\uFFFF]/u.test(fileName) || fileName === '.' || fileName === '..') {
    throw new TypeError('Invalid PPTX attachment filename');
  }
  if (typeof base64 !== 'string' || base64.length > Math.ceil(mediaLimit / 3) * 4) throw new TypeError('PPTX attachment exceeds 20 MiB');
  const bytes = Buffer.from(base64, 'base64');
  if (bytes.byteLength > mediaLimit || bytes.toString('base64') !== base64) throw new TypeError('Invalid PPTX attachment bytes');
  const originalParts = new Set(entries.keys());
  const shapeId = applyPptxAddImageEdit(entries, {
    slideId, name: fileName, alt: fileName, bounds: command.bounds, fitImage: true,
    mimeType: 'image/png', dataBase64: command.previewBase64,
  });
  const context = slideEditContext(entries, slideId);
  const { profile } = context.inspection;
  const p = profile.presentationml, a = profile.drawingml, r = profile.relationshipAttributes;
  type XmlAttr = ReturnType<typeof attribute>;
  const element = (name: ReturnType<typeof ooxmlName>, attributes: XmlAttr[] = [], children: XmlNode[] = []) => ({
    kind: 'element', name, attributes, children,
  });
  const presentation = (name: string, attrs?: XmlAttr[], children?: XmlNode[]) => element(ooxmlName('p', name, p), attrs, children);
  const drawing = (name: string, attrs?: XmlAttr[], children?: XmlNode[]) => element(ooxmlName('a', name, a), attrs, children);

  const sourceDir = posix.join(posix.dirname(context.inspection.parts.presentation), 'embeddings');
  const source = allocatePart(entries, sourceDir, 'oleObject', '.bin');
  entries.set(source, createOfficeFileAttachment(fileName, bytes));
  updateOoxmlContentTypes(entries, { overrides: { [source]: oleContentType } });
  const sourceId = allocateRelationshipId(context.slide.relationships);
  updateOoxmlRelationships(entries, context.slide.partPath, { upsert: [{
    id: sourceId, type: profile.documentRelationships + '/oleObject', target: relativeTarget(context.slide.partPath, source),
    targetMode: 'Internal',
  }] });

  const image = requiredShape(context.slideRoot, shapeId);
  const properties = firstChildInNamespace(image, 'nvPicPr', p);
  const id = firstChildInNamespace(properties, 'cNvPr', p);
  setOoxmlAttribute(id, ooxmlName('', 'id', ''), allocateShapeId(context.slideRoot));
  const transform = firstChildInNamespace(firstChildInNamespace(image, 'spPr', p), 'xfrm', a);
  const extent = firstChildInNamespace(transform, 'ext', a);
  const extentValue = (dimension: string) => extent.attributes.find((item: XmlAttr) => item.name.localName === dimension).value;
  const frameTransform = presentation('xfrm', [], transform.children);
  const ole = presentation('oleObj', [{ name: ooxmlName('r', 'id', r), value: sourceId },
    attribute('name', fileName), attribute('progId', 'Package'), attribute('showAsIcon', '1'),
    attribute('imgW', extentValue('cx')), attribute('imgH', extentValue('cy'))], [
    presentation('embed'), image,
  ]);
  const frame = presentation('graphicFrame', ['p','a','r'].map((prefix, index) =>
    ({ name: ooxmlName('xmlns', prefix, OOXML_NAMESPACE.xmlns), value: [p, a, r][index]! })), [
    presentation('nvGraphicFramePr', [], [
      presentation('cNvPr', [attribute('id', shapeId), attribute('name', fileName), attribute('descr', fileName)]),
      presentation('cNvGraphicFramePr'), presentation('nvPr'),
    ]),
    frameTransform,
    drawing('graphic', [], [drawing('graphicData', [attribute('uri', oleGraphicUri)], [ole])]),
  ]);
  const tree = findParent(context.slideRoot, image);
  tree.children.splice(tree.children.indexOf(image), 1, frame);
  writeArchiveText(entries, context.slide.partPath, serializeOoxmlXml(context.slideDocument));
  return [context.slide.partPath, relationshipPart(context.slide.partPath), '[Content_Types].xml',
    ...[...entries.keys()].filter(part => !originalParts.has(part) && part !== relationshipPart(context.slide.partPath))];
}
