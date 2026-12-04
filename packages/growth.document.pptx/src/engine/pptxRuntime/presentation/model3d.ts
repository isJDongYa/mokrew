import { readArchiveText } from '@mokrew/document/opc/opc/package';
import { OOXML_NAMESPACE } from '@mokrew/document/opc/ooxml/namespaces';
import { ooxmlContentTypeForPart } from '@mokrew/document/opc/ooxml/packageModel';
import { childOoxmlElements, getOoxmlAttribute, parseOoxmlXml } from '@mokrew/document/opc/ooxml/xmlAst';

export const pptxModel3dNamespace = 'http://schemas.microsoft.com/office/drawing/2017/model3d';
export const pptxModel3dRelationship = 'http://schemas.microsoft.com/office/2017/06/relationships/model3d';
const reusableModelTypes = new Set(['model/gltf-binary', 'model/gltf.binary']);
const modelGlbMime = 'model/gltf-binary';

type XmlElement = { kind: 'element'; name: { namespaceUri: string; localName: string } };
type Relationship = { id: string; type: string; target: string; targetMode: string; resolvedTarget?: string };
type ModelSource = { entries: Map<string, Uint8Array>; relationships: readonly Relationship[];
  contentTypes: unknown; relationshipNamespace: string; addResource: (part: string, mime?: string) => string };

const children = (node: XmlElement, namespace?: string, name?: string): XmlElement[] => childOoxmlElements(node, namespace, name);
function descendants(node: XmlElement): XmlElement[] {
  return children(node).flatMap(child => [child, ...descendants(child)]);
}
function shapeId(node: XmlElement | undefined, namespace: string): string | undefined {
  return node && getOoxmlAttribute(descendants(node).find(child => child.name.namespaceUri === namespace
    && child.name.localName === 'cNvPr'), '', 'id');
}

function validGlb(bytes: Uint8Array): boolean {
  if (bytes.byteLength < 20) return false;
  const data = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
  return data.getUint32(0, true) === 0x46546c67 && data.getUint32(4, true) === 2
    && data.getUint32(8, true) === bytes.byteLength && data.getUint32(16, true) === 0x4e4f534a
    && data.getUint32(12, true) <= bytes.byteLength - 20;
}

export function describePptxModel3d(model: XmlElement, source: ModelSource) {
  const relationId = (node: XmlElement | undefined) => getOoxmlAttribute(node, source.relationshipNamespace, 'embed')
    ?? getOoxmlAttribute(node, source.relationshipNamespace, 'link');
  const id = relationId(model);
  const relationship = source.relationships.find(item => item.id === id && item.type === pptxModel3dRelationship);
  const partPath = relationship?.targetMode === 'Internal' ? relationship.resolvedTarget : undefined;
  const bytes = partPath ? source.entries.get(partPath) : undefined;
  const contentType = partPath ? ooxmlContentTypeForPart(source.contentTypes, partPath) as string | undefined : undefined;
  const available = Boolean(bytes && contentType && reusableModelTypes.has(contentType) && validGlb(bytes));
  const raster = children(model, pptxModel3dNamespace, 'raster')[0];
  const rasterId = raster && relationId(children(raster, pptxModel3dNamespace, 'blip')[0]);
  const image = source.relationships.find(item => item.id === rasterId && item.targetMode === 'Internal'
    && item.type === source.relationshipNamespace + '/image');
  const imagePart = image?.resolvedTarget;
  const imageMime = imagePart && source.entries.has(imagePart) ? ooxmlContentTypeForPart(source.contentTypes,imagePart) as string | undefined : undefined;
  return Object.freeze({
    relationshipId: id as string | undefined,
    relationshipType: relationship?.type,
    targetMode: relationship?.targetMode,
    partPath, contentType, byteLength: bytes?.byteLength,
    externalTarget: relationship?.targetMode === 'External' ? relationship.target : undefined,
    resourceId: available && partPath ? source.addResource(partPath,modelGlbMime) : undefined,
    raster: raster ? Object.freeze({ relationshipId: rasterId, partPath: imagePart, mimeType: imageMime,
      renderer: getOoxmlAttribute(raster,'','rName'), rendererVersion: getOoxmlAttribute(raster,'','rVer'),
      resourceId: imagePart && imageMime?.startsWith('image/') ? source.addResource(imagePart,imageMime) : undefined,
    }) : undefined,
  });
}

export function readPptxSlideModels(partPath: string, presentationNamespace: string, source: ModelSource) {
  if (!source.relationships.some(item => item.type === pptxModel3dRelationship)) return Object.freeze([]);
  const raw = parseOoxmlXml(readArchiveText(source.entries,partPath),partPath);
  const slide = (childOoxmlElements(raw,presentationNamespace,'sld') as XmlElement[])[0];
  if (!slide) return Object.freeze([]);
  const frame = (node: XmlElement) => node.name.namespaceUri === presentationNamespace && node.name.localName === 'graphicFrame';
  const modelElement = (node: XmlElement) => descendants(node).find(child => child.name.namespaceUri === pptxModel3dNamespace && child.name.localName === 'model3d');
  const known = OOXML_NAMESPACE.markupCompatibility;
  const output: (ReturnType<typeof describePptxModel3d> & { drawingId?: string; primaryDrawingId?: string })[] = [];
  const visit = (node: XmlElement) => {
    if (node.name.namespaceUri === known && node.name.localName === 'AlternateContent') {
      const fallback = children(node,known,'Fallback')[0];
      const picture = fallback && children(fallback,presentationNamespace,'pic')[0];
      const rasterId = shapeId(picture,presentationNamespace);
      for (const choice of children(node,known,'Choice')) {
        for (const primary of children(choice).filter(frame)) {
          const model = modelElement(primary);
          if (model) output.push(Object.freeze({ drawingId: rasterId ?? shapeId(primary,presentationNamespace),
            primaryDrawingId: shapeId(primary,presentationNamespace), ...describePptxModel3d(model,source) }));
        }
      }
      return;
    }
    if (frame(node)) {
      const model = modelElement(node);
      if (model) output.push(Object.freeze({ drawingId: shapeId(node,presentationNamespace), ...describePptxModel3d(model,source) }));
      return;
    }
    children(node).forEach(visit);
  };
  visit(slide);
  return Object.freeze(output);
}
