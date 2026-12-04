import { childOoxmlElements, getOoxmlAttribute } from '@mokrew/document/opc/ooxml/xmlAst';
import { OOXML_NAMESPACE as ns } from '@mokrew/document/opc/ooxml/namespaces';
import { paint, parseLabel, rectangle, transform } from './wordDiagramDrawing.js';
import { readWordShapeGeometry } from './wordShapeGeometry.js';
import { readWordPictureCrop } from '../wordPictures.js';

type XmlElement = Parameters<typeof transform>[0] & { name: { namespaceUri: string; localName: string } };
type Rect = ReturnType<typeof rectangle>;
type Transform = ReturnType<typeof transform>;
type Resource = { resourceId: string; relationshipId: string };
type Relationship = (relationshipId: string) => Resource | undefined;
type RelatedDrawing = (kind: 'chart' | 'ink', relationshipId: string) => { partPath: string; model: unknown } | undefined;
type Shape = Transform & {
  kind: 'shape';
  modelId?: string;
  geometry: string;
  geometryDetail?: ReturnType<typeof readWordShapeGeometry>;
  fill?: string;
  stroke?: string;
  strokeWidth: number;
  label?: ReturnType<typeof parseLabel>;
};
type Picture = Transform & Resource & { kind: 'picture'; modelId?: string; crop?: ReturnType<typeof readWordPictureCrop> };
type Group = Transform & { kind: 'group'; modelId?: string; padding: Rect; items: Node[] };
type GraphicalContent = Transform & { kind: 'chart' | 'ink'; modelId?: string; partPath: string; model: unknown };
type Node = Shape | Picture | Group | GraphicalContent;
type DrawingGroup = { kind: 'locked-canvas' | 'shape-group'; viewport: Rect; items: Group[]; unsupported: string[] };

const wordGroup = ns.wordprocessingGroup;
const canvases = new Set<string>([ns.lockedCanvas, ns.strictLockedCanvas]);
const main = new Set<string>([ns.drawingml, ns.strictDrawingml]);
const picture = new Set<string>([ns.picture, ns.strictPicture]);
const drawn = new Set<string>([...main, ...picture, ns.wordprocessingShape]);
const children = (node?: XmlElement): XmlElement[] => node ? childOoxmlElements(node, undefined, undefined) : [];
const child = (node: XmlElement | undefined, local: string) => children(node).find(item => item.name.localName === local);
const attr = (node: XmlElement | undefined, local: string): string | undefined => getOoxmlAttribute(node, undefined, local);
const number = (value: string | undefined) => value && /^\d+$/u.test(value) && Number.isSafeInteger(Number(value)) ? Number(value) : 0;
const relationId = (node: XmlElement | undefined, key: string): string | undefined =>
  getOoxmlAttribute(node, ns.relationshipAttributes, key) ?? getOoxmlAttribute(node, ns.strictRelationshipAttributes, key);

const nonvisual = new Set(['nvGrpSpPr', 'cNvPr', 'cNvGrpSpPr', 'grpSpPr', 'extLst']);

export function readWordDrawingGroup(drawing: XmlElement, extent: { width?: number; height?: number }, resolvePicture: Relationship,
  resolveDrawing: RelatedDrawing, theme: Record<string, string> = {}): DrawingGroup | undefined {
  const graphic = children(drawing).find(item => main.has(item.name.namespaceUri) && item.name.localName === 'graphic');
  const data = child(graphic, 'graphicData');
  const uri = attr(data, 'uri');
  if (!uri) return;
  const root = children(data).find(item => item.name.namespaceUri === uri && (
    canvases.has(uri) && item.name.localName === 'lockedCanvas' || uri === wordGroup && item.name.localName === 'wgp'
      || main.has(uri) && item.name.localName === 'grpSp'));
  if (!root) return;
  const locked = canvases.has(root.name.namespaceUri);
  const frame = { x:0, y:0, width:(extent.width || 180) * 12_700, height:(extent.height || 100) * 12_700 };
  const issues = new Set<string>();
  let budget = 2_000;

  function readGroup(source: XmlElement, level: number, missing?: Rect): Group {
    const properties = child(source, 'grpSpPr');
    const sourceTransform = child(properties, 'xfrm');
    const native = transform(sourceTransform);
    const box = native.width && native.height ? native : { ...native, ...missing };
    const input = rectangle(sourceTransform, 'chOff', 'chExt');
    const padding = input.width && input.height ? input : { x:0, y:0, width:box.width, height:box.height };
    const identity = child(source, 'cNvPr') ?? child(child(source, 'nvGrpSpPr'), 'cNvPr');
    const modelId = attr(identity, 'id');
    const items: Node[] = [];
    for (const item of children(source)) {
      const { localName, namespaceUri } = item.name;
      if (nonvisual.has(localName)) continue;
      if (--budget < 0 || level > 24) {
        issues.add(localName);
        break;
      }
      if (localName === 'grpSp' && (namespaceUri === wordGroup || main.has(namespaceUri))) {
        items.push(readGroup(item, level + 1));
        continue;
      }
      if (localName === 'contentPart' || localName === 'graphicFrame') {
        const ink = localName === 'contentPart';
        const graphic = child(child(item, 'graphic'), 'graphicData');
        const chart = children(graphic).find(node => node.name.localName === 'chart'
          && (node.name.namespaceUri === ns.chart || node.name.namespaceUri === ns.strictChart));
        const relationship = relationId(ink ? item : chart, 'id');
        const kind = ink ? 'ink' : 'chart';
        const content = relationship && resolveDrawing(kind, relationship);
        const named = child(item, 'cNvPr') ?? child(child(item, ink ? 'nvContentPartPr' : 'nvGraphicFramePr'), 'cNvPr');
        if (content) items.push({ kind, ...transform(child(item, 'xfrm')), modelId:attr(named, 'id'), ...content });
        else issues.add(localName);
        continue;
      }
      const geometry = child(item, 'spPr');
      if (localName === 'pic' && (picture.has(namespaceUri) || main.has(namespaceUri))) {
        const image = child(child(item, 'blipFill'), 'blip');
        const related = relationId(image, 'embed') ?? relationId(image, 'link');
        const resource = related && resolvePicture(related);
        const modelId = attr(child(child(item, 'nvPicPr'), 'cNvPr'), 'id');
        const crop = readWordPictureCrop(child(item,'blipFill'));
        if (resource) items.push({ kind:'picture', ...transform(child(geometry,'xfrm')), ...resource, modelId, ...(crop ? {crop} : {}) });
        else issues.add(localName);
        continue;
      }
      if ((localName === 'sp' || localName === 'wsp' || localName === 'cxnSp' || localName === 'txSp') && drawn.has(namespaceUri)) {
        const line = child(geometry, 'ln');
        const identity = child(item, 'cNvPr') ?? child(child(item, localName === 'cxnSp' ? 'nvCxnSpPr' : 'nvSpPr'), 'cNvPr');
        const modelId = attr(identity, 'id');
        const geometryName = attr(child(geometry, 'prstGeom'), 'prst') ?? (localName === 'cxnSp' ? 'line' : 'rect');
        const box = transform(child(geometry,'xfrm'));
        const geometryDetail = readWordShapeGeometry(geometry, box.width, box.height);
        items.push({ kind:'shape', ...box, modelId, geometry:geometryName, ...(geometryDetail ? { geometryDetail } : {}),
          fill:paint(geometry, theme) ?? paint(properties, theme), stroke:paint(line, theme), strokeWidth:number(attr(line, 'w')),
          label:parseLabel(child(item, 'txSp') ?? item, theme),
        });
        continue;
      }
      issues.add(localName);
    }
    return { ...box, kind:'group', modelId, padding, items };
  }
  const tree = readGroup(root, 0, frame);
  const viewport = { x:tree.x, y:tree.y, width:tree.width, height:tree.height };
  return { kind:locked ? 'locked-canvas' : 'shape-group', viewport, items:[tree], unsupported:[...issues] };
}
