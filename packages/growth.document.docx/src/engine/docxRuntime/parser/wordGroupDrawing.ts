/*!
 * Mokrew
 * Copyright (c) 2026 Chen Jiandong
 * SPDX-License-Identifier: LicenseRef-Mokrew-1.0
 *
 * Licensed under the Mokrew License 1.0.
 * Free for personal, non-commercial use. Commercial use requires prior authorization.
 * Third-party materials retain their own terms.
 * https://github.com/isJDongYa/mokrew/blob/main/LICENSE
 */
import { optionalField } from '@mokrew/contracts/field-values';
import {gvmlPart} from '../wordDrawingExtensions.js';
import { shapeStyleReferences, type ThemeFormats } from './wordThemeFormats.js';
import { wordShapeTextNode } from '../ast/shapeLabel.js';
import { readWordTextBox, shapeCaption } from './wordTextBox.js';
import { groupDrawingOptions } from '../wordDrawingOptions.js';
import { childOoxmlElements, getOoxmlAttribute } from '@mokrew/document/opc/ooxml/xmlAst';
import { OOXML_NAMESPACE as ns } from '@mokrew/document/opc/ooxml/namespaces';
import { paint, parseLabel, rectangle, transform } from './wordDiagramDrawing.js';
import { readWordShapeGeometry } from './wordShapeGeometry.js';
import { readWordPictureCrop } from '../wordPictures.js';

type XmlElement = import('@mokrew/document/opc/ooxml/index').OoxmlXmlElement;
type Rect = ReturnType<typeof rectangle>;
type Transform = ReturnType<typeof transform> & {name?:string};
type Resource = { resourceId: string; relationshipId: string };
type Relationship = (relationshipId: string) => Resource | undefined;
type RelatedDrawing = (kind: 'chart' | 'ink' | 'gvmlInk', relationshipId: string) => { partPath: string; model: unknown } | undefined;
type Shape = Transform & {
  kind: 'shape';
  modelId?: string;
  geometry: string;
  geometryDetail?: ReturnType<typeof readWordShapeGeometry>;
  fill?: string;
  stroke?: string;
  strokeWidth: number;
  label?: ReturnType<typeof parseLabel>;
  shapeLabel?: ReturnType<typeof shapeCaption>;
};
type Picture = Transform & Resource & { kind: 'picture'; modelId?: string; crop?: ReturnType<typeof readWordPictureCrop> };
type Group = Transform & { kind: 'group'; modelId?: string; padding: Rect; items: Node[] };
type GraphicalContent = Transform & { kind: 'chart' | 'ink'; modelId?: string; partPath: string; model: unknown };
type Node = Shape | Picture | Group | GraphicalContent;
type DrawingGroup = { kind: 'locked-canvas' | 'word-canvas' | 'shape-group'; fill?:string; viewport: Rect; items: Group[]; unsupported: string[];
  gvml?:boolean; drawingOptions?:ReturnType<typeof groupDrawingOptions> };

const wordGroup = ns.wordprocessingGroup;
const canvases = new Set<string>([ns.lockedCanvas, ns.strictLockedCanvas]);
const drawingParts = new Set<string>([ns.wordprocessingDrawing,ns.strictWordprocessingDrawing]);
const main = new Set<string>([ns.drawingml, ns.strictDrawingml]);
const picture = new Set<string>([ns.picture, ns.strictPicture]);
const drawn = new Set<string>([...drawingParts,...main, ...picture, ns.wordprocessingShape]);
const children = (node?: XmlElement): XmlElement[] => node ? childOoxmlElements(node, undefined, undefined) : [];
const child = (node: XmlElement | undefined, local: string) => children(node).find(item => item.name.localName === local);
const attr = (node: XmlElement | undefined, local: string): string | undefined => getOoxmlAttribute(node, undefined, local);
const number = (value: string | undefined) => value && /^\d+$/u.test(value) && Number.isSafeInteger(Number(value)) ? Number(value) : 0;
const relationId = (node: XmlElement | undefined, key: string): string | undefined =>
  getOoxmlAttribute(node, ns.relationshipAttributes, key) ?? getOoxmlAttribute(node, ns.strictRelationshipAttributes, key);

const nonvisual = new Set(['nvGrpSpPr', 'cNvPr', 'cNvGrpSpPr', 'grpSpPr', 'extLst']);

// Native wp:txbxContent hosts Word blocks. Do not flatten DrawingML text,
// deleted runs, instruction text or unrelated extension payloads into it.
function shapeLabel(shape:XmlElement):ReturnType<typeof parseLabel> {
  const wp=shape.name.namespaceUri,word=wp===ns.strictWordprocessingDrawing?ns.strictWordprocessingml:ns.wordprocessingml;
  const box=children(shape).find(n=>n.name.namespaceUri===wp && n.name.localName==='txbx');
  const story=children(box).find(n=>n.name.namespaceUri===wp && n.name.localName==='txbxContent');
  if (!story)return;
  const lines:string[]=[];
  function visit(node:XmlElement,depth:number) {
    if(depth>48)return;
    for (const child of children(node)) {
      if(child.name.namespaceUri!==word)continue;
      const name=child.name.localName;
      if(name==='p')lines.push('');
      if(name==='t'&&lines.length) {
        lines[lines.length-1]+=child.children.map(n=>n.kind==='text'?n.value:'').join('');
      } else if(['tab','br','cr'].includes(name)&&lines.length) {
        lines[lines.length-1]+=name==='tab'?'\t':'\n';
      } else if(['p','r','tbl','tr','tc','hyperlink','sdt','sdtContent','customXml','ins','moveTo','smartTag'].includes(name)){
        visit(child,depth+1);
      }
    }
  }
  visit(story,0);
  if(lines.length)return {text:lines.join('\n'),bold:false,alignment:'l'};
  return undefined;
}

export function readWordDrawingGroup(drawing: XmlElement, extent: { width?: number; height?: number }, resolvePicture: Relationship,
  resolveDrawing: RelatedDrawing, labelStyle:Parameters<typeof shapeCaption>[1], theme: Record<string, string> = {}, formats?:ThemeFormats,
  original:(node:XmlElement)=>XmlElement=node=>node): DrawingGroup | undefined {
  const graphic = children(drawing).find(item => main.has(item.name.namespaceUri) && item.name.localName === 'graphic');
  const data = child(graphic, 'graphicData');
  const uri = attr(data, 'uri');
  if (!uri) return;
  const canvas=uri===ns.wordprocessingCanvas;
  const root = children(data).find(item => item.name.namespaceUri === uri && (
    canvas && item.name.localName === 'wpc' || drawingParts.has(uri) && ['wgp','wpc','wsp'].includes(item.name.localName) || canvases.has(uri) && item.name.localName === 'lockedCanvas' || uri === wordGroup && item.name.localName === 'wgp'
      || main.has(uri) && item.name.localName === 'grpSp'));
  if (!root) return;
  const standard=drawingParts.has(uri);
  const gvml=main.has(uri);
  if (canvas && (graphic?.name.namespaceUri!==data?.name.namespaceUri||children(data).length!==1)) return;
  if (standard) {
    const family=uri===ns.strictWordprocessingDrawing?ns.strictDrawingml:ns.drawingml;
    if(graphic?.name.namespaceUri!==family||data?.name.namespaceUri!==family||children(data).length!==1)return;
  }
  const locked = canvases.has(root.name.namespaceUri);
  if(locked) {
    const family=uri===ns.strictLockedCanvas?ns.strictDrawingml:ns.drawingml;
    if(graphic?.name.namespaceUri!==family||data?.name.namespaceUri!==family||
      children(data).filter(n=>n.name.namespaceUri===uri&&n.name.localName==='lockedCanvas').length!==1)return;
  }
  const frame = { x:0, y:0, width:(extent.width || 180) * 12_700, height:(extent.height || 100) * 12_700 };
  const issues = new Set<string>();
  let budget = 2_000;

  function readGroup(source: XmlElement, level: number, missing?: Rect): Group {
    const canvasRoot=canvas && source===root;
    const properties = canvasRoot ? undefined : child(source, 'grpSpPr');
    const sourceTransform = child(properties, 'xfrm');
    const native = transform(sourceTransform);
    const box = native.width && native.height ? native : { ...native, ...missing };
    const input = rectangle(sourceTransform, 'chOff', 'chExt');
    const padding = input.width && input.height ? input : { x:0, y:0, width:box.width, height:box.height };
    const identity = child(source, 'cNvPr') ?? child(child(source, 'nvGrpSpPr'), 'cNvPr');
    const modelId = attr(identity, 'id');
    const items: Node[] = [];
    const standalone=standard && source===root && source.name.localName==='wsp';
    const members=standalone?[source]:children(source);
    // A direct a14:contentPart can be marked ignorable. Read this specific
    // GVML member without opting into arbitrary a14 Choice branches.
    if(gvml && !members.some(n=>n.name.namespaceUri===ns.drawing2010 && n.name.localName==='contentPart')){
      const originalMembers=children(original(source));
      if(originalMembers.some(n=>n.name.namespaceUri===ns.drawing2010 && n.name.localName==='contentPart')){
        const selected=new Map(members.map(child=>[original(child),child]));
        const merged=originalMembers.flatMap(child=>{
          const projected=selected.get(child);
          return projected?[projected]:child.name.namespaceUri===ns.drawing2010 && child.name.localName==='contentPart'?[child]:[];
        });
        if(merged.filter(child=>child.name.namespaceUri!==ns.drawing2010).length===members.length)members.splice(0,members.length,...merged);
      }
    }
    for (const item of members) {
      const { localName, namespaceUri } = item.name;
      if (canvasRoot) {
        if (namespaceUri===uri && ['whole','bg','extLst'].includes(localName)) continue;
        if (!(namespaceUri===wordGroup && localName==='wgp' ||
            namespaceUri===ns.wordprocessingShape && localName==='wsp' ||
            picture.has(namespaceUri) && localName==='pic' ||
            namespaceUri===ns.word2010 && localName==='contentPart' ||
            namespaceUri===uri && localName==='graphicFrame')) {
          issues.add(localName);
          continue;
        }
      } else if (nonvisual.has(localName)||standard&&namespaceUri===uri&&['whole','bg'].includes(localName)) continue;
      if (--budget < 0 || level > 24) {
        issues.add(localName);
        break;
      }
      if (canvasRoot && namespaceUri===wordGroup && localName==='wgp' ||
          localName === 'grpSp' && (namespaceUri === wordGroup || main.has(namespaceUri)) ||
          standard&&namespaceUri===uri&&['wgp','grpSp'].includes(localName)) {
        items.push(readGroup(item, level + 1));
        continue;
      }
      if (localName === 'contentPart' || localName === 'graphicFrame') {
        const ink = localName === 'contentPart';
        const part=ink && gvml && source.name.namespaceUri===uri && source.name.localName==='grpSp'
          ? gvmlPart(item) : undefined;
        if (ink && !part && ![ns.word2010,ns.wordprocessingDrawing,ns.strictWordprocessingDrawing].some(n=>n===namespaceUri)) {
          issues.add(localName);
          continue;
        }
        const graphic = child(child(item, 'graphic'), 'graphicData');
        const chart = children(graphic).find(node => node.name.localName === 'chart'
          && (node.name.namespaceUri === ns.chart || node.name.namespaceUri === ns.strictChart));
        const relationship = part?.relationshipId ?? relationId(ink ? item : chart, 'id');
        const kind = ink ? 'ink' : 'chart';
        const content = relationship && resolveDrawing(part?'gvmlInk':kind, relationship);
        const named = child(item, 'cNvPr') ?? child(child(item, ink ? 'nvContentPartPr' : 'nvGraphicFramePr'), 'cNvPr');
        if (content) items.push({ kind, ...transform(child(item, 'xfrm')), ...optionalField('modelId', attr(named, 'id')), ...optionalField('name', attr(named,'name')), ...(part?{relationshipId:part.relationshipId,bwMode:part.bwMode}:{}), ...content });
        else issues.add(localName);
        continue;
      }
      const geometry = child(item, 'spPr');
      if (localName === 'pic' && (picture.has(namespaceUri) || main.has(namespaceUri))) {
        const image = child(child(item, 'blipFill'), 'blip');
        const related = relationId(image, 'embed') ?? relationId(image, 'link');
        const resource = related && resolvePicture(related);
        const identity=child(child(item, 'nvPicPr'), 'cNvPr');
        const modelId=attr(identity,'id');
        const crop = readWordPictureCrop(child(item,'blipFill'));
        if (resource) items.push({ kind:'picture', ...transform(child(geometry,'xfrm')), ...resource, ...optionalField('modelId', modelId), ...optionalField('name', attr(identity,'name')), ...(crop ? {crop} : {}) });
        else issues.add(localName);
        continue;
      }
      if ((localName === 'sp' || localName === 'wsp' || localName === 'cxnSp' || localName === 'txSp') && drawn.has(namespaceUri)) {
        const line = child(geometry, 'ln');
        const identity = child(item, 'cNvPr') ?? child(child(item, localName === 'cxnSp' ? 'nvCxnSpPr' : 'nvSpPr'), 'cNvPr');
        const modelId = attr(identity, 'id');
        const geometryName = attr(child(geometry, 'prstGeom'), 'prst') ?? (localName === 'cxnSp' ? 'line' : 'rect');
        const local=transform(child(localName==='txSp'?item:geometry,'xfrm'));
        const box=standalone&&!local.width&&!local.height?{...local,...frame}:local;
        const geometryDetail = readWordShapeGeometry(geometry, box.width, box.height);
        const refs=shapeStyleReferences(item,geometry,theme,formats);
        const caption=namespaceUri===ns.wordprocessingShape && wordShapeTextNode(item)
          ? shapeCaption(readWordTextBox(item,theme,undefined,undefined),labelStyle) : undefined;
        items.push({ kind:'shape', ...box, ...optionalField('modelId', modelId), ...optionalField('name', attr(identity,'name')), geometry:geometryName, ...(geometryDetail ? { geometryDetail } : {}),
          ...refs, ...optionalField('fill',paint(geometry, theme) ?? refs.fill ?? paint(properties, theme)), ...optionalField('stroke',paint(line, theme) ?? refs.stroke),
          strokeWidth:number(attr(line, 'w')) || refs.strokeWidth || 0,
          ...(caption ? {shapeLabel:caption} : optionalField('label',standard&&namespaceUri===uri?shapeLabel(item):parseLabel(child(item, 'txSp') ?? item, theme))),
        });
        continue;
      }
      issues.add(localName);
    }
    return { ...box, kind:'group', ...optionalField('modelId', modelId), ...optionalField('name', attr(identity,'name')), padding, items };
  }
  const tree = readGroup(root, 0, frame);
  const viewport = { x:tree.x, y:tree.y, width:tree.width, height:tree.height };
  const fill=canvas ? paint(children(root).find(item=>item.name.namespaceUri===uri && item.name.localName==='bg'), theme) : undefined;
  return { kind:locked ? 'locked-canvas' : canvas ? 'word-canvas' : 'shape-group', ...(fill?{fill}:{}), viewport, items:[tree], unsupported:[...issues],
    ...(gvml?{gvml:true}:{}),
    ...(locked||standard?{drawingOptions:groupDrawingOptions(root)}:{}) };
}
