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
import { childOoxmlElements, getOoxmlAttribute, parseOoxmlXml } from '@mokrew/document/opc/ooxml/xmlAst';
import { parseRelationships } from '@mokrew/document/opc/projection/xml';
import { canInsertProcessNode as canAppendWordProcessNode } from '@mokrew/document/drawing/process-diagram';
import { readDiagramHierarchy as readWordDiagramHierarchy } from '@mokrew/document/drawing/hierarchy-diagram';

const diagramDrawing = 'http://schemas.microsoft.com/office/drawing/2008/diagram';
type XmlElement = { kind: 'element'; name: { localName: string; namespaceUri: string }; children: XmlNode[] };
type XmlNode = XmlElement | Exclude<import('@mokrew/document/opc/ooxml/index').OoxmlXmlNode, {kind: 'element'}>;
const local = (node?: XmlElement) => node?.name.localName;
const children = (parent?: XmlElement): XmlElement[] => parent ? childOoxmlElements(parent, undefined, undefined) as XmlElement[] : [];
const child = (node: XmlElement | undefined, name: string, namespace?: string) => children(node).find(item =>
  local(item) === name && (!namespace || item.name.namespaceUri === namespace));
const attr = (node: XmlElement | undefined, name: string): string | undefined => getOoxmlAttribute(node, undefined, name);
const numberAttr = (node: XmlElement | undefined, name: string) => {
  const value = attr(node, name);
  return value && /^[+-]?\d+(\.\d+)?$/u.test(value) && Number.isFinite(Number(value)) ? Number(value) : undefined;
};
const bounded = (value: number | undefined) => value !== undefined && Math.abs(value) <= 2_147_483_647 ? value : 0;
const directText = (item?: XmlElement) => item?.children.flatMap(node => node.kind === 'text' ? [node.value] : []).join('') ?? '';

export type Relation = { id: string; type: string; target: string; targetMode?: string; resolvedTarget?: string };
type Package = {
  readText(path: string): string | undefined;
  hasPart(path: string): boolean;
  readXmlPart?(path: string): { tree: { children: XmlNode[] } };
  relationshipsBySource?: ReadonlyMap<string, readonly Relation[]>;
};
type Rect = { x: number; y: number; width: number; height: number };
type Transform = Rect & { rotation: number; flipH: boolean; flipV: boolean };
type DiagramText = { text: string; color?: string; bold?: boolean; fontSize?: number; alignment: string; frame?: Rect };
type DiagramGroup = Transform & { kind: 'group'; padding?: Rect; items: DiagramNode[] };
type DiagramShape = Transform & { kind: 'shape'; modelId?: string; geometry: string; fill?: string; stroke?: string; strokeWidth: number; label?: DiagramText; vectorPaths?: string[] };
type DiagramNode = DiagramGroup | DiagramShape;

export function readWordDrawingPartRoot(pkg: Package, partPath: string): XmlElement | undefined {
  if (!pkg.hasPart(partPath)) return undefined;
  if (pkg.readXmlPart) {
    return pkg.readXmlPart(partPath).tree.children.find((node): node is XmlElement => node.kind === 'element');
  }
  const xml = pkg.readText(partPath);
  return xml ? (parseOoxmlXml(xml, partPath).children as XmlNode[]).find((node: XmlNode) => node.kind === 'element') as XmlElement : undefined;
}

function internalPart(item: Relation | undefined, kind: string, pkg: Package) {
  if (!item?.type.endsWith('/' + kind) || item.targetMode === 'External') return undefined;
  const target = item.resolvedTarget ?? item.target;
  return pkg.hasPart(target) ? target : undefined;
}

export function readWordDiagramCache(pkg: Package, dataPart: string, dataModel: XmlElement, storyRelationships: ReadonlyMap<string, Relation>,
  size?: { width: number; height: number }, theme:Record<string,string> = {}) {
  const ext = children(child(dataModel, 'extLst')).flatMap(node => children(node))
    .find(node => local(node) === 'dataModelExt' && node.name.namespaceUri === diagramDrawing);
  const cacheId = attr(ext, 'relId');
  if (!cacheId) return undefined;
  // The Office extension normally attaches the relationship to the parent story.
  const storyCache = internalPart(storyRelationships.get(cacheId), 'diagramDrawing', pkg);
  const partPath = storyCache ?? internalPart(pkg.relationshipsBySource
    ? pkg.relationshipsBySource.get(dataPart)?.find(item => item.id === cacheId)
    : parseRelationships(pkg as Parameters<typeof parseRelationships>[0], dataPart).get(cacheId), 'diagramDrawing', pkg);
  if (!partPath) return undefined;
  try {
    const root = readWordDrawingPartRoot(pkg, partPath);
    const tree = child(root, 'spTree', diagramDrawing);
    if (!tree) return { partPath };
    const drawing = shapeList(tree, theme, 0, { remaining: 2_000 });
    return { partPath, drawing, canAppendNode: canAppendWordProcessNode(dataModel as Parameters<typeof canAppendWordProcessNode>[0], root as Parameters<typeof canAppendWordProcessNode>[1]), hierarchy: readWordDiagramHierarchy(dataModel, root, size) };
  } catch {
    return { partPath };
  }
}

export function transform(node: XmlElement | undefined): Transform {
  return {
    ...rectangle(node, 'off', 'ext'),
    rotation: bounded(numberAttr(node, 'rot')) / 60_000,
    flipH: ['1', 'true'].includes(attr(node, 'flipH') ?? ''),
    flipV: ['1', 'true'].includes(attr(node, 'flipV') ?? ''),
  };
}

export function rectangle(node: XmlElement | undefined, offsetType: string, extentType: string): Rect {
  const offset = child(node, offsetType);
  const extent = child(node, extentType);
  return { x: bounded(numberAttr(offset, 'x')), y: bounded(numberAttr(offset, 'y')),
    width: Math.max(0, bounded(numberAttr(extent, 'cx'))), height: Math.max(0, bounded(numberAttr(extent, 'cy'))) };
}

function shapeList(tree: XmlElement, theme: Record<string, string>, depth: number, budget: { remaining: number }): DiagramNode[] {
  if (depth > 20) return [];
  return children(tree).slice(0, 256).filter(node => node.name.namespaceUri === diagramDrawing).flatMap((node): DiagramNode[] => {
    if (--budget.remaining < 0) return [];
    if (local(node) === 'grpSp') {
      const xfrm = child(child(node, 'grpSpPr'), 'xfrm');
      return [{ kind: 'group', ...transform(xfrm), padding: rectangle(xfrm, 'chOff', 'chExt'),
        items: shapeList(node, theme, depth + 1, budget) }];
    }
    if (local(node) !== 'sp') return [];
    const properties = child(node, 'spPr');
    const box = transform(child(properties, 'xfrm'));
    if (!box.width || !box.height) return [];
    const line = child(properties, 'ln');
    const label = parseLabel(node, theme);
    const paths = line && properties && child(properties, 'noFill') ? strokePaths(properties, box) : [];
    return [{ ...box, kind: 'shape', modelId: attr(node, 'modelId'),
      geometry: attr(child(properties, 'prstGeom'), 'prst') ?? '',
      fill: paint(properties, theme), stroke: paint(line, theme), strokeWidth: Math.max(0, bounded(numberAttr(line, 'w'))),
      ...(paths.length ? { vectorPaths: paths } : {}),
      ...(label ? { label } : {}), }];
  });
}

function strokePaths(properties: XmlElement, frame: Rect): string[] {
  const paths = children(child(child(properties, 'custGeom'), 'pathLst')).slice(0, 32);
  return paths.flatMap(path => {
    const width = numberAttr(path, 'w') ?? frame.width, height = numberAttr(path, 'h') ?? frame.height;
    const operations = children(path);
    if (width <= 0 || height <= 0 || !operations.length || operations.length > 512 || local(operations[0]) !== 'moveTo') return [];
    const points: string[] = [];
    for (const operation of operations) {
      const verb = local(operation) === 'moveTo' ? 'M' : local(operation) === 'lnTo' ? 'L' : '';
      const point = child(operation, 'pt');
      const x = numberAttr(point, 'x'), y = numberAttr(point, 'y');
      if (!verb || x === undefined || y === undefined) return [];
      points.push(verb + bounded(x * frame.width / width) + ' ' + bounded(y * frame.height / height));
    }
    return [points.join(' ')];
  });
}

export function parseLabel(node: XmlElement, theme: Record<string, string>): DiagramText | undefined {
  const body = child(node, 'txBody');
  const paragraphs = children(body).filter(item => local(item) === 'p');
  const text = paragraphs.map(paragraph => children(paragraph).map(item => {
    if (local(item) === 'br') return '\n';
    return ['r', 'fld'].includes(item.name.localName) ? directText(child(item, 't')) : '';
  }).join('')).join('\n');
  if (!text.trim()) return undefined;
  const pPr = child(paragraphs[0], 'pPr');
  const defaults = child(pPr, 'defRPr');
  const runProperties = child(child(paragraphs[0], 'r'), 'rPr');
  const fontSize = numberAttr(runProperties, 'sz') ?? numberAttr(defaults, 'sz');
  const txTransform = child(node, 'txXfrm', diagramDrawing);
  const frame = txTransform ? rectangle(txTransform, 'off', 'ext') : undefined;
  const alignment = attr(pPr, 'algn') ?? 'ctr';
  const fontReference = child(child(node, 'style'), 'fontRef');
  const color = paint(runProperties, theme) ?? paint(defaults, theme) ?? diagramColor(children(fontReference)[0], theme);
  return { text, color,
    bold: ['true', '1'].includes(attr(runProperties, 'b') ?? attr(defaults, 'b') ?? ''),
    alignment, ...(fontSize && { fontSize: Math.min(96, fontSize / 100) }),
    ...(frame?.width && frame.height ? { frame } : {}) };
}

export function paint(properties: XmlElement | undefined, theme: Record<string, string> = {}): string | undefined {
  if (child(properties, 'noFill')) return 'transparent';
  return diagramColor(children(child(properties, 'solidFill'))[0], theme);
}

export function diagramColor(solid: XmlElement | undefined, theme: Record<string, string>): string | undefined {
  const kind = local(solid);
  const key = attr(solid, 'val') ?? '';
  if (kind === 'prstClr' && /^[a-z][a-zA-Z]+$/u.test(key) && !children(solid).length) {
    // DrawingML uses abbreviated prefixes for some of the CSS named colors.
    return key.replace(/^dk(?=[A-Z])/u, 'dark').replace(/^lt(?=[A-Z])/u, 'light').replace(/^med(?=[A-Z])/u, 'medium').toLowerCase();
  }
  const aliases: Record<string, string> = { bg1: 'lt1', bg2: 'lt2', tx1: 'dk1', tx2: 'dk2' };
  const defaults: Record<string, string> = { lt1: 'FFFFFF', lt2: 'EEECE1', dk1: '000000', dk2: '1F497D',
    accent1: '4472C4', accent2: 'ED7D31', accent3: 'A5A5A5', accent4: 'FFC000', accent5: '5B9BD5', accent6: '70AD47' };
  const themeKey = aliases[key] ?? key;
  const color = kind === 'srgbClr' ? key : kind === 'sysClr' ? attr(solid, 'lastClr')
    : kind === 'schemeClr' ? theme[key] ?? theme[themeKey] ?? defaults[themeKey] : undefined;
  if (!color || !/^[0-9a-f]{6}$/iu.test(color)) return undefined;
  let channels = [0, 2, 4].map(index => Number.parseInt(color.slice(index, index + 2), 16));
  let alpha = 1;
  const clamp = (value: number) => Math.min(1, Math.max(0, value));
  for (const effect of children(solid)) {
    const raw = attr(effect, 'val');
    if (!raw || !/^[+-]?\d+(\.\d+)?%?$/u.test(raw)) continue;
    const value = raw.endsWith('%') ? Number(raw.slice(0, -1)) / 100 : Number(raw) / 100_000;
    if (local(effect) === 'tint') channels = channels.map(channel => 255 - (255 - channel) * clamp(value));
    else if (local(effect) === 'shade') channels = channels.map(channel => channel * clamp(value));
    else if (local(effect) === 'alpha') alpha = clamp(value);
    else if (local(effect) === 'alphaOff') alpha = clamp(alpha + value);
    else if (local(effect) === 'alphaMod') alpha = clamp(alpha * value);
  }
  if (alpha < 1) channels.push(alpha * 255);
  return '#' + channels.map(channel => Math.round(channel).toString(16).padStart(2, '0')).join('').toUpperCase();
}
