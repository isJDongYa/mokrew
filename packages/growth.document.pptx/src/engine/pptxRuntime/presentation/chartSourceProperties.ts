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
import { itemAt } from '@mokrew/contracts/field-values';
import type { OoxmlXmlElement, OoxmlXmlNode } from '@mokrew/document/opc/ooxml/index';
import { readArchiveText } from '@mokrew/document/opc/opc/package';
import { processMarkupCompatibility } from '@mokrew/document/opc/ooxml/mce';
import { OOXML_NAMESPACE, SUPPORTED_PPTX_NAMESPACES } from '@mokrew/document/opc/ooxml/namespaces';
import { ooxmlContentTypeForPart } from '@mokrew/document/opc/ooxml/packageModel';
import { childOoxmlElements, getOoxmlAttribute, parseOoxmlXml } from '@mokrew/document/opc/ooxml/xmlAst';
import { editableChartText, readChartTitle } from './chartAppearance.js';
import { elementText } from './editorXmlSupport.js';
import { pptxRelationshipsFor } from './package.js';

type Entries = ReadonlyMap<string, Uint8Array>;
type PackageModel = Parameters<typeof pptxRelationshipsFor>[0];
type XmlElement = { kind: 'element'; name: { namespaceUri: string; localName: string } };
type Relationship = { id: string; type: string; targetMode: string; resolvedTarget?: string };

const chartStyleRelationship = 'http://schemas.microsoft.com/office/2012/relationships/';
const chartStyleNamespace = 'http://schemas.microsoft.com/office/drawing/2012/chartStyle';
export const chartExtensionNamespace = 'http://schemas.microsoft.com/office/drawing/2014/chartex';
export const chartExtensionRelationship = 'http://schemas.microsoft.com/office/2014/relationships/chartEx';
const relativeTypes = new Map([
  ['depthPercent', [20, 2000]], ['hPercent', [5, 500]], ['gapWidth', [0, 500]], ['gapDepth', [0, 500]],
  ['secondPieSize', [5, 200]], ['holeSize', [10, 90]], ['lblOffset', [0, 1000]], ['overlap', [-100, 100]],
  ['bubbleScale', [0, 300]], ['thickness', [0, 100]],
]);
const axisTypes = new Map([['valAx', 'value'], ['catAx','category'], ['dateAx','date'], ['serAx','series']]);
const positions = new Map([['l','left'],['r','right'],['t','top'],['b','bottom']]);
const chartExLayouts = new Map([
  ['boxWhisker', 'box-whisker'], ['clusteredColumn', 'column'], ['funnel', 'funnel'], ['paretoLine', 'pareto-line'],
  ['regionMap', 'region-map'], ['sunburst', 'sunburst'], ['treemap', 'treemap'], ['waterfall', 'waterfall'],
]);
const nodes = (node: XmlElement | undefined, localName?: string): XmlElement[] => node
  ? childOoxmlElements(node, node.name.namespaceUri, localName) : [];
const child = (node: XmlElement | undefined, localName: string) => nodes(node, localName)[0];
const attribute = (node: XmlElement | undefined, key: string): string | undefined => getOoxmlAttribute(node, '', key);
const valueOf = (node: XmlElement | undefined, key: string) => attribute(child(node, key), 'val');
import { compactPptxFields as compact } from '../ast/dictionary.js';
const finite = (value: string | undefined) => value !== undefined && value.trim() && Number.isFinite(Number(value)) ? Number(value) : undefined;
const truth = (value: string | undefined) => value === '1' || value === 'true';

function walk(element: XmlElement, parent: string[] = []): { element: XmlElement; path: string[] }[] {
  const path = [...parent, element.name.localName];
  return [{ element, path }, ...nodes(element).flatMap(next => walk(next, path))];
}

function linkedPart(entries: Entries, relation: Relationship | undefined) {
  const partPath = relation?.targetMode === 'Internal' ? relation.resolvedTarget : undefined;
  return partPath && entries.has(partPath) && relation ? Object.freeze({ relationshipId: relation.id, partPath }) : undefined;
}

export function readPptxTransitionalChartProperties(entries: Entries, pkg: PackageModel, part: string, root: XmlElement) {
  if (root?.name.namespaceUri !== OOXML_NAMESPACE.chart) return undefined;
  const chart = child(root, 'chart');
  const view3D = child(chart, 'view3D');
  const plot = child(chart, 'plotArea');
  const branches = [view3D, plot, child(chart, 'floor'), child(chart, 'sideWall'), child(chart, 'backWall')];
  const values = branches.flatMap(branch => branch ? walk(branch) : []).flatMap(({ element, path }) => {
    const bounds = relativeTypes.get(element.name.localName);
    const source = attribute(element, 'val');
    if (!bounds || source === undefined) return [];
    const decimal = source.trim();
    const suffix = decimal.endsWith('%');
    const parsed = /^(?:[+-]?\d+|[+-]?\d+(?:\.\d+)?%)$/u.test(decimal) ? Number(suffix ? decimal.slice(0,-1) : decimal) : undefined;
    return [Object.freeze({ path: path.join('/'), source,
      ...(parsed !== undefined && parsed >= itemAt(bounds, 0) && parsed <= itemAt(bounds, 1) ? { percentage: parsed } : {}) })];
  });
  const declaration = child(child(root, 'printSettings'), 'legacyDrawingHF');
  const id = declaration && getOoxmlAttribute(declaration, OOXML_NAMESPACE.relationshipAttributes, 'id');
  const relationship = (pptxRelationshipsFor(pkg, part) as readonly Relationship[]).find(item =>
    item.id === id && item.type === OOXML_NAMESPACE.relationshipAttributes + '/vmlDrawing');
  const legacy = linkedPart(entries, relationship);
  const legacyDrawing = id && Object.freeze({ relationshipId: id, ...legacy, ...(legacy ? {
    imageParts: Object.freeze((pptxRelationshipsFor(pkg, legacy.partPath) as readonly Relationship[])
      .filter(item => item.type === OOXML_NAMESPACE.relationshipAttributes + '/image')
      .flatMap(item => { const link = linkedPart(entries,item); return link ? [link] : []; })),
  } : {}) });
  return values.length || legacyDrawing ? Object.freeze({ values: Object.freeze(values), ...(legacyDrawing ? { legacyDrawing } : {}) }) : undefined;
}

// Drawing anchors are carried in a separate part. The chart relationship and
// the chartSpace reference must agree before attaching them to a visible plot.
export function readPptxChartUserShapes(entries: Entries, pkg: PackageModel, part: string, root: XmlElement) {
  const declaration = child(root, 'userShapes');
  if (!declaration || root.name.localName !== 'chartSpace') return undefined;
  const chart = root.name.namespaceUri;
  const strict = chart === OOXML_NAMESPACE.strictChart;
  if (!strict && chart !== OOXML_NAMESPACE.chart) return undefined;
  const rel = strict ? OOXML_NAMESPACE.strictRelationshipAttributes : OOXML_NAMESPACE.relationshipAttributes;
  const relationshipId = getOoxmlAttribute(declaration, rel, 'id');
  const relationships = pptxRelationshipsFor(pkg, part) as readonly Relationship[];
  const target = linkedPart(entries, relationships.find(r => r.id === relationshipId && r.type === rel + '/chartUserShapes'));
  if (!target || ooxmlContentTypeForPart(pkg.contentTypes, target.partPath)
    !== 'application/vnd.openxmlformats-officedocument.drawingml.chartshapes+xml') return undefined;
  const content = linkedXmlRoot(entries, target.partPath);
  if (content?.name.namespaceUri !== chart || content.name.localName !== 'userShapes') return undefined;
  const ns = chart + 'Drawing';
  function object(node: XmlElement, depth = 0): Record<string, unknown> | undefined {
    const kind = node.name.localName;
    if (depth >= 64 || !['sp','pic','cxnSp','graphicFrame','grpSp'].includes(kind)) return undefined;
    const nv = child(node, 'nv' + kind.charAt(0).toUpperCase() + kind.slice(1) + 'Pr');
    const props = child(nv, 'cNvPr');
    const id = attribute(props, 'id');
    if (!id) return undefined;
    const members = kind === 'grpSp' ? Object.freeze(nodes(node)
      .map(member => object(member, depth + 1)).filter(Boolean)) : undefined;
    return Object.freeze(compact({kind, id, name: attribute(props,'name'), members}));
  }
  function marker(node: XmlElement | undefined) {
    if (!node) return undefined;
    const coordinate = (key: string) => {
      const childNode = child(node,key);
      if (!childNode) return undefined;
      const lexical = elementText(childNode as OoxmlXmlElement).trim();
      if (!/^[+-]?(?:\d+(?:\.\d*)?|\.\d+)(?:[eE][+-]?\d+)?$/u.test(lexical)) return undefined;
      const value = Number(lexical);
      return value >= 0 && value <= 1 ? value : undefined;
    };
    const x = coordinate('x');
    const y = coordinate('y');
    return x !== undefined && y !== undefined ? Object.freeze({x,y}) : undefined;
  }
  function extent(node: XmlElement | undefined, key: string) {
    const raw = attribute(node,key)?.trim();
    if (!raw || !/^[+-]?\d+$/u.test(raw)) return undefined;
    const value = Number(raw);
    return value >= 0 && value <= 27273042316900 ? value : undefined;
  }
  const anchors = (childOoxmlElements(content, ns, undefined) as XmlElement[]).flatMap(anchor => {
    const kind = anchor.name.localName;
    if (kind !== 'relSizeAnchor' && kind !== 'absSizeAnchor') return [];
    const [start, end, shape, extra] = nodes(anchor);
    if (!shape || extra || start?.name.localName !== 'from') return [];
    const from = marker(start);
    const element = object(shape);
    if (!element || !from) return [];
    const to = kind === 'relSizeAnchor' && end?.name.localName === 'to' ? marker(end) : undefined;
    const ext = kind === 'absSizeAnchor' && end?.name.localName === 'ext' ? end : undefined;
    const width = extent(ext, 'cx');
    const height = extent(ext, 'cy');
    if (!to && (width === undefined || height === undefined)) return [];
    return [Object.freeze({kind, from, ...(to ? {to} : {width,height}), element})];
  });
  return Object.freeze({...target, anchors: Object.freeze(anchors)});
}

export function readPptxChartAxes(area: XmlElement | undefined) {
  return Object.freeze(nodes(area).flatMap(axis => {
    const type = axisTypes.get(axis.name.localName);
    const id = valueOf(axis,'axId');
    if (!type || !id) return [];
    const scaling = child(axis,'scaling');
    const title = child(axis, 'title');
    const display = child(axis, 'dispUnits');
    const unitLabel = child(display, 'dispUnitsLbl');
    return [Object.freeze(compact({ type, id,
      ...(display ? { displayUnits: Object.freeze(compact({
        builtIn: valueOf(display, 'builtInUnit'), custom: finite(valueOf(display, 'custUnit')),
        label: unitLabel && readChartTitle(unitLabel as OoxmlXmlElement | undefined),
      })) } : {}),
      tickLabelSkip: finite(valueOf(axis, 'tickLblSkip')), tickMarkSkip: finite(valueOf(axis, 'tickMarkSkip')),
      ...(title ? { title:readChartTitle(title as OoxmlXmlElement | undefined), titleEditable:editableChartText(title as OoxmlXmlElement | undefined) } : {}),
      crossAxisId: valueOf(axis,'crossAx'),
      position: positions.get(valueOf(axis,'axPos') ?? ''), hidden: truth(valueOf(axis,'delete')),
      reversed: valueOf(scaling,'orientation') === 'maxMin', minimum: finite(valueOf(scaling,'min')),
      maximum: finite(valueOf(scaling,'max')), logBase: finite(valueOf(scaling,'logBase')),
      majorUnit: finite(valueOf(axis,'majorUnit')), minorUnit: finite(valueOf(axis,'minorUnit')),
    }))];
  }));
}

function readStylePart(entries: Entries, model: PackageModel, relation: Relationship | undefined, localName: string) {
  const linked = linkedPart(entries,relation);
  if (!linked) return undefined;
  const expectedContentType = 'application/vnd.ms-office.' + (localName === 'chartStyle' ? 'chartstyle' : 'chartcolorstyle') + '+xml';
  if (ooxmlContentTypeForPart(model.contentTypes, linked.partPath) !== expectedContentType) return undefined;
  const element = linkedXmlRoot(entries, linked.partPath);
  if (!element || element.name.namespaceUri !== chartStyleNamespace || element.name.localName !== localName) return undefined;
  return { linked, element };
}

export function readPptxChartStyleParts(entries: Entries, model: PackageModel, part: string) {
  const relations = pptxRelationshipsFor(model,part) as readonly Relationship[];
  const read = (kind: string, localName: string) => readStylePart(entries,model,
    relations.find(relation => relation.type === chartStyleRelationship + kind), localName);
  const style = read('chartStyle','chartStyle');
  const palette = read('chartColorStyle','colorStyle');
  const drawing = new Set<string>([OOXML_NAMESPACE.drawingml, OOXML_NAMESPACE.strictDrawingml]);
  const color = new Set(['srgbClr','scrgbClr','hslClr','sysClr','schemeClr','prstClr']);
  const roleRefs=(role:XmlElement)=>Object.freeze(nodes(role).flatMap(ref=>{
    if (!['lnRef','fillRef','effectRef','fontRef'].includes(ref.name.localName)) return [];
    const paint=(childOoxmlElements(ref,undefined,undefined) as XmlElement[]).find(el=>
      drawing.has(el.name.namespaceUri) && color.has(el.name.localName));
    return [Object.freeze({ref:ref.name.localName,index:attribute(ref,'idx'),
      ...(paint ? {kind:paint.name.localName,value:attribute(paint,'val')} : {})})];
  }));
  return Object.freeze({
    ...(style ? { stylePart: Object.freeze({ ...style.linked, id: attribute(style.element,'id'),
      elementStyles: Object.freeze(nodes(style.element).map(child => child.name.localName)),
      roles:Object.freeze(nodes(style.element).map(child=>Object.freeze({role:child.name.localName,refs:roleRefs(child)}))),
    }) } : {}),
    ...(palette ? { colorStyle: Object.freeze({ ...palette.linked, id: attribute(palette.element,'id'),
      method: attribute(palette.element,'meth'), colors: Object.freeze((childOoxmlElements(palette.element, undefined, undefined) as XmlElement[])
        .filter(node => drawing.has(node.name.namespaceUri) && color.has(node.name.localName))
        .map(node => Object.freeze({ kind: node.name.localName, value: attribute(node,'val'), lastColor: attribute(node,'lastClr') }))),
    }) } : {}),
  });
}

export function readPptxChartExtension(root: XmlElement) {
  const chart = child(root,'chart');
  const area = child(chart,'plotArea');
  const region = child(area,'plotAreaRegion');
  const chartData = child(root,'chartData');
  const data = new Map(nodes(chartData,'data').map(dataset => [attribute(dataset,'id'), dataset]));
  const series = nodes(region,'series').map((seriesNode, index) => {
    const layoutId = attribute(seriesNode,'layoutId') ?? '';
    const dataId = valueOf(seriesNode,'dataId');
    const dataset = data.get(dataId);
    const dimensions = (localName: string, kind: string) => nodes(dataset,localName).find(node => attribute(node,'type') === kind);
    const pointValues = (dimension: XmlElement | undefined) => nodes(child(dimension,'lvl'),'pt')
      .sort((a,b) => Number(attribute(a,'idx')) - Number(attribute(b,'idx'))).map(point => String(elementText(point as OoxmlXmlElement)));
    const category = dimensions('strDim','cat');
    const values = dimensions('numDim','val');
    const name = walkText(child(seriesNode,'tx'));
    return Object.freeze({ index, order: index, layoutId, kind: chartExLayouts.get(layoutId) ?? 'unknown', dataId,
      hidden: truth(attribute(seriesNode,'hidden')), name, categories: Object.freeze(pointValues(category)),
      values: Object.freeze(pointValues(values).map(finite).filter((value): value is number => value !== undefined)),
    });
  });
  const extensionTypes = Object.freeze([...new Set(series.map(item => item.kind))]);
  return Object.freeze({ title: walkText(child(chart,'title')), extensionTypes,
    chartType: extensionTypes.length === 1 ? extensionTypes[0] : 'extended', format: 'chartex', series: Object.freeze(series),
  });
}

export function linkedPptxChartExtension(entries: Entries, pkg: PackageModel, relation: Relationship | undefined) {
  if (relation?.type !== chartExtensionRelationship) return undefined;
  const target = linkedPart(entries, relation);
  if (!target || ooxmlContentTypeForPart(pkg.contentTypes, target.partPath) !== 'application/vnd.ms-office.chartex+xml') return undefined;
  const root = linkedXmlRoot(entries, target.partPath);
  if (root?.name.namespaceUri !== chartExtensionNamespace || root.name.localName !== 'chartSpace') return undefined;
  return Object.freeze({ ...target, ...readPptxChartExtension(root) });
}

const chartNamespaces = new Set([...SUPPORTED_PPTX_NAMESPACES, chartExtensionNamespace]);

export function readPptxSlideChartExtensions(entries: Entries, relationships: readonly Relationship[], slide: XmlElement, pkg: PackageModel) {
  if (!relationships.some(relation => relation.type === chartExtensionRelationship)) return Object.freeze([]);
  // Inspect the effective ChartEx choice independently of the rendered fallback.
  // An unused relationship, even to a valid chart part, is not a slide object.
  let selected: XmlElement | undefined;
  try {
    const document = processMarkupCompatibility({ kind: 'document', children: [slide as OoxmlXmlNode] }, chartNamespaces);
    selected = childOoxmlElements(document, slide.name.namespaceUri, 'sld')[0];
  } catch {
    // The optional choice can itself require unsupported markup.
    return Object.freeze([]);
  }
  const strict = slide.name.namespaceUri === OOXML_NAMESPACE.strictPresentationml;
  const drawing = strict ? OOXML_NAMESPACE.strictDrawingml : OOXML_NAMESPACE.drawingml;
  const rel = strict ? OOXML_NAMESPACE.strictRelationshipAttributes : OOXML_NAMESPACE.relationshipAttributes;
  const hosts = new Map(relationships.map(item => [item.id,item]));
  const frames: XmlElement[] = [];
  function collect(tree: XmlElement | undefined) {
    for (const shape of nodes(tree)) {
      if (shape.name.localName === 'grpSp') collect(shape);
      else if (shape.name.localName === 'graphicFrame') frames.push(shape);
    }
  }
  collect(child(child(selected,'cSld'),'spTree'));
  return Object.freeze(frames.flatMap(frame => {
    const shapeId = attribute(child(child(frame,'nvGraphicFramePr'),'cNvPr'),'id');
    const graphic = childOoxmlElements(frame, drawing, 'graphic')[0];
    const data = child(graphic,'graphicData');
    if (!shapeId || !data || attribute(data,'uri') !== chartExtensionNamespace) return [];
    const reference = childOoxmlElements(data, chartExtensionNamespace, 'chart')[0];
    const id = reference && getOoxmlAttribute(reference, rel, 'id');
    const linked = id && linkedPptxChartExtension(entries, pkg, hosts.get(id));
    return linked ? [Object.freeze({ shapeId, ...linked })] : [];
  }));
}

function linkedXmlRoot(entries: Entries, part: string): XmlElement | undefined {
  try {
    const document = parseOoxmlXml(readArchiveText(entries, part), part);
    return (childOoxmlElements(document, undefined, undefined) as XmlElement[])[0];
  } catch { return undefined }
}

function walkText(element: XmlElement | undefined) {
  if (!element) return '';
  const candidates: string[] = [];
  function visit(node: XmlElement) {
    if (node.name.localName === 't' || node.name.localName === 'v') candidates.push(elementText(node as OoxmlXmlElement));
    else (childOoxmlElements(node, undefined, undefined) as XmlElement[]).forEach(visit);
  }
  visit(element);
  return candidates.join(' ').trim();
}
