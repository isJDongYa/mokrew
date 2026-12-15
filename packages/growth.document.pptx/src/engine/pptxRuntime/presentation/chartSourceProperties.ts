import { readArchiveText } from '@mokrew/document/opc/opc/package';
import { OOXML_NAMESPACE } from '@mokrew/document/opc/ooxml/namespaces';
import { ooxmlContentTypeForPart } from '@mokrew/document/opc/ooxml/packageModel';
import { childOoxmlElements, getOoxmlAttribute, parseOoxmlXml } from '@mokrew/document/opc/ooxml/xmlAst';
import { elementText } from './editorXmlSupport.js';
import { pptxRelationshipsFor } from './package.js';

type Entries = Map<string, Uint8Array>;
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
const compact = (data: Record<string, unknown>) => Object.fromEntries(Object.entries(data).filter(([,value]) => value !== undefined));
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
  const values = branches.filter(Boolean).flatMap(branch => walk(branch!)).flatMap(({ element, path }) => {
    const bounds = relativeTypes.get(element.name.localName);
    const source = attribute(element, 'val');
    if (!bounds || source === undefined) return [];
    const decimal = source.trim();
    const suffix = decimal.endsWith('%');
    const parsed = /^(?:[+-]?\d+|[+-]?\d+(?:\.\d+)?%)$/u.test(decimal) ? Number(suffix ? decimal.slice(0,-1) : decimal) : undefined;
    return [Object.freeze({ path: path.join('/'), source,
      ...(parsed !== undefined && parsed >= bounds[0]! && parsed <= bounds[1]! ? { percentage: parsed } : {}) })];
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

export function readPptxChartAxes(area: XmlElement | undefined) {
  return Object.freeze(nodes(area).flatMap(axis => {
    const type = axisTypes.get(axis.name.localName);
    const id = valueOf(axis,'axId');
    if (!type || !id) return [];
    const scaling = child(axis,'scaling');
    return [Object.freeze(compact({ type, id, crossAxisId: valueOf(axis,'crossAx'),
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
  return Object.freeze({
    ...(style ? { stylePart: Object.freeze({ ...style.linked, id: attribute(style.element,'id'),
      elementStyles: Object.freeze(nodes(style.element).map(child => child.name.localName)),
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
      .sort((a,b) => Number(attribute(a,'idx')) - Number(attribute(b,'idx'))).map(point => String(elementText(point)));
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

export function readPptxSlideChartExtensions(entries: Entries, relationships: readonly Relationship[]) {
  return Object.freeze(relationships.flatMap(relation => {
    if (relation.type !== chartExtensionRelationship) return [];
    const target = linkedPart(entries, relation);
    if (!target) return [];
    const root = linkedXmlRoot(entries, target.partPath);
    if (root?.name.namespaceUri !== chartExtensionNamespace || root.name.localName !== 'chartSpace') return [];
    return [Object.freeze({ ...target, ...readPptxChartExtension(root) })];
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
    if (node.name.localName === 't' || node.name.localName === 'v') candidates.push(elementText(node));
    else (childOoxmlElements(node, undefined, undefined) as XmlElement[]).forEach(visit);
  }
  visit(element);
  return candidates.join(' ').trim();
}
