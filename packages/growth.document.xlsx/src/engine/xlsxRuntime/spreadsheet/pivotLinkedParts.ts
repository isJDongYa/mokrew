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
import { omitUndefined, optionalField } from '@mokrew/contracts/field-values';
import { timelineDate as date } from './timelineDate.js';
import { inspectXlsxPartTree } from '../opc/partTrees.js';
import { OOXML_NAMESPACE } from '@mokrew/document/opc/ooxml/namespaces';
import type { parseOoxmlPackageModel } from '@mokrew/document/opc/ooxml/packageModel';
import { childOoxmlElements, findOoxmlElements, firstOoxmlElement, getOoxmlAttribute } from '@mokrew/document/opc/ooxml/xmlAst';
import { XLSX_WORKSHEET_EXTENSION_X14_NAMESPACE as x14, XLSX_WORKSHEET_EXTENSION_X15_NAMESPACE as x15 } from './worksheetExtension.js';

const chartTypes = new Set<string>([OOXML_NAMESPACE.chart, OOXML_NAMESPACE.strictChart]);
const chart2013 = 'http://schemas.microsoft.com/office/drawing/2012/chart';
const slicerCacheRelation = 'http://schemas.microsoft.com/office/2007/relationships/slicerCache';
const slicerRelation = 'http://schemas.microsoft.com/office/2007/relationships/slicer';
const timelineCacheRelation = 'http://schemas.microsoft.com/office/2010/relationships/TimelineCache';
const timelineRelation = 'http://schemas.microsoft.com/office/2010/relationships/Timeline';
export const slicerDrawingNamespace = 'http://schemas.microsoft.com/office/drawing/2010/slicer';
export const timelineDrawingNamespace = 'http://schemas.microsoft.com/office/drawing/2012/timeslicer';

type PartMap = ReadonlyMap<string, Uint8Array>;
type PackageModel = ReturnType<typeof parseOoxmlPackageModel>;
type Inspect = { profile: { spreadsheetml: string; documentRelationships: string; relationshipAttributes: string };
  parts: { workbook: string; sheets: readonly { partPath: string }[] } };
type Element = import('@mokrew/document/opc/ooxml/index').OoxmlXmlElement;
type Reference = { sheetId: number; name: string };
type Range = { start: string; end: string };
type View = { sheetPart: string; partPath: string; name: string; cache: string; caption?: string; style?: string };
const slicerUi='urn:mokrew:xlsx:slicer:1';
type SlicerView = View & { level?:number; lockedPosition?:boolean; buttonWidth?:number;hideEmpty?:boolean;descending?:boolean;columnCount: number; startItem: number; rowHeight?: number; showCaption: boolean };
type TimelineView = View & { relationshipId?:string;level?: number; selectionLevel?: number; scrollPosition?: string; showHeader: boolean;
  showSelectionLabel: boolean; showTimeLevel: boolean; showHorizontalScrollbar: boolean };
export type XlsxPivotChartLink = { source: string; formatId?: number; book?: string; sheet?: string; name: string;
  chartPart: string; sheetPart: string; worksheetPivot: boolean; externalPath?: boolean };
export type XlsxSlicerLink = { tableId?:number; tableColumn?:number; missingMode?:string; partPath: string; name: string; field: string; extensionCacheId?: number;
  kind: 'tabular' | 'olap' | 'table' | 'unknown'; references: Reference[]; views: SlicerView[];
  olap?: ReturnType<typeof readOlapSlicer>;
  declaration?:{namespace:string;relationshipId?:string};
  tableOptions?:{sortOrder:string;customListSort:boolean;crossFilter:string};
  hiddenLevels?:{uniqueName?:string;count?:number}[];
  workbookReports?:{name?:string;ignoredTabId?:number}[];
  items: { index: number; selected: boolean; noData: boolean }[] };
export type XlsxTimelineLink = { minimalRefreshVersion?:number;lastRefreshVersion?:number;relationshipId?:string;partPath: string; name: string; field: string; extensionCacheId?: number;
  references: Reference[]; views: TimelineView[]; selection?: Range; bounds?: Range; filter?: string; singleRange: boolean };

type Relationship = { id: string; type: string; targetMode: string; resolvedTarget?: string };
type References = Map<string, readonly Relationship[]>;

function attr(element: Element | undefined, name: string): string | undefined {
  return getOoxmlAttribute(element, '', name);
}
function uint(value: string | undefined): number | undefined {
  if (value === undefined || !/^\+?\d+$/u.test(value)) return;
  const result = Number(value);
  if (result <= 0xffffffff) return result;
  return undefined;
}
function bool(value: string | undefined, fallback = false): boolean {
  return value === undefined ? fallback : value === 'true' || value === '1';
}
function children(element: Element | undefined, namespace: string, name?: string): Element[] {
  return element ? childOoxmlElements(element, namespace, name) : [];
}
function child(element: Element | undefined, namespace: string, name: string): Element | undefined {
  return element ? firstOoxmlElement(element, namespace, name) : undefined;
}
function text(element?: Element): string | undefined {
  return element?.children.filter(node => node.kind === 'text' || node.kind === 'cdata').map(node => node.value).join('');
}
function root(entries: PartMap, path: string): Element | undefined {
  if (!entries.has(path)) return;
  try {
    return inspectXlsxPartTree(entries, path).children.find((node) => node.kind === 'element');
  } catch { return undefined }
}
function target(relations: References, part: string, id: string | undefined, kind: string): string | undefined {
  return relations.get(part)?.find(item => item.id === id && item.type === kind && item.targetMode === 'Internal')?.resolvedTarget;
}
function extChildren(source: Element | undefined, spreadsheet: string, namespace: string, local: string): Element[] {
  const list=child(source,spreadsheet,'extLst');
  const parts=children(list,spreadsheet,'ext');
  if(spreadsheet===x14)parts.push(...children(list,OOXML_NAMESPACE.spreadsheetml,'ext'),
    ...children(list,OOXML_NAMESPACE.strictSpreadsheetml,'ext'));
  return parts.flatMap(element=>children(element,namespace,local));
}
function reports(root: Element, namespace: string): Reference[] {
  return children(child(root, namespace, 'pivotTables'), namespace, 'pivotTable').flatMap(item => {
    const sheetId = uint(attr(item, 'tabId'));
    const name = attr(item, 'name');
    return name && sheetId !== undefined ? [{ sheetId, name }] : [];
  });
}
// MS-XLSX §§2.6.74–82. A level can be cached in sparse pages. Keep the
// original offsets, ancestor chains and selections even for uncached members.
function readOlapSlicer(olap:Element) {
  const member=(item:Element)=>({name:attr(item,'n'),parents:children(item,x14,'p').map(p=>attr(p,'n'))});
  const levels=children(child(olap,x14,'levels'),x14,'level').map(level=>({
    uniqueName:attr(level,'uniqueName'), caption:attr(level,'sourceCaption'), count:uint(attr(level,'count')),
    sortOrder:attr(level,'sortOrder')??'natural', crossFilter:attr(level,'crossFilter')??'showItemsWithDataAtTop',
    ranges:children(child(level,x14,'ranges'),x14,'range').map(range=>({
      startItem:uint(attr(range,'startItem')),
      items:children(range,x14,'i').map(item=>({...member(item),caption:attr(item,'c'),noData:bool(attr(item,'nd'))})),
    })),
  }));
  return {levels,selections:children(child(olap,x14,'selections'),x14,'selection').map(member)};
}
function referenceKey(value: string) { return value.toLocaleLowerCase('und'); }

function chartSource(raw: string) {
  const unquote = (value: string) => value.startsWith("'") && value.endsWith("'") ? value.slice(1, -1).replace(/''/gu, "'") : value;
  const split = raw.lastIndexOf('!');
  const position = split < 0 ? '' : unquote(raw.slice(0, split).trim());
  const table = unquote((split < 0 ? raw : raw.slice(split + 1)).trim());
  const bookEnd = position.indexOf(']');
  const bookStart = position.lastIndexOf('[', bookEnd);
  return omitUndefined({
    name: table, sheet: (bookEnd >= 0 ? position.slice(bookEnd + 1) : position) || undefined,
    book: bookStart >= 0 && bookEnd > bookStart ? position.slice(bookStart + 1, bookEnd) : undefined,
    externalPath: bookStart > 0,
  });
}
function readChart(entries: PartMap, sheetPart: string, chartPart: string): XlsxPivotChartLink | undefined {
  const document = root(entries, chartPart);
  if (!document || !chartTypes.has(document.name.namespaceUri) || document.name.localName !== 'chartSpace') return;
  const namespace = document.name.namespaceUri;
  let source = child(document, namespace, 'pivotSource');
  const worksheetPivot = Boolean(source);
  source ??= extChildren(document, namespace, chart2013, 'pivotSource')[0];
  const name = text(child(source, namespace, 'name'))?.trim();
  if (!name) return;
  return {
    ...chartSource(name), source: name, ...optionalField('formatId', uint(attr(child(source, namespace, 'fmtId'), 'val'))),
    chartPart, sheetPart, worksheetPivot,
  };
}
function range(element: Element | undefined): Range | undefined {
  const start = date(attr(element, 'startDate'));
  const end = date(attr(element, 'endDate'));
  return start && end ? { start, end } : undefined;
}

export function readXlsxPivotCacheExtensions(root: Element, spreadsheet: string) {
  const timeline = extChildren(root, spreadsheet, x15, 'timelinePivotCacheDefinition')[0];
  return { timelineData: bool(attr(timeline, 'timelineData')) };
}

export function xlsxTimelineCacheDeclarations(workbook: Element, spreadsheet: string): Element[] {
  return extChildren(workbook, spreadsheet, x15, 'timelineCachePivotCaches')
    .flatMap(group => children(group, spreadsheet, 'pivotCache'));
}

export function parseXlsxPivotLinkedParts(entries: PartMap, inspect: Inspect, model: PackageModel, workbook: Element) {
  const relations: References = new Map(model.relationshipSets.map(({ sourcePart, relationships }: {
    sourcePart: string; relationships: readonly Relationship[];
  }) => [sourcePart, relationships]));
  const { spreadsheetml, relationshipAttributes, documentRelationships } = inspect.profile;
  const workbookPath = inspect.parts.workbook;
  const lookup = (element: Element) => getOoxmlAttribute(element, relationshipAttributes, 'id');
  const declarations = (element: Element | undefined, namespace: string, parent: string, name: string) =>
    extChildren(element, spreadsheetml, namespace, parent).flatMap(group => children(group, namespace, name));
  const charts: XlsxPivotChartLink[] = [];
  const slicerViews: SlicerView[] = [];
  const savedWidths=new Map<string,number>();
  const names=child(workbook,spreadsheetml,'definedNames');
  for(const entry of names?children(names,spreadsheetml,'definedName'):[]){
    const key=attr(entry,'name');
    const width=uint(/^MokrewSlicerWidth=(\d{1,8})$/u.exec(attr(entry,'comment')??'')?.[1]);
    if(width&&width<=36000000&&key&&/^MokrewFilter[1-9]\d*$/u.test(key)&&bool(attr(entry,'hidden'),false)
      &&attr(entry,'localSheetId')===undefined&&entry.children.length===1&&text(entry)==='#N/A')
      savedWidths.set(key,width);
  }
  const timelineViews: TimelineView[] = [];
  const chartType = documentRelationships + '/chart';
  const drawingType = documentRelationships + '/drawing';
  function views(sheetPart: string, element: Element, namespace: string, container: string, entry: string, kind: string) {
    const partPath = target(relations, sheetPart, lookup(element), kind);
    if (!partPath) return [];
    const part = root(entries, partPath);
    if (part?.name.localName !== container || part.name.namespaceUri !== namespace) return [];
    return children(part, namespace, entry).flatMap(element => {
      const name = attr(element, 'name'), cache = attr(element, 'cache');
      return name && cache ? [{ element, view: { sheetPart, partPath, name, cache,
        ...optionalField('caption', attr(element, 'caption')), ...optionalField('style', attr(element, 'style')) } }] : [];
    });
  }
  for (const { partPath: sheetPart } of inspect.parts.sheets) {
    const sheetRels = relations.get(sheetPart) ?? [];
    if (!sheetRels.some(item => item.type === drawingType || item.type === slicerRelation || item.type === timelineRelation)) continue;
    const sheet = root(entries, sheetPart);
    const drawingRef = child(sheet, spreadsheetml, 'drawing');
    const drawingPart = drawingRef && target(relations, sheetPart, lookup(drawingRef), drawingType);
    const drawing = drawingPart && root(entries, drawingPart);
    if (drawing && drawing.name.localName === 'wsDr') {
      const chartParts = new Set([...chartTypes].flatMap(namespace => findOoxmlElements(drawing, namespace, 'chart')
        .flatMap((chart: Element) => target(relations, drawingPart, lookup(chart), chartType) ?? [])));
      for (const chartPart of chartParts) {
        const chart = readChart(entries, sheetPart, chartPart);
        if (chart) charts.push(chart);
      }
    }
    const tableViews=extChildren(sheet,spreadsheetml,x15,'slicerList').flatMap(el=>children(el,x14,'slicer'));
    for (const item of [...declarations(sheet, x14, 'slicerList', 'slicer'),...tableViews]) {
      for (const { element, view } of views(sheetPart, item, x14, 'slicers', 'slicer', slicerRelation)) slicerViews.push({
        ...view, columnCount: Math.max(1, uint(attr(element, 'columnCount')) ?? 1), startItem: uint(attr(element, 'startItem')) ?? 0,
        ...optionalField('buttonWidth', uint(getOoxmlAttribute(element,slicerUi,'buttonWidth'))??
          (view.name===view.cache.replace('Filter','Slicer')?savedWidths.get(view.cache):undefined)),
        hideEmpty:getOoxmlAttribute(element,slicerUi,'hideEmpty')==='1',
        descending:getOoxmlAttribute(element,slicerUi,'descending')==='1',
        ...optionalField('rowHeight', uint(attr(element, 'rowHeight'))), showCaption: bool(attr(element, 'showCaption'), true),
        lockedPosition:bool(attr(element,'lockedPosition')),
        ...optionalField('level', uint(attr(element,'level'))),
      });
    }
    for (const item of declarations(sheet, x15, 'timelineRefs', 'timelineRef')) {
      for (const { element, view } of views(sheetPart, item, x15, 'timelines', 'timeline', timelineRelation)) timelineViews.push({
        ...view, ...optionalField('relationshipId', lookup(item)), ...optionalField('level', uint(attr(element, 'level'))), ...optionalField('selectionLevel', uint(attr(element, 'selectionLevel'))),
        ...optionalField('scrollPosition', date(attr(element, 'scrollPosition'))), showHeader: bool(attr(element, 'showHeader'), true),
        showSelectionLabel: bool(attr(element, 'showSelectionLabel'), true), showTimeLevel: bool(attr(element, 'showTimeLevel'), true),
        showHorizontalScrollbar: bool(attr(element, 'showHorizontalScrollbar'), true),
      });
    }
  }
  const tableCaches=extChildren(workbook,spreadsheetml,x15,'slicerCaches').flatMap(el=>children(el,x14,'slicerCache'));
  const slicers: XlsxSlicerLink[] = [...declarations(workbook, x14, 'slicerCaches', 'slicerCache'),...tableCaches].flatMap(item => {
    const partPath = target(relations, workbookPath, lookup(item), slicerCacheRelation);
    const part = partPath && root(entries, partPath);
    if (!part || part.name.namespaceUri !== x14 || part.name.localName !== 'slicerCacheDefinition') return [];
    const name = attr(part, 'name'), field = attr(part, 'sourceName');
    const data = child(part, x14, 'data');
    const tabular = child(data, x14, 'tabular');
    const olap = child(data, x14, 'olap');
    const table = extChildren(part, x14, x15, 'tableSlicerCache')[0];
    if (!partPath || !name || !field) return [];
    const hide=extChildren(part,x14,x15,'slicerCacheHideItemsWithNoData')[0];
    const hiddenLevels=children(hide,x15,'slicerCacheOlapLevelName').map(level=>omitUndefined({
      uniqueName:attr(level,'uniqueName'),count:uint(attr(level,'count')),
    }));
    const consumers=extChildren(part,x14,x15,'slicerCachePivotTables')[0];
    const workbookReports=children(consumers,x14,'pivotTable').map(report=>omitUndefined({
      name:attr(report,'name'),ignoredTabId:uint(attr(report,'tabId')),
    }));
    const olapData=olap?readOlapSlicer(olap):undefined;
    const tableOptions=table?{
      sortOrder:attr(table,'sortOrder')??'ascending',customListSort:bool(attr(table,'customListSort'),true),
      crossFilter:attr(table,'crossFilter')??'showItemsWithDataAtTop',
    }:undefined;
    const items = children(child(tabular, x14, 'items'), x14, 'i').flatMap(entry => {
      const index = uint(attr(entry, 'x'));
      return index === undefined ? [] : [{ index, selected: bool(attr(entry, 's')), noData: bool(attr(entry, 'nd')) }];
    });
    return [{ partPath,name,field,...(table?omitUndefined({tableId:uint(attr(table,'tableId')),tableColumn:uint(attr(table,'column'))}):{}),
      ...(tableCaches.includes(item)?{declaration:{namespace:x15,...optionalField('relationshipId', lookup(item))}}:{}),
      ...(hide?{hiddenLevels}:{}),...(consumers?{workbookReports}:{}),...(tableOptions?{tableOptions}:{}),
      // Keep the declared display override separate from the schema default.
      // External omits crossFilter on table slicers and retains the sorted row order.
      ...optionalField('missingMode', attr(table??tabular,'crossFilter')),...optionalField('extensionCacheId', uint(attr(tabular ?? olap, 'pivotCacheId'))),
      ...(olapData?{olap:olapData}:{}),
      references: reports(part, x14), kind: tabular ? 'tabular' : olap ? 'olap' : table ? 'table' : 'unknown', items,
      views: slicerViews.filter(view => referenceKey(view.cache) === referenceKey(name)).map(view=>({
        ...view,...(olap?{level:view.level??0}:{}),...optionalField('descending', attr(table??tabular,'sortOrder')?attr(table??tabular,'sortOrder')==='descending':view.descending),
        ...optionalField('hideEmpty', (olapData?hiddenLevels.some(level=>level.uniqueName===olapData.levels[view.level??0]?.uniqueName):!!hide)||view.hideEmpty),
      })) }];
  });
  const timelines: XlsxTimelineLink[] = declarations(workbook, x15, 'timelineCacheRefs', 'timelineCacheRef').flatMap(item => {
    const partPath = target(relations, workbookPath, lookup(item), timelineCacheRelation);
    const part = partPath && root(entries, partPath);
    if (!part || part.name.namespaceUri !== x15 || part.name.localName !== 'timelineCacheDefinition') return [];
    const name = attr(part, 'name'), field = attr(part, 'sourceName');
    const state = child(part, x15, 'state');
    if (!partPath || !name || !field || !state) return [];
    return [{ partPath, name, field, ...optionalField('relationshipId', lookup(item)),...optionalField('extensionCacheId', uint(attr(state, 'pivotCacheId'))),
      ...optionalField('minimalRefreshVersion', uint(attr(state,'minimalRefreshVersion'))),...optionalField('lastRefreshVersion', uint(attr(state,'lastRefreshVersion'))),
      references: reports(part, x15), views: timelineViews.filter(view => referenceKey(view.cache) === referenceKey(name)),
      ...optionalField('selection', range(child(state, x15, 'selection'))), ...optionalField('bounds', range(child(state, x15, 'bounds'))),
      ...optionalField('filter', attr(state, 'filterType')), singleRange: bool(attr(state, 'singleRangeFilterState'), true) }];
  });
  return { charts, slicers, timelines };
}
