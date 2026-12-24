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
import { itemAt, isList } from '@mokrew/contracts/field-values';
import type { SlideEditContext } from '../presentation/editorXmlSupport.js';
import type { PresentationEdit } from '../presentationTypes.js';
import type { OoxmlArchiveEntries, OoxmlXmlAttribute, OoxmlXmlElement } from '@mokrew/document/opc/ooxml/index';
import 'node:path';
import { readArchiveText, writeArchiveText } from '@mokrew/document/opc/opc/package';
import '@mokrew/document/opc/ooxml/namespaces';
import '@mokrew/document/opc/ooxml/contentTypes';
import '@mokrew/document/opc/ooxml/packageModel';
import { updateOoxmlRelationships } from '@mokrew/document/opc/ooxml/relationships';
import {
  ooxmlElement,
  ooxmlName,
  parseOoxmlXml,
  serializeOoxmlXml,
  setOoxmlAttribute,
} from '@mokrew/document/opc/ooxml/xmlAst';
import { pptxRelationshipsFor } from './package.js';
import { clonePptxOwnedChartPart, isolatePptxChartWorkbook } from './ownedChartParts.js';
import { chartWorkbook, writeChartWorkbook } from '@mokrew/document/drawing/chart-workbook';
import { sheetColumn, sheetRange } from '@mokrew/document/sheet-layout';
import './shapeGrouping.js';
import './tableCreation.js';
import './shapeArrangement.js';
import './transitionValidation.js';
import { CATEGORY_VALUE_CHARTS } from './editorConstants.js';
import {
  slideEditContext, requiredShape, allShapeNodes, setElementText, allocateRelationshipId,
  relativeTarget, root, elementChildren, elementChildrenInNamespace, firstChildInNamespace, firstChild,
  allDescendants, descendants, firstDescendant, attribute, elementText, string, nonnegativeInteger,
  finite,
} from './editorXmlSupport.js';
import { pptxChartSeriesNodes } from './chartSeriesFilter.js';

export function applyPptxChartDataEdit(entries: Map<string, Uint8Array>, command: PresentationEdit, publications: Map<NonNullable<PresentationEdit['sharedBinding']>['publication'], Map<string,Set<string>>>, copied: boolean) {
  const context = slideEditContext(entries, command.slideId);
  const frame = requiredShape(context.slideRoot, command.shapeId);
  if (frame.name.localName !== 'graphicFrame') throw new TypeError(`PPTX shape is not a chart: ${command.shapeId}`);
  const profile = context.inspection.profile;
  const graphic = firstChildInNamespace(frame, 'graphic', profile.drawingml);
  const graphicData = firstChildInNamespace(graphic, 'graphicData', profile.drawingml);
  const chartReference = firstChildInNamespace(graphicData, 'chart', profile.chart);
  const reference = chartReference?.attributes.find(({ name }) =>
    name.localName === 'id' && name.namespaceUri === profile.relationshipAttributes);
  const relationshipId = reference?.value;
  const relationship = context.slide.relationships.find(({ id }: { id: string }) => id === relationshipId);
  if (!chartReference || !reference || !relationship || relationship.type !== profile.documentRelationships + '/chart'
    || relationship.targetMode !== 'Internal' || !entries.has(relationship.resolvedTarget)) {
    throw new TypeError(`PPTX graphic frame is not a chart: ${command.shapeId}`);
  }
  const originalMarkup = readArchiveText(entries, relationship.resolvedTarget);
  const document = parseOoxmlXml(originalMarkup, relationship.resolvedTarget);
  const chartSpace = root(document);
  if (command.literalEdits) {
    const ns = chartSpace.name.namespaceUri;
    const area = firstDescendant(chartSpace,'plotArea');
    const plot = elementChildren(area).filter(({name})=>/Chart$/u.test(name.localName))[command.plotIndex ?? 0];
    if (!plot || plot.name.namespaceUri!==ns) throw new Error('PPTX literal plot target changed');
    const series = pptxChartSeriesNodes(plot);
    for (const edit of command.literalEdits) {
      const target = series.find((node,i: number)=>Number(attribute(firstChildInNamespace(node,'idx',ns),'val') ?? i)===edit.index);
      const literal = target && firstChildInNamespace(firstChildInNamespace(target,'val',ns),'numLit',ns);
      if (!literal) throw new Error('PPTX literal series has no native values');
      const points = new Map(elementChildrenInNamespace(literal,'pt',ns).map(node=>[Number(attribute(node,'idx')),node]));
      for (const change of edit.points) {
        const pt = points.get(change.index);
        const value = pt && firstChildInNamespace(pt,'v',ns);
        if (!value || Number(elementText(value))!==change.before) throw new Error('PPTX literal chart point changed');
        setElementText(value,String(change.value));
      }
    }
    writeArchiveText(entries,relationship.resolvedTarget,serializeOoxmlXml(document));
    return;
  }
  const workbook = chartWorkbook(chartSpace, pptxRelationshipsFor(context.inspection.packageModel, relationship.resolvedTarget));
  const workbookBytes = workbook?.partPath ? entries.get(workbook.partPath) : undefined;
  if (workbook && (workbook.kind !== 'embedded' || !/\.xlsx$/iu.test(workbook.partPath) || !workbookBytes)) {
    throw new Error('PPTX chart requires an editable workbook inside the presentation');
  }
  if (command.appendedRows) {
    if (!workbook || !workbookBytes || !copied && workbook.partPath!==command.workbookPart) throw new Error('Embedded chart address changed');
    entries.set(workbook.partPath,writeChartWorkbook(workbookBytes,command.appendedRows,{appendRows:true,hostFormat:'pptx'}));
    return;
  }
  const shared = command.sharedBinding;
  if (shared) {
    if (!workbook || !workbookBytes || (!copied && (shared.chartPart !== relationship.resolvedTarget || shared.workbookPart !== workbook.partPath))
        || (copied && (shared.chartPart === relationship.resolvedTarget || shared.workbookPart === workbook.partPath))) {
      throw new Error('The shared chart source changed before publication');
    }
    // A single source patch can survive on any subset of its original owners.
    // Duplicated slides have their own cloned targets and publication context.
    const published = publications.get(shared.publication) ?? new Map<string,Set<string>>();
    publications.set(shared.publication, published);
    let refreshed = published.get(workbook.partPath);
    if (!refreshed) {
      const { changes } = shared.publication;
      if (changes.length) entries.set(workbook.partPath, writeChartWorkbook(workbookBytes, changes, { simpleText: true, hostFormat: 'pptx' }));
      refreshed = new Set<string>();
      published.set(workbook.partPath, refreshed);
    }
    if (shared.workbookOnly || refreshed.has(relationship.resolvedTarget)) return;
    refreshed.add(relationship.resolvedTarget);
  }
  const chart = firstDescendant(chartSpace, 'chart');
  const plotArea = firstDescendant(chart, 'plotArea');
  const chartNode = elementChildren(plotArea).find(({ name }) => /Chart$/u.test(name.localName));
  const xy = ['scatterChart', 'bubbleChart'].includes(chartNode?.name.localName ?? '');
  if (!chartNode || !xy && !CATEGORY_VALUE_CHARTS.has(chartNode.name.localName)) {
    throw new TypeError(`PPTX chart family does not use category/value series: ${chartNode?.name.localName ?? 'unknown'}`);
  }
  const existingSeries = pptxChartSeriesNodes(chartNode);
  const series = validateChartSeries(command.series);
  if (series.length !== existingSeries.length) {
    throw new TypeError(`PPTX chart data must address every existing series (${existingSeries.length})`);
  }
  const existingByIndex = new Map(existingSeries.map((node, position) => [
    Number(attribute(firstChild(node, 'idx'), 'val') ?? position), node,
  ]));
  const assignments = new Map<string, WorkbookAssignment>();
  for (const item of series) {
    const seriesNode = existingByIndex.get(item.index);
    if (!seriesNode) throw new Error(`PPTX chart series was not found: ${item.index}`);
    if (item.name !== undefined) {
      if (workbook) assignWorkbookCells(assignments, firstChild(seriesNode, 'tx'), [item.name]);
      setChartSeriesName(seriesNode, item.name, chartSpace);
    }
    const fields = xy ? [['xValues','xVal'], ['values','yVal'], ['bubbleSizes','bubbleSize']] as const
      : [['categories','cat'], ['values','val']] as const;
    for (const [key, node] of fields) if (item[key] !== undefined) {
      if (workbook) assignWorkbookCells(assignments, firstChild(seriesNode, node), item[key]);
      setChartSeriesValues(seriesNode, node, item[key], node === 'cat' ? 'string' : 'number', chartSpace);
    }
  }
  if (command.title !== undefined) {
    const title = string(command.title, 'title');
    if (workbook) assignWorkbookCells(assignments, firstChild(firstChild(chart, 'title'), 'tx'), [title]);
    setChartTitle(chart, title);
  }
  const markup = serializeOoxmlXml(document);
  const cells = command.workbookChanges ?? [...assignments.values()].filter(item => item.changed);
  for (const cell of cells) {
    const mapped = assignments.get(cell.sheet.toLowerCase() + '!' + cell.cell);
    if (!mapped || mapped.value !== cell.value) throw new Error('Chart data no longer matches its worksheet address: ' + cell.cell);
  }
  if (markup === originalMarkup && !cells.length) return;
  if (shared) {
    writeArchiveText(entries, relationship.resolvedTarget, markup);
    return;
  }
  const output = isolateChartDataTarget(context, chartReference, reference, relationship, workbook, cells.length > 0);
  if (cells.length) {
    const bytes = output.workbookPart && entries.get(output.workbookPart);
    if (!output.workbookPart || !bytes) throw new Error('PPTX chart workbook is missing');
    entries.set(output.workbookPart, writeChartWorkbook(bytes, cells, { simpleText: true, hostFormat: 'pptx' }));
  }
  writeArchiveText(entries, output.chartPart, markup);
}

function isolateChartDataTarget(context: SlideEditContext, chartReference: OoxmlXmlElement, reference: OoxmlXmlAttribute, relationship: SlideEditContext['slide']['relationships'][number], workbook: {partPath: string} | undefined, editedWorkbook: boolean) {
  const { entries, inspection, slide, slideRoot, slideDocument } = context;
  const model = inspection.packageModel;
  const chartPart = relationship.resolvedTarget;
  const referenceIsShared = allDescendants(slideRoot).some((node: OoxmlXmlElement) => node !== chartReference
    && node.attributes.some(({ name, value }) => name.namespaceUri === reference.name.namespaceUri && value === relationship.id));
  const chartIsShared = model.relationshipSets.some(({ sourcePart, relationships }) => relationships.some(item =>
    item.targetMode === 'Internal' && item.resolvedTarget === chartPart
    && (sourcePart !== slide.partPath || item.id !== relationship.id)));

  if (!referenceIsShared && !chartIsShared) {
    return {
      chartPart, workbookPart: editedWorkbook && workbook ? isolatePptxChartWorkbook(entries, model, chartPart, workbook.partPath) : workbook?.partPath,
    };
  }

  const owned = clonePptxOwnedChartPart(entries, model, chartPart);
  const id = referenceIsShared ? allocateRelationshipId(slide.relationships) : relationship.id;
  updateOoxmlRelationships(entries, slide.partPath, {
    upsert: [{ id, type: relationship.type, target: relativeTarget(slide.partPath, owned.partPath), targetMode: 'Internal' }],
  });
  if (id !== relationship.id) {
    setOoxmlAttribute(chartReference, reference.name, id);
    writeArchiveText(entries, slide.partPath, serializeOoxmlXml(slideDocument));
  }
  return { chartPart: owned.partPath, workbookPart: workbook?.partPath && owned.workbooks.get(workbook.partPath) };
}

export function isolatedChart(entries: OoxmlArchiveEntries, command: Pick<PresentationEdit, 'slideId' | 'shapeId'>) {
  const context = slideEditContext(entries, command.slideId);
  const frame = requiredShape(context.slideRoot, command.shapeId);
  const relationship = frame.name.localName === 'graphicFrame'
    && context.slide.relationships.find((item) => item.id === attribute(firstDescendant(frame, 'chart'), 'id'));
  if (!relationship || relationship.targetMode !== 'Internal' || !relationship.type.endsWith('/chart')
    || !entries.has(relationship.resolvedTarget)) throw new TypeError(`PPTX shape is not an editable chart: ${command.shapeId}`);
  const part = relationship.resolvedTarget;
  const uses = context.inspection.packageModel.relationshipSets.flatMap(set => set.relationships)
    .filter(item => item.targetMode === 'Internal' && item.type.endsWith('/chart') && item.resolvedTarget === part);
  const adjacent = allShapeNodes(context.slideRoot).filter((node: OoxmlXmlElement) => node.name.localName === 'graphicFrame'
    && attribute(firstDescendant(node, 'chart'), 'id') === relationship.id);
  if (uses.length !== 1 || adjacent.length !== 1) throw new Error('PPTX chart shares its native part with another drawing');
  const document = parseOoxmlXml(readArchiveText(entries, part), part);
  const chartSpace = root(document);
  return { part, document, chartSpace, plotArea: firstChild(firstChild(chartSpace, 'chart'), 'plotArea'), context };
}

type WorkbookAssignment = {sheet:string; cell:string; value:string | number; changed:boolean};

function assignWorkbookCells(assignments: Map<string, WorkbookAssignment>, source: OoxmlXmlElement | undefined, values: readonly (string | number)[]) {
  const reference = firstChild(source, 'strRef') ?? firstChild(source, 'numRef');
  const formula = elementText(firstChild(reference, 'f')).trim();
  if (!reference || !formula) return;
  const range = sheetRange(formula);
  if (!range?.sheet) throw new Error('PPTX chart workbook source must be a local cell range: ' + formula);
  const rows = range.end.row - range.start.row;
  const columns = range.end.column - range.start.column;
  if ((rows > 0 && columns > 0) || values.length !== rows + columns + 1) {
    throw new Error('PPTX chart values must match the dimensions of the source range: ' + formula);
  }
  const points = new Map(descendants(reference, 'pt').map(point =>
    [Number(attribute(point, 'idx')), elementText(firstChild(point, 'v'))]));
  for (const [index, entry] of values.entries()) {
    const value = reference.name.localName === 'numRef' && entry !== '' ? Number(entry) : entry;
    if (typeof value === 'number' && (!Number.isFinite(value) || String(entry).trim() === '')) {
      throw new Error('PPTX chart source requires a number: ' + formula);
    }
    const cell = sheetColumn(range.start.column + (columns ? index : 0)) + (range.start.row + (rows ? index : 0));
    const key = range.sheet.toLowerCase() + '!' + cell;
    const existing = assignments.get(key);
    if (existing && existing.value !== value) throw new Error('PPTX chart series have conflicting values at ' + cell);
    assignments.set(key, { sheet: range.sheet, cell, value, changed: existing?.changed || points.get(index) !== String(value) });
  }
}

export type ValidatedSeries = {
  index: number; name?: string; categories?: readonly string[];
  values?: readonly (string | number)[]; xValues?: readonly (string | number)[]; bubbleSizes?: readonly (string | number)[];
};

export function validateChartSeries(input: PresentationEdit['series']) {
  const value = input ?? [];
  if (!isList(input) || input.length === 0) throw new TypeError('PPTX chart series must be a non-empty array');
  const seen = new Set<number>();
  const series = new Array<ValidatedSeries>(value.length);
  for (let position = 0; position < series.length; position++) {
    if (!(position in value)) continue;
    const item = value[position];
    if (!item || typeof item !== 'object' || isList(item)) throw new TypeError(`PPTX chart series ${position} must be an object`);
    const index = nonnegativeInteger(item.index, `series[${position}].index`);
    if (seen.has(index)) throw new TypeError(`PPTX chart series index is duplicated: ${index}`);
    seen.add(index);
    const categories = item.categories === undefined ? undefined : item.categories.map((entry, valueIndex) => string(entry, `series[${position}].categories[${valueIndex}]`));
    const result: ValidatedSeries = { index };
    if (item.name !== undefined) result.name = string(item.name, 'name');
    if (categories) result.categories = categories;
    // Check lengths while copying. Report invalid points before any length
    // mismatch, as the original full validation did.
    let length = isList(categories) ? categories.length : undefined;
    let mismatch = false;
    for (const field of ['values', 'xValues', 'bubbleSizes'] as const) {
      const data = item[field] ?? (field === 'values' ? item.yValues : undefined);
      if (data === undefined) continue;
      if (!isList(data)) throw new TypeError('PPTX chart data must be an array');
      const values: (string | number)[] = [];
      for (const entry of data) {
        if (entry === null || entry === '') values.push('');
        else {
          if (typeof entry !== 'number') throw new TypeError('PPTX numeric series contains a nonnumeric value');
          if (!Number.isFinite(entry)) finite(entry, 'series[' + position + '].' + field + '[' + values.length + ']');
          if (field === 'bubbleSizes' && entry < 0) throw new RangeError('Bubble sizes cannot be negative');
          values.push(entry);
        }
      }
      length ??= values.length;
      if (values.length !== length) mismatch = true;
      result[field] = values;
    }
    if (mismatch) throw new TypeError('PPTX chart categories and values must have the same length');
    if (length === undefined && !categories && result.name === undefined) throw new TypeError('PPTX chart series has no edit');
    series[position] = result;
  }
  return series;
}

function setChartTitle(chart: OoxmlXmlElement | undefined, value: string) {
  const title = firstChild(chart, 'title');
  if (!title) throw new Error('PPTX chart has no editable title');
  const textElements = descendants(title, 't');
  const valueElements = descendants(title, 'v');
  const targets = textElements.length > 0 ? textElements : valueElements;
  if (targets.length === 0) throw new Error('PPTX chart title has no editable text source');
  setElementText(itemAt(targets, 0), string(value, 'title'));
  for (const target of targets.slice(1)) setElementText(target, '');
}

function setChartSeriesName(seriesNode: OoxmlXmlElement, value: string, chartSpace: OoxmlXmlElement) {
  const namespace = chartSpace.name.namespaceUri;
  const prefix = chartSpace.name.prefix || 'c';
  const tx = firstChild(seriesNode, 'tx') ?? ooxmlElement(ooxmlName(prefix, 'tx', namespace));
  if (!firstChild(seriesNode, 'tx')) seriesNode.children.unshift(tx);
  const references = elementChildren(tx).filter(({ name }) => ['strRef', 'numRef'].includes(name.localName));
  if (references.length > 0) {
    replaceChartCache(references[0], [value], 'string', prefix, namespace);
    return;
  }
  const direct = firstDescendant(tx, 'v');
  if (direct) setElementText(direct, value);
  else tx.children = [ooxmlElement(ooxmlName(prefix, 'v', namespace), [], [{ kind: 'text', value }])];
}

function setChartSeriesValues(seriesNode: OoxmlXmlElement, localName: string, values: readonly (number | string)[], dataKind: string, chartSpace: OoxmlXmlElement) {
  const namespace = chartSpace.name.namespaceUri;
  const prefix = chartSpace.name.prefix || 'c';
  const container = firstChild(seriesNode, localName) ?? ooxmlElement(ooxmlName(prefix, localName, namespace));
  if (!firstChild(seriesNode, localName)) seriesNode.children.push(container);
  const source = elementChildren(container).find(({ name }) => ['strRef', 'numRef', 'strLit', 'numLit'].includes(name.localName));
  if (source && ['strRef', 'numRef'].includes(source.name.localName)) {
    replaceChartCache(source, values, source.name.localName === 'numRef' ? 'number' : 'string', prefix, namespace);
    return;
  }
  const literalName = dataKind === 'number' ? 'numLit' : 'strLit';
  const replacement = chartCacheElement(literalName, values, dataKind, prefix, namespace);
  const insertion = source ? container.children.indexOf(source) : container.children.findIndex((child) => child.kind === 'element' && child.name.localName === 'extLst');
  if (source) container.children.splice(insertion, 1, replacement);
  else container.children.splice(insertion < 0 ? container.children.length : insertion, 0, replacement);
}

export function replaceChartCache(reference: OoxmlXmlElement | undefined, values: readonly (number | string)[], dataKind: string, prefix: string, namespace: string) {
  if (!reference) throw new Error('PPTX chart cache reference is missing');
  const expected = dataKind === 'number' ? 'numCache' : 'strCache';
  const current = firstChild(reference, expected);
  if (current) {
    const next = chartCacheElement(expected, values, dataKind, prefix, namespace);
    current.children = current.children.filter(child => child.kind !== 'element' || !['ptCount', 'pt'].includes(child.name.localName));
    const ending = current.children.findIndex(child => child.kind === 'element' && child.name.localName === 'extLst');
    current.children.splice(ending < 0 ? current.children.length : ending, 0,
      ...next.children.filter(child => child.kind === 'element' && child.name.localName !== 'formatCode'));
    return;
  }
  reference.children = reference.children.filter((child) => child.kind !== 'element' || !['numCache', 'strCache'].includes(child.name.localName));
  const extensionIndex = reference.children.findIndex((child) => child.kind === 'element' && child.name.localName === 'extLst');
  reference.children.splice(extensionIndex < 0 ? reference.children.length : extensionIndex, 0, chartCacheElement(expected, values, dataKind, prefix, namespace));
}

export function chartCacheElement(localName: string, values: readonly (number | string)[], dataKind: string, prefix: string, namespace: string) {
  const children: OoxmlXmlElement[] = [];
  if (dataKind === 'number') children.push(ooxmlElement(ooxmlName(prefix, 'formatCode', namespace), [], [{ kind: 'text', value: 'General' }]));
  children.push(ooxmlElement(ooxmlName(prefix, 'ptCount', namespace), [{ name: ooxmlName('', 'val', ''), value: String(values.length) }]));
  children.push(...values.flatMap((value, index) => value === '' && dataKind === 'number' ? [] : ooxmlElement(ooxmlName(prefix, 'pt', namespace), [
    { name: ooxmlName('', 'idx', ''), value: String(index) },
  ], [ooxmlElement(ooxmlName(prefix, 'v', namespace), [], [{ kind: 'text', value: String(value) }])])));
  return ooxmlElement(ooxmlName(prefix, localName, namespace), [], children);
}

