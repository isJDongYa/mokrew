// @ts-nocheck
// Ported from Echo Ink Studio echoink.growth.document.pptx/src/pptxRuntime/presentation/editorChart.mjs
import * as path from 'node:path';
import { readArchiveText, writeArchiveText } from '@mokrew/document/opc/opc/package';
import { OOXML_NAMESPACE } from '@mokrew/document/opc/ooxml/namespaces';
import { updateOoxmlContentTypes } from '@mokrew/document/opc/ooxml/contentTypes';
import { ooxmlContentTypeForPart } from '@mokrew/document/opc/ooxml/packageModel';
import { updateOoxmlRelationships } from '@mokrew/document/opc/ooxml/relationships';
import {
  cloneOoxmlNode,
  ooxmlElement,
  ooxmlName,
  parseOoxmlXml,
  serializeOoxmlXml,
  setOoxmlAttribute,
} from '@mokrew/document/opc/ooxml/xmlAst';
import { inspectPptxPackage, pptxRelationshipsFor } from './package.js';
import { clonePptxOwnedChartPart, isolatePptxChartWorkbook } from './ownedChartParts.js';
import { chartWorkbook, readChartWorkbookSeries, readChartWorkbookValues, writeChartWorkbook } from '@mokrew/document/drawing/chart-workbook';
import { editablePptxPlotType, pptxSeriesCategories, PPTX_SHARED_PLOT_ELEMENTS } from './chartTypes.js';
import { isPptxChartAppearanceEdit, updatePptxChartAppearance } from './chartAppearance.js';
import { sheetColumn, sheetRange } from '@mokrew/document/sheet-layout';
import { groupTopLevelPptxShapes, ungroupTopLevelPptxShape } from './shapeGrouping.js';
import { createPptxTableGraphicFrame } from './tableCreation.js';
import { createPptxChart } from './chartCreation.js';
import { arrangeTopLevelPptxShapes } from './shapeArrangement.js';
import { validatePptxTransitionEffect } from './transitionValidation.js';
import { SLIDE_CONTENT_TYPE, NOTES_CONTENT_TYPE, COMMENTS_CONTENT_TYPE, COMMENT_AUTHORS_CONTENT_TYPE, LEGACY_COMMENT_PRESENCE_EXTENSION_URI, CHART_CONTENT_TYPE, IMAGE_FORMATS, VIDEO_FORMATS, AUDIO_FORMATS, SLIDE_SIZE_TYPES, CATEGORY_VALUE_CHARTS, INSERTABLE_PRESET_SHAPES, INSERTABLE_CONNECTOR_PRESETS, BASIC_ENTRANCE_ANIMATIONS, ANIMATION_TRIGGER_NODE_TYPES, SAFE_PPTX_TEXT_ACTIONS, PPTX_RELATIVE_SHAPE_ACTIONS, SECTION_EXTENSION_URI, MEDIA_EXTENSION_URI, MEDIA_RELATIONSHIP_TYPE } from './editorConstants.js';
import { slideEditContext, requiredSlide, requiredShape, drawingLockContext, setShapeLocks, directShapeIdentity, shapeLockEnabled, assertShapeUnlocked, explicitShapeTransform, assertShapeTransformUnlocked, selectedTopLevelShapes, assertShapeArrangementUnlocked, projectedArrangementBounds, allShapeNodes, shapeIdentity, placeholderType, ensureTextBody, createTextBody, replaceTextBodyParagraphs, paragraphElement, textCharacterPropertiesElement, tabStopListElement, highlightElement, runHyperlinkElement, textSpacingElement, bulletElement, textElement, ensureTransform, transformElement, ensureShapeProperties, setSolidFill, solidFillElement, setLine, removeFillChildren, replaceOrderedChildren, replaceString, distributeText, setElementText, validateParagraphs, validateBounds, allocateSlideId, allocateShapeId, allocateRelationshipId, allocateSiblingPart, allocatePart, relationshipPart, relativeTarget, deletePart, insertionPosition, existingPosition, insertElementAt, insertBeforeNamedChildren, ensureChild, findParent, removeNode, root, elementChildren, elementChildrenInNamespace, firstChildInNamespace, firstChild, allDescendants, descendants, firstDescendant, attribute, elementText, paragraphAlignment, validateColor, validatedId, nonemptyString, string, safeInteger, positiveSafeInteger, nonnegativeInteger, finite, textCoordinate32, positiveFinite, nonnegativeFinite, percentageNumber, requiredBoolean, xmlToken } from './editorXmlSupport.js';
export function applyPptxChartDataEdit(entries, command) {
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
  const relationship = context.slide.relationships.find(({ id }) => id === relationshipId);
  if (!reference || !relationship || relationship.type !== profile.documentRelationships + '/chart'
    || relationship.targetMode !== 'Internal' || !entries.has(relationship.resolvedTarget)) {
    throw new TypeError(`PPTX graphic frame is not a chart: ${command.shapeId}`);
  }
  const originalMarkup = readArchiveText(entries, relationship.resolvedTarget);
  const document = parseOoxmlXml(originalMarkup, relationship.resolvedTarget);
  const chartSpace = root(document);
  const workbook = chartWorkbook(chartSpace, pptxRelationshipsFor(context.inspection.packageModel, relationship.resolvedTarget));
  if (workbook && (workbook.kind !== 'embedded' || !/\.xlsx$/iu.test(workbook.partPath) || !entries.has(workbook.partPath))) {
    throw new Error('PPTX chart requires an editable workbook inside the presentation');
  }
  const chart = firstDescendant(chartSpace, 'chart');
  const plotArea = firstDescendant(chart, 'plotArea');
  const chartNode = elementChildren(plotArea).find(({ name }) => /Chart$/u.test(name.localName));
  if (!chartNode || !CATEGORY_VALUE_CHARTS.has(chartNode.name.localName)) {
    throw new TypeError(`PPTX chart family does not use category/value series: ${chartNode?.name.localName ?? 'unknown'}`);
  }
  const existingSeries = elementChildren(chartNode, 'ser');
  const series = validateChartSeries(command.series);
  if (series.length !== existingSeries.length) {
    throw new TypeError(`PPTX chart data must address every existing series (${existingSeries.length})`);
  }
  const existingByIndex = new Map(existingSeries.map((node, position) => [
    Number(attribute(firstChild(node, 'idx'), 'val') ?? position), node,
  ]));
  const assignments = new Map();
  for (const item of series) {
    const seriesNode = existingByIndex.get(item.index);
    if (!seriesNode) throw new Error(`PPTX chart series was not found: ${item.index}`);
    if (item.name !== undefined) {
      if (workbook) assignWorkbookCells(assignments, firstChild(seriesNode, 'tx'), [item.name]);
      setChartSeriesName(seriesNode, item.name, chartSpace);
    }
    if (item.categories !== undefined) {
      if (workbook) assignWorkbookCells(assignments, firstChild(seriesNode, 'cat'), item.categories);
      setChartSeriesValues(seriesNode, 'cat', item.categories, 'string', chartSpace);
    }
    if (item.values !== undefined) {
      if (workbook) assignWorkbookCells(assignments, firstChild(seriesNode, 'val'), item.values);
      setChartSeriesValues(seriesNode, 'val', item.values, 'number', chartSpace);
    }
  }
  if (command.title !== undefined) {
    if (workbook) assignWorkbookCells(assignments, firstChild(firstChild(chart, 'title'), 'tx'), [command.title]);
    setChartTitle(chart, command.title);
  }
  const markup = serializeOoxmlXml(document);
  const cells = [...assignments.values()].filter(item => item.changed);
  if (markup === originalMarkup && !cells.length) return;
  const output = isolateChartDataTarget(context, chartReference, reference, relationship, workbook, cells.length > 0);
  if (cells.length) entries.set(output.workbookPart, writeChartWorkbook(entries.get(output.workbookPart), cells));
  writeArchiveText(entries, output.chartPart, markup);
}

function isolateChartDataTarget(context, chartReference, reference, relationship, workbook, editedWorkbook) {
  const { entries, inspection, slide, slideRoot, slideDocument } = context;
  const model = inspection.packageModel;
  const chartPart = relationship.resolvedTarget;
  const referenceIsShared = allDescendants(slideRoot).some(node => node !== chartReference
    && node.attributes.some(({ name, value }) => name.namespaceUri === reference.name.namespaceUri && value === relationship.id));
  const chartIsShared = model.relationshipSets.some(({ sourcePart, relationships }) => relationships.some(item =>
    item.targetMode === 'Internal' && item.resolvedTarget === chartPart
    && (sourcePart !== slide.partPath || item.id !== relationship.id)));

  if (!referenceIsShared && !chartIsShared) {
    return {
      chartPart, workbookPart: editedWorkbook ? isolatePptxChartWorkbook(entries, model, chartPart, workbook.partPath) : workbook?.partPath,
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

function isolatedChart(entries, command) {
  const context = slideEditContext(entries, command.slideId);
  const frame = requiredShape(context.slideRoot, command.shapeId);
  const relationship = frame.name.localName === 'graphicFrame'
    && context.slide.relationships.find(item => item.id === attribute(firstDescendant(frame, 'chart'), 'id'));
  if (!relationship || relationship.targetMode !== 'Internal' || !relationship.type.endsWith('/chart')
    || !entries.has(relationship.resolvedTarget)) throw new TypeError(`PPTX shape is not an editable chart: ${command.shapeId}`);
  const part = relationship.resolvedTarget;
  const uses = context.inspection.packageModel.relationshipSets.flatMap(set => set.relationships)
    .filter(item => item.targetMode === 'Internal' && item.type.endsWith('/chart') && item.resolvedTarget === part);
  const adjacent = allShapeNodes(context.slideRoot).filter(node => node.name.localName === 'graphicFrame'
    && attribute(firstDescendant(node, 'chart'), 'id') === relationship.id);
  if (uses.length !== 1 || adjacent.length !== 1) throw new Error('PPTX chart shares its native part with another drawing');
  const document = parseOoxmlXml(readArchiveText(entries, part), part);
  const chartSpace = root(document);
  return { part, document, chartSpace, plotArea: firstChild(firstChild(chartSpace, 'chart'), 'plotArea'), context };
}

export function applyPptxChartSourceEdit(entries, command) {
  const { part, document, chartSpace, plotArea, context } = isolatedChart(entries, command);
  if (isPptxChartAppearanceEdit(command.kind)) {
    const before = serializeOoxmlXml(document);
    updatePptxChartAppearance(chartSpace,plotArea,context.inspection.profile.drawingml,command);
    const after = serializeOoxmlXml(document);
    if (before === after) return [];
    writeArchiveText(entries,part,after);
    return [part];
  } else if (command.kind === 'presentation.setChartType') {
    if (command.chartType !== 'line' && command.chartType !== 'bar') throw new TypeError('Choose a column or line chart');
    const current = editablePptxPlotType(plotArea);
    if (!current) throw new Error('This PPTX chart cannot be safely converted between column and line');
    if (current.kind === command.chartType) return [];
    const { plot } = current;
    const name = localName => ooxmlName(plot.name.prefix, localName, plot.name.namespaceUri);
    const value = (localName, val) => ooxmlElement(name(localName), [{ name: ooxmlName('', 'val', ''), value: val }]);
    const bar = command.chartType === 'bar';
    const converted = ooxmlElement(name(bar ? 'barChart' : 'lineChart'), [...plot.attributes], [
      ...(bar ? [value('barDir', 'col')] : []),
      value('grouping', bar ? 'clustered' : 'standard'),
      ...elementChildren(plot).filter(child => PPTX_SHARED_PLOT_ELEMENTS.includes(child.name.localName)),
    ]);
    plotArea.children.splice(plotArea.children.indexOf(plot), 1, converted);
  } else {
    const workbook = chartWorkbook(chartSpace, pptxRelationshipsFor(context.inspection.packageModel, part));
    if (workbook?.kind !== 'embedded' || !/\.xlsx$/iu.test(workbook.partPath) || !entries.has(workbook.partPath)) {
      throw new Error('PPTX chart source edit requires an embedded workbook');
    }
    const plots = elementChildren(plotArea).filter(({ name }) => /Chart$/u.test(name.localName));
    const [plot] = plots;
    if (plots.length !== 1 || !CATEGORY_VALUE_CHARTS.has(plot.name.localName)) throw new Error('PPTX chart source edit requires one category/value plot');
    if (command.kind === 'presentation.addChartSeries') {
      addWorkbookChartSeries(plot, entries.get(workbook.partPath), command);
      writeArchiveText(entries, part, serializeOoxmlXml(document));
      return [part];
    }
    const index = nonnegativeInteger(command.seriesIndex, 'seriesIndex');
    const series = elementChildren(plot, 'ser').find((node, position) => Number(attribute(firstChild(node, 'idx'), 'val') ?? position) === index);
    if (!series) throw new Error(`PPTX chart series was not found: ${index}`);
    const source = firstChild(firstChild(series, 'val'), 'numRef');
    const formula = firstChild(source, 'f');
    const categories = firstChild(series, 'cat');
    const originalCache = firstChild(source, 'numCache');
    if (!source || !formula || !originalCache || !categories) throw new Error('PPTX chart series requires a native numeric reference and category cache');
    const categoryCount = Number(attribute(firstDescendant(categories, 'ptCount'), 'val'));
    const nextFormula = nonemptyString(command.sourceRange, 'series source range');
    const values = readChartWorkbookValues(entries.get(workbook.partPath), nextFormula, categoryCount);
    const old = elementChildren(originalCache, 'pt').map(point => Number(elementText(firstChild(point, 'v'))));
    if (elementText(formula) === nextFormula && old.length === values.length && old.every((value, position) => value === values[position])) return [];
    setElementText(formula, nextFormula);
    replaceChartCache(source, values, 'number', source.name.prefix, source.name.namespaceUri);
  }
  writeArchiveText(entries, part, serializeOoxmlXml(document));
  return [part];
}

function addWorkbookChartSeries(plot, workbookBytes, command) {
  const geometry = pptxSeriesCategories(plot);
  if (!geometry) throw new Error('PPTX chart series insertion requires an unstacked plot with a shared local category range');
  const { source,categories,categoryCount } = geometry;
  const nextIdentity = field => {
    const values = source.map(series => Number(attribute(firstChild(series,field),'val') ?? NaN));
    const next = Math.max(...values) + 1;
    if (new Set(values).size !== values.length || !values.every(value => Number.isInteger(value) && value >= 0)
      || next > 0xffffffff) throw new Error('PPTX chart series has invalid or exhausted identities');
    return next;
  };
  const nameFormula = nonemptyString(command.nameRange,'series name cell');
  const valuesFormula = nonemptyString(command.sourceRange,'series source range');
  const { name:cellName, values } = readChartWorkbookSeries(workbookBytes,nameFormula,valuesFormula,categoryCount);
  const { prefix, namespaceUri } = plot.name;
  const node = (local, children = [], attrs = []) => ooxmlElement(ooxmlName(prefix,local,namespaceUri),attrs,children);
  const identity = field => node(field,[],[{ name:ooxmlName('','val',''),value:String(nextIdentity(field)) }]);
  const link = (owner, ref, formula, cache, data, type) => node(owner,[node(ref,[
    node('f',[{ kind:'text',value:formula }]),chartCacheElement(cache,data,type,prefix,namespaceUri),
  ])]);
  const series = node('ser',[
    identity('idx'),identity('order'),link('tx','strRef',nameFormula,'strCache',[cellName],'string'),
    cloneOoxmlNode(categories),link('val','numRef',valuesFormula,'numCache',values,'number'),
  ]);
  plot.children.splice(plot.children.indexOf(source.at(-1))+1,0,series);
}

function assignWorkbookCells(assignments, source, values) {
  const reference = firstChild(source, 'strRef') ?? firstChild(source, 'numRef');
  const formula = elementText(firstChild(reference, 'f')).trim();
  if (!formula) return;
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
    const value = reference.name.localName === 'numRef' ? Number(entry) : entry;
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

function validateChartSeries(value) {
  if (!Array.isArray(value) || value.length === 0) throw new TypeError('PPTX chart series must be a non-empty array');
  const seen = new Set();
  return value.map((item, position) => {
    if (!item || typeof item !== 'object' || Array.isArray(item)) throw new TypeError(`PPTX chart series ${position} must be an object`);
    const index = nonnegativeInteger(item.index, `series[${position}].index`);
    if (seen.has(index)) throw new TypeError(`PPTX chart series index is duplicated: ${index}`);
    seen.add(index);
    const categories = item.categories === undefined ? undefined : item.categories.map((entry, valueIndex) => string(entry, `series[${position}].categories[${valueIndex}]`));
    const values = item.values === undefined ? undefined : item.values.map((entry, valueIndex) => finite(entry, `series[${position}].values[${valueIndex}]`));
    if (categories && values && categories.length !== values.length) throw new TypeError('PPTX chart categories and values must have the same length');
    if (item.name === undefined && categories === undefined && values === undefined) throw new TypeError(`PPTX chart series ${position} has no edit`);
    return { index, ...(item.name === undefined ? {} : { name: string(item.name, `series[${position}].name`) }), ...(categories === undefined ? {} : { categories }), ...(values === undefined ? {} : { values }) };
  });
}

function setChartTitle(chart, value) {
  const title = firstChild(chart, 'title');
  if (!title) throw new Error('PPTX chart has no editable title');
  const textElements = descendants(title, 't');
  const valueElements = descendants(title, 'v');
  const targets = textElements.length > 0 ? textElements : valueElements;
  if (targets.length === 0) throw new Error('PPTX chart title has no editable text source');
  setElementText(targets[0], string(value, 'title'));
  for (const target of targets.slice(1)) setElementText(target, '');
}

function setChartSeriesName(seriesNode, value, chartSpace) {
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

function setChartSeriesValues(seriesNode, localName, values, dataKind, chartSpace) {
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

function replaceChartCache(reference, values, dataKind, prefix, namespace) {
  const expected = dataKind === 'number' ? 'numCache' : 'strCache';
  const current = firstChild(reference, expected);
  if (current) {
    const next = chartCacheElement(expected, values, dataKind, prefix, namespace);
    current.children = current.children.filter(child => child.kind !== 'element' || !['ptCount', 'pt'].includes(child.name.localName));
    const ending = current.children.findIndex(child => child.kind === 'element' && child.name.localName === 'extLst');
    current.children.splice(ending < 0 ? current.children.length : ending, 0,
      ...next.children.filter(child => child.name.localName !== 'formatCode'));
    return;
  }
  reference.children = reference.children.filter((child) => child.kind !== 'element' || !['numCache', 'strCache'].includes(child.name.localName));
  const extensionIndex = reference.children.findIndex((child) => child.kind === 'element' && child.name.localName === 'extLst');
  reference.children.splice(extensionIndex < 0 ? reference.children.length : extensionIndex, 0, chartCacheElement(expected, values, dataKind, prefix, namespace));
}

function chartCacheElement(localName, values, dataKind, prefix, namespace) {
  const children = [];
  if (dataKind === 'number') children.push(ooxmlElement(ooxmlName(prefix, 'formatCode', namespace), [], [{ kind: 'text', value: 'General' }]));
  children.push(ooxmlElement(ooxmlName(prefix, 'ptCount', namespace), [{ name: ooxmlName('', 'val', ''), value: String(values.length) }]));
  children.push(...values.map((value, index) => ooxmlElement(ooxmlName(prefix, 'pt', namespace), [
    { name: ooxmlName('', 'idx', ''), value: String(index) },
  ], [ooxmlElement(ooxmlName(prefix, 'v', namespace), [], [{ kind: 'text', value: String(value) }])])));
  return ooxmlElement(ooxmlName(prefix, localName, namespace), [], children);
}

