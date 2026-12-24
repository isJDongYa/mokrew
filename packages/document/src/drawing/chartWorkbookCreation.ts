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
import { OOXML_NAMESPACE } from '../opc/ooxml/namespaces.js';
import { ooxmlName, serializeOoxmlXml } from '../opc/ooxml/xmlAst.js';
import { writeArchiveText, writeOoxmlArchive } from '../opc/opc/package.js';
import { sheetColumn } from '../sheet-layout.js';
import type { ChartSourceSheet, ChartWorkbookAst } from './chartWorkbook.js';

export const CHART_WORKBOOK_TYPE = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet';
const WORKSHEET_TYPE = 'application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml';
const WORKBOOK_TYPE = CHART_WORKBOOK_TYPE + '.main+xml';
const RELATIONSHIPS_TYPE = 'application/vnd.openxmlformats-package.relationships+xml';
const SHEET = 'Sheet1';
export type OfficeChartSeriesData = Readonly<{ name: string; categories: readonly string[]; values: readonly number[] }>;
// Numeric X coordinates, blank values and a third size column are opt-in for native XY/bubble charts.
type WorkbookSeries = Readonly<{
  name: string; categories: readonly (number | string)[]; values: readonly (number | string)[];
  bubbleSizes?: readonly (number | string)[];
}>;
type Attribute = { name: ReturnType<typeof ooxmlName>; value: string };
type Text = { kind: 'text'; value: string };
type Element = { kind: 'element'; name: Attribute['name']; attributes: Attribute[]; children: (Element | Text)[] };

const prop = (key: string, value: string | number): Attribute => ({ name: ooxmlName('', key, ''), value: String(value) });
const namespace = (prefix: string, value: string): Attribute => ({ name: prefix
  ? ooxmlName('xmlns', prefix, OOXML_NAMESPACE.xmlns) : ooxmlName('', 'xmlns', OOXML_NAMESPACE.xmlns), value });
const contents = (value: string | number) => [{ kind: 'text' as const, value: String(value) }];
const element = (name: string, uri: string, attributes: Attribute[] = [], children: (Element | Text)[] = []): Element =>
  ({ kind: 'element', name: ooxmlName('', name, uri), attributes, children });

function seriesColumns(index: number, bubble: boolean) {
  const offset = index * (bubble ? 3 : 2);
  return { labels: sheetColumn(offset + 1), measures: sheetColumn(offset + 2), sizes: bubble ? sheetColumn(offset + 3) : undefined };
}

export function officeChartSeriesReferences(index: number, pointCount: number, bubble = false) {
  const { labels, measures, sizes } = seriesColumns(index, bubble);
  const last = pointCount + 1;
  return {
    name: SHEET + '!$' + measures + '$1',
    categories: SHEET + '!$' + labels + '$2:$' + labels + '$' + last,
    ...(sizes ? { bubbleSizes: SHEET + '!$' + sizes + '$2:$' + sizes + '$' + last } : {}),
    values: SHEET + '!$' + measures + '$2:$' + measures + '$' + last,
  };
}

function workbookCells(series: readonly WorkbookSeries[], add: (column: string, row: number, value: string | number) => void) {
  const bubble = Boolean(series[0]?.bubbleSizes);
  if (series.length * (bubble ? 3 : 2) > 16_384 || series.some(item => item.values.length > 1_048_575)) {
    throw new RangeError('Office chart data does not fit an embedded worksheet');
  }
  return series.map((item, index) => {
    const { labels, measures, sizes } = seriesColumns(index, bubble);
    if (bubble !== Boolean(item.bubbleSizes) || item.bubbleSizes && item.bubbleSizes.length !== item.values.length) {
      throw new TypeError('Office chart bubble sizes must match the series');
    }
    add(labels, 1, typeof item.categories[0] === 'number' ? 'X' : 'Category');
    add(measures, 1, item.name);
    if (sizes) add(sizes, 1, 'Size');
    for (const [offset, label] of item.categories.entries()) {
      add(labels, offset + 2, label);
      add(measures, offset + 2, itemAt(item.values, offset));
      if (sizes && item.bubbleSizes) add(sizes, offset + 2, itemAt(item.bubbleSizes, offset));
    }
    return officeChartSeriesReferences(index, item.values.length, bubble);
  });
}

export function newChartWorkbookAst(series: readonly WorkbookSeries[]): ChartWorkbookAst {
  const cells: Record<string, { value: string | number; formula: boolean }> = {};
  workbookCells(series, (column, row, value) => { cells[column + row] = { value, formula: false } });
  return { kind: 'xlsx.chart-source', signed: false, sheets: [{ name: SHEET, protected: false, cells }] };
}

export function stagedOfficeChartWorksheet(series: readonly OfficeChartSeriesData[]): ChartSourceSheet {
  return name => {
    if (name.toLowerCase() !== SHEET.toLowerCase()) throw new Error('Cannot find the chart worksheet: ' + name);
    return (row, column, edited) => {
      const item = series[Math.floor((column - 1) / 2)];
      if (!item) return undefined;
      const categories = column % 2 === 1;
      if (row === 1) return { value: edited ?? (categories ? 'Category' : item.name) };
      const value = (categories ? item.categories : item.values)[row - 2];
      return value === undefined ? undefined : { value: edited ?? value };
    };
  };
}

export function createChartWorkbook(series: readonly WorkbookSeries[], strict: boolean, options: { simpleText?: boolean } = {}) {
  const spreadsheet = strict ? OOXML_NAMESPACE.strictSpreadsheetml : OOXML_NAMESPACE.spreadsheetml;
  const officeRelations = strict ? OOXML_NAMESPACE.strictRelationshipAttributes : OOXML_NAMESPACE.relationshipAttributes;
  const packageRelations = OOXML_NAMESPACE.relationships;
  const contentTypes = OOXML_NAMESPACE.contentTypes;
  const node = (name: string, attrs: Attribute[] = [], children: (Element | Text)[] = []) => element(name, spreadsheet, attrs, children);
  const rowMap = new Map<number, Element[]>();
  const addCell = (column: string, row: number, value: string | number) => {
    const children = rowMap.get(row) ?? [];
    const address = column + row;
    children.push(typeof value === 'number'
      ? node('c', [prop('r', address), prop('t', 'n')], [node('v', [], contents(value))])
      : node('c', [prop('r', address), prop('t', 'inlineStr')], [
        node('is', [], [node('t', options.simpleText ? [] : [{ name: ooxmlName('xml', 'space', OOXML_NAMESPACE.xml), value: 'preserve' }], contents(value))]),
      ]));
    rowMap.set(row, children);
  };
  const references = workbookCells(series, addCell);
  const entries = new Map<string, Uint8Array>();
  const write = (path: string, root: Element) => writeArchiveText(entries, path,
    serializeOoxmlXml({ kind: 'document', declarations: [], children: [root] }));
  const typeNode = (name: string, props: Attribute[]) => element(name, contentTypes, props);
  write('[Content_Types].xml', element('Types', contentTypes, [namespace('', contentTypes)], [
    typeNode('Default', [prop('Extension', 'rels'), prop('ContentType', RELATIONSHIPS_TYPE)]),
    typeNode('Override', [prop('PartName', '/xl/workbook.xml'), prop('ContentType', WORKBOOK_TYPE)]),
    typeNode('Override', [prop('PartName', '/xl/worksheets/sheet1.xml'), prop('ContentType', WORKSHEET_TYPE)]),
  ]));
  const relations = (kind: string, target: string) =>
    element('Relationships', packageRelations, [namespace('', packageRelations)], [
      element('Relationship', packageRelations,
        [prop('Id', 'rId1'), prop('Type', officeRelations + '/' + kind), prop('Target', target)]),
    ]);
  write('_rels/.rels', relations('officeDocument', 'xl/workbook.xml'));
  write('xl/_rels/workbook.xml.rels', relations('worksheet', 'worksheets/sheet1.xml'));
  write('xl/workbook.xml', node('workbook', [namespace('', spreadsheet), namespace('r', officeRelations)], [
    node('sheets', [], [node('sheet', [prop('name', SHEET), prop('sheetId', 1),
      { name: ooxmlName('r', 'id', officeRelations), value: 'rId1' }])]),
    node('calcPr', [prop('fullCalcOnLoad', 1)]),
  ]));
  write('xl/worksheets/sheet1.xml', node('worksheet', [namespace('', spreadsheet)], [
    node('sheetData', [], [...rowMap].map(([row, cells]) => node('row', [prop('r', row)], cells))),
  ]));
  return { bytes: writeOoxmlArchive(entries), references };
}
