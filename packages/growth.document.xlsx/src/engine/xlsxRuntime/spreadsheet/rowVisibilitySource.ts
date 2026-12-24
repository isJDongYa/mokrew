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
import type { XlsxAutoFilterModel } from './spreadsheetTypes.js';
import type { OoxmlXmlElement } from '@mokrew/document/opc/ooxml/index';
import { sha256Hex } from '@mokrew/document/metadata/sha256';
import { OOXML_NAMESPACE } from '@mokrew/document/opc/ooxml/namespaces';
import { childOoxmlElements, firstOoxmlElement, getOoxmlAttribute, ooxmlElement, ooxmlName,
  setOoxmlAttribute } from '@mokrew/document/opc/ooxml/xmlAst';
import { readXlsxPartTree, writeXlsxPartTree } from '../opc/partTrees.js';
import { MAX_XLSX_ROW } from './cellReference.js';

const namespace = 'urn:mokrew:xlsx:row-visibility:1';
const groups = ['manual', 'excluded', 'unattributed'] as const;
type Group = typeof groups[number];
type Tables = readonly {partPath:string;filter?:XlsxAutoFilterModel}[];
type Sheet = {partPath:string;filterVisibility?:Readonly<Record<Group,ReadonlySet<number>>>;
  autoFilter?:XlsxAutoFilterModel;tables?:Tables};

export function xlsxFilterKey(filter: XlsxAutoFilterModel | undefined) {
  if (!filter) return '';
  const columns = filter.columns.filter((column) => column.criteria).map(({ columnId, criteria }) => [columnId, criteria] as const);
  columns.sort(([left], [right]) => left - right);
  return JSON.stringify([filter.reference, columns]);
}

export function xlsxWorksheetFilterKey(filter: XlsxAutoFilterModel | undefined,tables: Tables|undefined) {
  const worksheet = xlsxFilterKey(filter);
  const scoped = (tables ?? []).flatMap(table=>table.filter?.columns.some((column)=>column.criteria)
    ? [[table.partPath,xlsxFilterKey(table.filter)]] : []);
  return scoped.length ? JSON.stringify([worksheet,...scoped]) : worksheet;
}

function filterFingerprint(filter: XlsxAutoFilterModel | undefined,tables: Tables|undefined) {
  return sha256Hex(Buffer.from(xlsxWorksheetFilterKey(filter,tables)));
}

function visibilitySlot(root: OoxmlXmlElement) {
  const main = root.name.namespaceUri;
  const list = firstOoxmlElement(root, main, 'extLst');
  const extensions = list ? childOoxmlElements(list, main, 'ext').filter(element =>
    getOoxmlAttribute(element, undefined, 'uri') === namespace) : [];
  return { list, extensions };
}

export function readXlsxRowVisibilitySource(root: OoxmlXmlElement, rows: readonly {index:number;hidden?:boolean}[], filter: XlsxAutoFilterModel | undefined,tables: Tables|undefined) {
  if (!root) return undefined;
  const { extensions } = visibilitySlot(root);
  if (extensions.length !== 1) return undefined;
  const payload = firstOoxmlElement(itemAt(extensions, 0), namespace, 'rowVisibility');
  if (!payload || getOoxmlAttribute(payload, undefined, 'filter') !== filterFingerprint(filter,tables)) return undefined;
  const hidden = new Set(rows.filter(row => row.hidden).map(row => row.index));
  const seen = new Set<Group>();
  const result = {manual:new Set<number>(),excluded:new Set<number>(),unattributed:new Set<number>()};
  for (const element of childOoxmlElements(payload)) {
    const group = groups.find(name=>name===element.name.localName);
    const raw = getOoxmlAttribute(element, undefined, 'rows') ?? '';
    if (element.name.namespaceUri !== namespace || !group || seen.has(group)
      || !/^\d+(?: \d+)*$/u.test(raw)) return undefined;
    seen.add(group);
    for (const token of raw.split(' ')) {
      const index = Number(token);
      if (index < 1 || index > MAX_XLSX_ROW || !hidden.has(index) || result[group].has(index)) return undefined;
      result[group].add(index);
    }
  }
  const accounted = new Set(groups.flatMap(group => [...result[group]]));
  if (hidden.size !== accounted.size || [...result.unattributed].some(row => result.manual.has(row))) return undefined;
  return Object.freeze(result);
}

export function writeXlsxRowVisibilitySource(entries: Map<string, Uint8Array>, worksheet: Sheet) {
  const visibility = worksheet.filterVisibility;
  if (!visibility) return;
  const part = worksheet.partPath;
  const tree = readXlsxPartTree(entries, part);
  const root = tree.children.find(node => node.kind === 'element');
  if (!root) throw new Error('Missing XLSX worksheet root');
  let { list, extensions } = visibilitySlot(root);
  const local = (name: string) => ooxmlName(root.name.prefix, name, root.name.namespaceUri);
  const attr = (element: OoxmlXmlElement, name: string, value: string) => setOoxmlAttribute(element, ooxmlName('', name, ''), value);
  if (list) list.children = list.children.filter(child => child.kind!=='element' || !extensions.includes(child));
  const active = worksheet.autoFilter?.columns.some((column)=>column.criteria)
    || worksheet.tables?.some((table)=>table.filter?.columns.some((column)=>column.criteria));
  if (!visibility.unattributed.size && !visibility.excluded.size && !active) {
    if (!list || !extensions.length) return;
    if (!list.children.some(node => node.kind === 'element')) root.children = root.children.filter(child => child !== list);
    writeXlsxPartTree(entries, part, tree);
    return;
  }
  if (!list) {
    list = ooxmlElement(local('extLst'));
    root.children.push(list);
  }
  const extension = ooxmlElement(local('ext'));
  attr(extension, 'uri', namespace);
  const payloadName = (name: string) => ooxmlName('mkVisibility', name, namespace);
  const payload = ooxmlElement(payloadName('rowVisibility'));
  setOoxmlAttribute(payload, ooxmlName('xmlns', 'mkVisibility', OOXML_NAMESPACE.xmlns), namespace);
  attr(payload, 'filter', filterFingerprint(worksheet.autoFilter,worksheet.tables));
  for (const group of groups) {
    if (!visibility[group].size) continue;
    const element = ooxmlElement(payloadName(group));
    attr(element, 'rows', [...visibility[group]].sort((left, right) => left - right).join(' '));
    payload.children.push(element);
  }
  extension.children.push(payload);
  list.children.push(extension);
  writeXlsxPartTree(entries, part, tree);
}
