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
import { OOXML_NAMESPACE as ns } from '@mokrew/document/opc/ooxml/namespaces';
import { childOoxmlElements } from '@mokrew/document/opc/ooxml/xmlAst';
import { inspectXlsxPartTree } from '../opc/partTrees.js';
import { attr, children, structure, text, type Archive, type Element, type Issue } from './linkedExtension.js';
import { XLSX_RICH_VALUE_SUPPORT_NAMESPACE as rd } from './metadata.js';

export const richRefreshNamespace = 'http://schemas.microsoft.com/office/spreadsheetml/2020/richvaluerefresh';

type Interval = {
  partPath: string; type: string; extensionIndex: number; ordinal: number;
  interval: number; mode: 'on-load' | 'disabled' | 'seconds';
  resourceIdInt?: number; resourceIdStr?: string;
};
export type RichRefresh = {items: Interval[]; issues: Issue[]};

function integer(word: string | undefined, key: string) {
  // XSD int permits a sign and collapses XML whitespace. A string ID
  // instead retains whitespace and any leading zeroes.
  if (word === undefined || !/^[\t\r\n ]*[+-]?\d+[\t\r\n ]*$/u.test(word)
      || Number(word) < -2147483648 || Number(word) > 2147483647) {
    throw new Error('invalid ' + key);
  }
  return Number(word) || 0;
}

function readIntervals(group: Element, partPath: string, type: string, extensionIndex: number): Interval[] {
  structure(group, [], ['refreshInterval'], 'refreshInterval');
  const records = children(group);
  if (!records.length) throw new Error('empty refreshIntervals');
  return records.map((node, ordinal) => {
    structure(node, ['resourceIdInt','resourceIdStr','interval'], []);
    const number = attr(node, 'resourceIdInt');
    const string = attr(node, 'resourceIdStr');
    // §2.6.221 imposes this additional constraint over the optional XSD attributes.
    if (number === undefined && string === undefined) throw new Error('missing resource ID');
    const interval = integer(attr(node, 'interval'), 'interval');
    return {
      partPath, type, extensionIndex, ordinal, interval,
      mode: interval === -1 ? 'on-load' : interval === 0 ? 'disabled' : 'seconds',
      ...(number === undefined ? {} : {resourceIdInt: integer(number, 'resourceIdInt')}),
      ...(string === undefined ? {} : {resourceIdStr: string}),
    };
  });
}

function readPart(entries: Archive, partPath: string, main: string): Interval[] {
  const root = childOoxmlElements(inspectXlsxPartTree(entries, partPath), rd, 'rvTypesInfo')[0];
  if (!root) return []; // The metadata reader validates the type vocabulary.
  const output: Interval[] = [];
  // §§2.4.92, 2.6.182, 5.20. Bind only the direct extension of a named type.
  // No fixed extension URI is specified. Do not follow links or run a timer.
  function inspect(owner: Element, type?: string) {
    if (children(owner, richRefreshNamespace, 'refreshIntervals').length) throw new Error('missing refreshIntervals host');
    for (const list of children(owner, rd, 'extLst')) {
      if (children(list, richRefreshNamespace, 'refreshIntervals').length) throw new Error('missing refreshIntervals extension');
      for (const [i, ext] of children(list).entries()) {
        const group = children(ext, richRefreshNamespace, 'refreshIntervals')[0];
        if (!group) continue;
        if (type === undefined || Array.from(type).length > 255 || ext.name.localName !== 'ext' ||
            (ext.name.namespaceUri !== ns.spreadsheetml && ext.name.namespaceUri !== main) ||
            children(ext).length !== 1 || text(ext).trim()) throw new Error('invalid refreshIntervals host');
        for (const record of readIntervals(group, partPath, type, i)) output.push(record);
      }
    }
  }
  inspect(root);
  for (const global of children(root, rd, 'global')) inspect(global);
  for (const types of children(root, rd, 'types')) {
    for (const type of children(types, rd, 'type')) inspect(type, attr(type, 'name'));
  }
  return output;
}

// §2.1.16 allows a Rich Value Types part even without value records or a
// sheet metadata part. Its declarations belong to the workbook AST.
export function inspectRichRefresh(entries: Archive, parts: string[], main: string): RichRefresh | undefined {
  const items: Interval[] = [], issues: Issue[] = [];
  for (const partPath of parts) {
    try {
      for (const item of readPart(entries, partPath, main)) items.push(item);
    } catch (error) {
      issues.push({partPath, relationshipId: '', severity: 'error',
        reason: error instanceof Error ? error.message : 'invalid refreshIntervals'});
    }
  }
  return items.length || issues.length ? {items, issues} : undefined;
}
