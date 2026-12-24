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
import { childOoxmlElements } from '@mokrew/document/opc/ooxml/xmlAst';
import { OOXML_NAMESPACE as ns } from '@mokrew/document/opc/ooxml/namespaces';
import { attr, children, text, type Archive, type Element } from './linkedExtension.js';
import { inspectXlsxPartTree, readXlsxPartTree, writeXlsxPartTree } from '../opc/partTrees.js';

export const pivotAutoRefresh = 'http://schemas.microsoft.com/office/spreadsheetml/2024/pivotAutoRefresh';
export const pivotDataSourceClean = 'http://schemas.microsoft.com/office/spreadsheetml/2026/pivotDataSourceClean';
const settings = [
  {namespace:pivotAutoRefresh, name:'autoRefresh'},
  {namespace:pivotDataSourceClean, name:'dataSourceClean'},
] as const;
const setting = (node: Element) => settings.find(d => node.name.namespaceUri === d.namespace && node.name.localName === d.name);
const hasValue = (node: Element) => /[^\t\r\n ]/u.test(text(node));
// [MS-XLSX] §2.2.4.6 does not allocate an Ext URI for either flag.
// The three listed URIs belong to other declarations.
const reserved = new Set(['{725AE2AE-9491-48BE-B2B4-4EB974FC3084}','{5DA0FC9A-693D-419C-AD59-312A39285967}',
  '{ABF5C744-AB39-4B91-8756-CFA1BBC848D5}']);
const fail = (): never => {throw new Error('invalid pivot cache refresh extension host')};

function boolean(node: Element) {
  const value = text(node).replace(/^[\t\r\n ]+|[\t\r\n ]+$/gu, '');
  if (children(node).length || node.attributes.some(a => a.name.namespaceUri !== ns.xmlns) ||
      !['true','false','1','0'].includes(value)) throw new Error('invalid '+node.name.localName+' boolean');
  return value === 'true' || value === '1';
}

export function pivotRefreshSettings(entries: Archive, path: string, cacheId?: number) {
  const root = itemAt(childOoxmlElements(inspectXlsxPartTree(entries,path),undefined,'pivotCacheDefinition'), 0);
  const main = root.name.namespaceUri;
  const listCount = children(root,main,'extLst').length;
  const pending = [root];
  const flags: {autoRefresh?:boolean; dataSourceClean?:boolean} = {};
  while (pending.length) {
    const owner = pending.pop();
    if (!owner) break;
    for (const part of children(owner)) {
      if (setting(part)) fail();
      if (part.name.namespaceUri !== main) continue;
      if (part.name.localName !== 'extLst') {
        if (part.name.localName !== 'sharedItems' && part.children.length) pending.push(part);
        continue;
      }
      for (const ext of children(part)) {
        if (setting(ext)) fail();
        const payload = children(ext);
        const found = payload.map(setting).find(Boolean);
        if (!found) continue;
        if (owner !== root || listCount !== 1 || ext.name.namespaceUri !== main || ext.name.localName !== 'ext' ||
            payload.length !== 1 || hasValue(ext) || reserved.has(attr(ext,'uri')?.toUpperCase()??'') ||
            flags[found.name] !== undefined) fail();
        const value = boolean(itemAt(payload, 0));
        // §2.4.116 is stricter than the default in §5.46.
        if (found.name === 'dataSourceClean' && !value) throw new Error('dataSourceClean must be true when present');
        flags[found.name] = value;
      }
    }
  }
  if (Object.keys(flags).length) return {kind:'pivot-cache-refresh',cacheId,...flags};
  return undefined;
}

// Drop only the obsolete assertion. A provider's extension, an authored
// autoRefresh=false and an absent cleanliness assertion stay unchanged.
export function removeCleanAssertion(entries: Map<string,Uint8Array>, partPath: string) {
  const doc = readXlsxPartTree(entries,partPath);
  const root = itemAt(childOoxmlElements(doc,undefined,'pivotCacheDefinition'), 0);
  const main = root.name.namespaceUri;
  const list = children(root,main,'extLst')[0];
  const ext = list && children(list,main,'ext').find(node=>children(node,pivotDataSourceClean,'dataSourceClean').length);
  if (!list || !ext) return;
  list.children = list.children.filter(e=>e!==ext);
  if (!children(list).length) root.children = root.children.filter(e=>e!==list);
  writeXlsxPartTree(entries,partPath,doc);
}
