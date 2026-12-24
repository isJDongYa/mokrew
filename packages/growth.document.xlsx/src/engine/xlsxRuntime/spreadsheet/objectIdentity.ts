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
import { randomUUID } from 'node:crypto';
import { sha256Hex } from '@mokrew/document/metadata/sha256';
import { OOXML_NAMESPACE } from '@mokrew/document/opc/ooxml/namespaces';
import { childOoxmlElements, firstOoxmlElement, getOoxmlAttribute, ooxmlElement, ooxmlName,
  setOoxmlAttribute } from '@mokrew/document/opc/ooxml/xmlAst';
import { xlsxPartDrafts } from '../opc/partTrees.js';

const drawingIdentity = {
  uri: '{FF2B5FE4-FFF2-40B4-BE49-E238E27FC236}',
  namespace: 'http://schemas.microsoft.com/office/drawing/2014/main',
  prefix: 'a16',
  localName: 'creationId',
};
const tableIdentity = {
  uri: 'urn:mokrew:xlsx:table-identity:1',
  namespace: 'urn:mokrew:xlsx:table-identity:1',
  prefix: 'mkTable',
  localName: 'tableIdentity',
};
const conditionalRuleIdentity = {
  uri: 'urn:mokrew:xlsx:conditional-rule-identity:1',
  namespace: 'urn:mokrew:xlsx:conditional-rule-identity:1',
  prefix: 'mkRule',
  localName: 'conditionalRuleIdentity',
};
type Extension = typeof drawingIdentity;
type Element = Omit<ReturnType<typeof ooxmlElement>, 'children' | 'attributes'> & {
  children: unknown[];
  attributes: { name: ReturnType<typeof ooxmlName>; value: string }[];
};
type Archive = Parameters<typeof xlsxPartDrafts>[0];
const uuid = /^[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}$/iu;

export function validXlsxObjectSeed(value: unknown): value is string {
  return typeof value === 'string' && uuid.test(value);
}

export function xlsxObjectIdentityAllocation(seed?: string) {
  let sequence = 0;
  return {
    allocate: () => {
      seed ??= randomUUID();
      return guidFromIdentity(seed + ':' + ++sequence);
    },
    usedSeed: () => sequence ? seed : undefined,
  };
}

export function newXlsxObjectIdentity(entries?: Archive): string {
  return (entries && xlsxPartDrafts(entries)?.allocateObjectIdentity?.()) ?? '{' + randomUUID().toUpperCase() + '}';
}

function guidFromIdentity(identity: string) {
  const hash = sha256Hex(Buffer.from(identity, 'utf8')).toUpperCase();
  return `{${hash.slice(0, 8)}-${hash.slice(8, 12)}-${hash.slice(12, 16)}-${hash.slice(16, 20)}-${hash.slice(20, 32)}}`;
}

export function importedXlsxObjectIdentity(location: string) {
  return guidFromIdentity('existing-native-node:' + location);
}

function extensionSlot(owner: Element, namespace: string, scheme: Extension) {
  const list = firstOoxmlElement(owner, namespace, 'extLst');
  const extension = list && childOoxmlElements(list, namespace, 'ext')
    .find((node: Element) => getOoxmlAttribute(node, '', 'uri')?.toUpperCase() === scheme.uri.toUpperCase());
  const node = extension && firstOoxmlElement(extension, scheme.namespace, scheme.localName);
  return { list, extension, node };
}

function readIdentity(owner: Element, namespace: string, scheme: Extension): string | undefined {
  const { node } = extensionSlot(owner, namespace, scheme);
  const id = getOoxmlAttribute(node, '', 'id');
  return id?.startsWith('{') && id.endsWith('}') && uuid.test(id.slice(1, -1)) ? id.toUpperCase() : undefined;
}

function writeIdentity(owner: Element, namespace: string, scheme: Extension, identity: string) {
  let { list, extension, node } = extensionSlot(owner, namespace, scheme);
  if (!list) {
    const prefix = owner.name.namespaceUri === namespace ? owner.name.prefix : 'mkArt';
    list = ooxmlElement(ooxmlName(prefix, 'extLst', namespace));
    if (prefix === 'mkArt') setOoxmlAttribute(list, ooxmlName('xmlns', prefix, OOXML_NAMESPACE.xmlns), namespace);
    owner.children.push(list);
  }
  if (!extension) {
    extension = ooxmlElement(ooxmlName(list.name.prefix, 'ext', namespace));
    setOoxmlAttribute(extension, ooxmlName('', 'uri', ''), scheme.uri);
    list.children.push(extension);
  }
  if (!node) {
    node = ooxmlElement(ooxmlName(scheme.prefix, scheme.localName, scheme.namespace));
    setOoxmlAttribute(node, ooxmlName('xmlns', scheme.prefix, OOXML_NAMESPACE.xmlns), scheme.namespace);
    extension.children.push(node);
  }
  setOoxmlAttribute(node, ooxmlName('', 'id', ''), identity);
}

export function readXlsxDrawingIdentity(properties: Element, drawingNamespace: string) {
  return readIdentity(properties, drawingNamespace, drawingIdentity);
}

export function identifyXlsxDrawing(entries: Archive, properties: Element, drawingNamespace: string) {
  writeIdentity(properties, drawingNamespace, drawingIdentity, newXlsxObjectIdentity(entries));
}

export function readXlsxTableIdentity(table: Element) {
  return readIdentity(table, table.name.namespaceUri, tableIdentity);
}

export function identifyXlsxTable(entries: Archive, table: Element) {
  writeIdentity(table, table.name.namespaceUri, tableIdentity, newXlsxObjectIdentity(entries));
}

export function readXlsxConditionalRuleIdentity(rule: Element) {
  return readIdentity(rule, rule.name.namespaceUri, conditionalRuleIdentity);
}

export function writeXlsxConditionalRuleIdentity(rule: Element, identity: string) {
  writeIdentity(rule, rule.name.namespaceUri, conditionalRuleIdentity, identity);
}
