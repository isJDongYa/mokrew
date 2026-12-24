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
import { updateOoxmlContentTypes } from '@mokrew/document/opc/ooxml/contentTypes';
import { OOXML_NAMESPACE as ns } from '@mokrew/document/opc/ooxml/namespaces';
import { ooxmlContentTypeForPart, parseOoxmlPackageModel } from '@mokrew/document/opc/ooxml/packageModel';
import { updateOoxmlRelationships } from '@mokrew/document/opc/ooxml/relationships';
import { decodeOoxmlXmlSource, parseOoxmlXml } from '@mokrew/document/opc/ooxml/xmlAst';
import type { DeliveryPolicy } from '../ast/deliveryCopy.js';
import { deletePart } from '../presentation/editorXmlSupport.js';
import { useConventionalPaths } from './conventionalPaths.js';
import { discardUnreferencedPptxAssets } from './mediaResources.js';
import { encodePptxXmlSource } from './opaqueMarkup.js';

type Archive = Map<string, Uint8Array>;
type Element = {
  kind: string;
  name: { namespaceUri: string; localName: string };
  attributes: { name: { namespaceUri: string }; value: string }[];
  children: Element[];
};

// Splice exact node ranges so unrelated vendor markup, prefixes and whitespace
// survive a privacy export, including in parts containing alternate branches.
function stripNodes(entries: Archive, part: string, ids: Set<string>, fields = new Set<string>()) {
  const bytes = entries.get(part);
  if (!bytes) throw new Error('交付副本缺少引用源 ' + part);
  const source = decodeOoxmlXmlSource(bytes);
  const locations = new WeakMap<Element, { start: number; end: number }>();
  const document = parseOoxmlXml(source, part, { locations });
  const edits: { start: number; end: number }[] = [];
  function remove(node: Element, depth: number): boolean {
    const { namespaceUri, localName } = node.name;
    if (depth === 1 && fields.has(localName)) return true;
    const targeted = node.attributes.some(a => ids.has(a.value) &&
      (a.name.namespaceUri === ns.relationshipAttributes || a.name.namespaceUri === ns.strictRelationshipAttributes));
    if (targeted) {
      if ((namespaceUri === ns.drawingml || namespaceUri === ns.strictDrawingml) &&
        ['hlinkClick','hlinkHover','hlinkMouseOver'].includes(localName)) return true;
      if (namespaceUri === 'http://schemas.microsoft.com/office/powerpoint/2018/8/main' && localName === 'commentRel') return true;
      throw new Error('无法安全清除引用 ' + part + ' ' + localName);
    }
    const start = edits.length;
    let retained = false;
    for (const child of node.children) {
      if (child.kind !== 'element') continue;
      if (remove(child, depth + 1)) {
        const location = locations.get(child);
        if (!location) throw new Error('Missing PPTX XML location for removal');
        edits.push(location);
      }
      else retained = true;
    }
    if (!retained && edits.length > start && (namespaceUri === ns.presentationml || namespaceUri === ns.strictPresentationml)
        && (localName === 'extLst' || localName === 'ext')) {
      edits.length = start;
      return true;
    }
    return false;
  }
  for (const root of document.children as Element[]) if (root.kind === 'element' && remove(root, 0)) throw new Error('不能移除文档根节点。');
  if (!edits.length) return;
  const segments: string[] = [];
  let offset = 0;
  for (const { start, end } of edits) {
    segments.push(source.slice(offset, start));
    offset = end;
  }
  segments.push(source.slice(offset));
  entries.set(part, encodePptxXmlSource(segments.join(''), bytes));
}

export function writeDeliveryCopy(entries: Archive, policy: DeliveryPolicy) {
  const model = parseOoxmlPackageModel(entries, { allowUnnamedCustomProperties: true, packIri: true });
  const { relationshipSets, contentTypes } = model;
  const propertyParts: { core?: string; extended?: string } = model.propertyParts;
  const removed = new Set<string>(), assets = new Set<string>();
  for (const part of entries.keys()) {
    const type = ooxmlContentTypeForPart(contentTypes, part) ?? '';
    if (policy.comments && /\.(comments|commentAuthors|authors)\+xml$/iu.test(type) ||
        policy.notes && /\.notesSlide\+xml$/iu.test(type)) removed.add(part);
  }
  for (const set of relationshipSets) {
    const ids = new Set<string>();
    for (const relation of set.relationships) {
      const target = relation.resolvedTarget?.replace(/[?#].*$/u, '');
      if (removed.has(set.sourcePart)) {
        if (target && /\/(?:image|audio|video|media)$/u.test(relation.type)) assets.add(target);
      } else if (target && removed.has(target)) ids.add(relation.id);
      else if (policy.externalLinks && relation.targetMode === 'External') {
        if (!relation.type.endsWith('/hyperlink')) throw new Error('无法移除外部依赖 ' + set.sourcePart);
        ids.add(relation.id);
      }
    }
    if (!ids.size || removed.has(set.sourcePart)) continue;
    if (set.sourcePart) stripNodes(entries, set.sourcePart, ids);
    updateOoxmlRelationships(entries, set.sourcePart, { removeIds: [...ids] });
  }
  for (const part of removed) deletePart(entries, part);
  if (removed.size) updateOoxmlContentTypes(entries, { overrides: Object.fromEntries([...removed].map(p => [p,null])) });
  discardUnreferencedPptxAssets(entries, assets);
  if (policy.personalProperties && propertyParts.core) {
    stripNodes(entries, propertyParts.core, new Set<string>(), new Set(['creator','lastModifiedBy','lastPrinted']));
  }
  const fields = new Set(policy.personalProperties ? ['Company','Manager','HyperlinkBase'] : []);
  if (policy.notes) fields.add('Notes');
  if (policy.hiddenSlides) for (const field of ['Slides','HiddenSlides','HeadingPairs','TitlesOfParts']) fields.add(field);
  if (policy.externalLinks) for (const field of ['HyperlinkBase','HLinks','HyperlinksChanged']) fields.add(field);
  if (fields.size && propertyParts.extended) stripNodes(entries, propertyParts.extended, new Set<string>(), fields);
  if (policy.conventionalPaths && policy.pathChanges) useConventionalPaths(entries, policy.pathChanges);
}
