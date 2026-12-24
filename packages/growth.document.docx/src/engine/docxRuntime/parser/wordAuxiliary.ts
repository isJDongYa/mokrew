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
import { type WordAuxiliary } from '../ast/wordPackage.js';
import { optionalField } from '@mokrew/contracts/field-values';
import { characteristicNamespace } from '../ast/propertyValues.js';
import { posix } from 'node:path';
import { mimeOf } from '@mokrew/contracts/mime';
import { readArchiveText } from '@mokrew/document/opc/opc/package';
import { ooxmlContentTypeForPart, parseOoxmlPackageModel } from '@mokrew/document/opc/ooxml/packageModel';
import { OOXML_NAMESPACE, SUPPORTED_DOCX_NAMESPACES } from '@mokrew/document/opc/ooxml/namespaces';
import { processMarkupCompatibility } from '@mokrew/document/opc/ooxml/mce';
import { childOoxmlElements, getOoxmlAttribute, parseOoxmlXml, visitOoxmlElements } from '@mokrew/document/opc/ooxml/xmlAst';
import { docxXmlPartLocations, type DocxArchiveReader, type DocxXmlPart } from '../ast/xmlPart.js';

const { wordprocessingml, strictWordprocessingml, relationshipAttributes, strictRelationshipAttributes } = OOXML_NAMESPACE;
const wordNamespaces = new Set<string>([wordprocessingml, strictWordprocessingml]);
const attachmentRoles=['package','control','oleObject','audio','video','printerSettings'] as const;
const printerType='application/vnd.openxmlformats-officedocument.wordprocessingml.printerSettings';
const characteristicRelations = new Set(['ge', 'le', 'gt', 'lt', 'eq']);
type Span = { start: number; end: number };
type Element = {
  kind: 'element';
  name: { localName: string; namespaceUri: string };
  children: Node[];
};
type Node = Element | { kind: 'text' | 'cdata' | 'processing-instruction' | 'comment' | 'doctype' };
type Document = { children: Node[] };
type Relationship = {
  id: string; type: string; target: string; targetMode: 'Internal' | 'External'; resolvedTarget: string; diagnostic?: string;
};
type RelationshipSet = { sourcePart: string; relationshipPart: string; relationships: readonly Relationship[] };
type ReferenceKind = 'subDocument' | 'frame' | 'hyperlink';
type Reference = {
  id?: string; part: string; sourceSpan?: Span; relationshipPart: string; target?: string; targetMode?: 'External';
};
type Diagnostic = Reference & { kind: ReferenceKind; reason: 'missing-relationship' | 'invalid-relationship' | 'invalid-external-uri' };
type Frame = {
  kind: 'frame'; name?: string; title?: string; size?: string; marginWidth?: string; marginHeight?: string;
  scrollbar?: string; noResize?: boolean; linkedToFile?: boolean; reference?: Reference; description?: Reference;
};
type FrameSet = {
  kind: 'frameset'; title?: string; size?: string; layout: string;
  splitter?: { width?: string; color?: string; noBorder?: boolean; flatBorders?: boolean };
  children: Array<Frame | FrameSet>;
};
const typeSuffix = (relationship: Relationship, role: string) =>
  relationship.type === relationshipAttributes + '/' + role || relationship.type === strictRelationshipAttributes + '/' + role;
const attr = (node: Element | undefined, name: string): string | undefined => getOoxmlAttribute(node, node?.name.namespaceUri, name);
const children = (node: Element, name?: string): Element[] => childOoxmlElements(node, node.name.namespaceUri, name);
const child = (node: Element, name: string): Element | undefined => children(node, name)[0];
const value = (node: Element, name: string) => attr(child(node, name), 'val');
function switchValue(node: Element, name: string): boolean | undefined {
  const property = child(node, name);
  return property && !['false', '0', 'off'].includes(attr(property, 'val') ?? '');
}

export function webSettingsNamespace(owner: string, relationship: string) {
  if (owner === wordprocessingml && relationship === relationshipAttributes + '/webSettings') return owner;
  if (owner === strictWordprocessingml && relationship === strictRelationshipAttributes + '/webSettings') return owner;
  return undefined;
}

export function readWordAuxiliary(entries: DocxArchiveReader, documentPart: string,
  model: ReturnType<typeof parseOoxmlPackageModel>, mainPart?: DocxXmlPart, readXmlPart?: (path: string) => DocxXmlPart) {
  const relationshipSets: readonly RelationshipSet[] = model.relationshipSets;
  const { contentTypes } = model;
  const bySource = new Map(relationshipSets.map(set => [set.sourcePart, set]));
  const main = bySource.get(documentPart)?.relationships ?? [];
  const positions = new WeakMap<Element, Span>();
  const diagnostics: Diagnostic[] = [];

  function reference(part: string, node: Element, kind: ReferenceKind): Reference {
    const set = bySource.get(part);
    const namespace = node.name.namespaceUri === strictWordprocessingml ? strictRelationshipAttributes : relationshipAttributes;
    const id = getOoxmlAttribute(node, namespace, 'id');
    const links = id ? set?.relationships.filter(item => item.id === id) : undefined;
    const linked = links?.length === 1 ? links[0] : undefined;
    const relationshipPart = set?.relationshipPart ?? posix.join(posix.dirname(part), '_rels', posix.basename(part) + '.rels');
    const result: Reference = { ...optionalField('id', id), part, ...optionalField('sourceSpan', positions.get(node)), relationshipPart, ...optionalField('target', linked ? linked.target : undefined) };
    if (!linked) diagnostics.push({ ...result, kind, reason: 'missing-relationship' });
    else if (linked.type !== namespace + '/' + kind || linked.targetMode !== 'External') {
      diagnostics.push({ ...result, kind, reason: 'invalid-relationship' });
    } else if (linked.diagnostic) diagnostics.push({ ...result, kind, reason: 'invalid-external-uri' });
    else result.targetMode = 'External';
    return result;
  }

  function compatible(xml: string | undefined, part: string, native?: DocxXmlPart): Document {
    const locations = native ? docxXmlPartLocations(native) : new WeakMap<Element, Span>();
    const tree = native?.tree ?? parseOoxmlXml(xml ?? '', part, { ...optionalField('locations', locations) });
    return processMarkupCompatibility(tree, SUPPORTED_DOCX_NAMESPACES, {
      onElement(source: Element, projected: Element) {
        const span = locations?.get(source);
        if (span) positions.set(projected, span);
      },
    });
  }

  const subdocuments: Reference[] = [];
  const isSubdocument = (node: Element) => wordNamespaces.has(node.name.namespaceUri) && node.name.localName === 'subDoc';
  const documentXml = mainPart ? undefined : readArchiveText(entries, documentPart);
  let hasSubdocument = documentXml !== undefined && /\bsubDoc[\s/>]/u.test(documentXml);
  if (mainPart) {
    visitOoxmlElements(mainPart.tree, (node: Element) => { hasSubdocument ||= isSubdocument(node); });
  }
  if (hasSubdocument) {
    visitOoxmlElements(compatible(documentXml, documentPart, mainPart), (node: Element) => {
      if (isSubdocument(node)) {
        subdocuments.push(reference(documentPart, node, 'subDocument'));
      }
    });
  }

  function frames(node: Element, part: string): FrameSet {
    const splitter = child(node, 'framesetSplitbar');
    return {
      kind: 'frameset', ...optionalField('title', value(node, 'title')), layout: value(node, 'frameLayout') ?? 'none', ...optionalField('size', value(node, 'sz')),
      ...(splitter && {splitter: { ...optionalField('width', value(splitter, 'w')), ...optionalField('color', value(splitter, 'color')),
        ...optionalField('noBorder', switchValue(splitter, 'noBorder')), ...optionalField('flatBorders', switchValue(splitter, 'flatBorders')) }}),
      children: children(node).flatMap<Frame | FrameSet>(item => {
        if (item.name.localName === 'frameset') return [frames(item, part)];
        if (item.name.localName !== 'frame') return [];
        const source = child(item, 'sourceFileName');
        const description = child(item, 'longDesc');
        return [{
          kind: 'frame', ...optionalField('name', value(item, 'name')), ...optionalField('title', value(item, 'title')), ...optionalField('size', value(item, 'sz')),
          ...optionalField('marginWidth', value(item, 'marW')), ...optionalField('marginHeight', value(item, 'marH')), ...optionalField('scrollbar', value(item, 'scrollbar')),
          ...optionalField('noResize', switchValue(item, 'noResizeAllowed')), ...optionalField('linkedToFile', switchValue(item, 'linkedToFile')),
          ...(source && {reference: reference(part, source, 'frame')}),
          ...(description && {description: reference(part, description, 'hyperlink')}),
        }];
      }),
    };
  }
  const links = main.filter(rel => typeSuffix(rel, 'webSettings'));
  const web = links.length === 1 ? links[0] : undefined;
  let frameset: (FrameSet & { part: string }) | undefined;
  if (web?.targetMode === 'Internal' && entries.has(web.resolvedTarget)
    && ooxmlContentTypeForPart(contentTypes, web.resolvedTarget)
      === 'application/vnd.openxmlformats-officedocument.wordprocessingml.webSettings+xml') {
    const current = entries.peekXmlTree?.(web.resolvedTarget);
    const xml = current ? undefined : readArchiveText(entries, web.resolvedTarget);
    if (current || xml && /\bframeset[\s/>]/u.test(xml)) {
      const settings = compatible(xml, web.resolvedTarget, readXmlPart?.(web.resolvedTarget)).children.find((node): node is Element =>
        node.kind === 'element' && wordNamespaces.has(node.name.namespaceUri) && node.name.localName === 'webSettings');
      const node = settings && child(settings, 'frameset');
      if (node && settings) {
        const mainTree = mainPart?.tree ?? parseOoxmlXml(documentXml ?? '', documentPart);
        const owner = childOoxmlElements(mainTree, undefined, undefined)[0]?.name.namespaceUri;
        if (owner && webSettingsNamespace(owner, web.type) === settings.name.namespaceUri)
          frameset = { part: web.resolvedTarget, ...frames(node, web.resolvedTarget) };
      }
    }
  }

  const characteristics: WordAuxiliary['characteristics'] = [];
  for (const relationship of main) {
    if (relationship.targetMode !== 'Internal' || !typeSuffix(relationship, 'customXml') && !typeSuffix(relationship, 'customXmlData')) continue;
    const part = relationship.resolvedTarget;
    if (!entries.has(part) || ooxmlContentTypeForPart(contentTypes, part) !== 'application/xml') continue;
    let document: Document;
    try {
      const native = entries.peekXmlTree?.(part);
      if (native) document = native;
      else {
        const xml = readArchiveText(entries, part);
        if (!/\badditionalCharacteristics[\s/>]/u.test(xml)) continue;
        document = readXmlPart?.(part).tree ?? parseOoxmlXml(xml, part);
      }
    } catch { continue }
    const root = document.children.find((node): node is Element => node.kind === 'element');
    if (root?.name.localName !== 'additionalCharacteristics' || !characteristicNamespace(root.name.namespaceUri)) continue;
    for (const node of children(root, 'characteristic')) {
      const key: string | undefined = getOoxmlAttribute(node, '', 'name');
      const value: string | undefined = getOoxmlAttribute(node, '', 'val');
      const relation: string | undefined = getOoxmlAttribute(node, '', 'relation');
      if (key !== undefined && value !== undefined && relation && characteristicRelations.has(relation)) {
        characteristics.push({ part, key, value, relation, vocabulary: getOoxmlAttribute(node, '', 'vocabulary') });
      }
    }
  }

  const attachments = relationshipSets.flatMap(set => set.relationships.flatMap(rel => {
    const kind = attachmentRoles.find(role => typeSuffix(rel, role));
    if (!kind) return [];
    const targetPart = rel.targetMode === 'Internal' ? rel.resolvedTarget.split(/[?#]/u, 1)[0] : undefined;
    const contentType: string | undefined = targetPart ? ooxmlContentTypeForPart(contentTypes, targetPart)
      : rel.diagnostic ? undefined : linkedContentType(rel.target);
    // An external suffix is only a display hint. No resource is read,
    // activated or registered for playback while collecting properties.
    const diagnostic = rel.diagnostic ?? (
      !targetPart ? (kind === 'control' || kind === 'printerSettings' ? 'external-internal-part' : undefined)
      : !entries.has(targetPart) ? 'missing-target'
      : !contentType ? 'undeclared-content-type'
      : kind === 'printerSettings' && contentType !== printerType ||
        (kind === 'audio' || kind === 'video') && !contentType.toLowerCase().startsWith(kind + '/')
          ? 'unexpected-content-type' : undefined);
    return [{
      kind, sourcePart: set.sourcePart, relationshipPart: set.relationshipPart, id: rel.id,
      target: rel.target, targetMode: rel.targetMode, targetPart, contentType,
      contentTypeSource: contentType ? targetPart ? 'package' : 'path' : undefined,
      diagnostic,
    }];
  }));
  return { subdocuments, frameset, characteristics, attachments, diagnostics };
}

function linkedContentType(target: string): string | undefined {
  try {
    const uri = new URL(target, 'https://opc.invalid/');
    const type = mimeOf(decodeURIComponent(uri.pathname));
    return type !== 'application/octet-stream' ? type : undefined;
  } catch { return undefined }
}
