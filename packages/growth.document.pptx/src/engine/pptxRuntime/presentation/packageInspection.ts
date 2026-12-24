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
import { readOoxmlArchive } from '@mokrew/document/opc/opc/package';
import { inspectOoxmlDigitalSignatures } from '@mokrew/document/opc/ooxml/digitalSignatures';
import { processMarkupCompatibility } from '@mokrew/document/opc/ooxml/mce';
import { OOXML_NAMESPACE, SUPPORTED_PPTX_NAMESPACES } from '@mokrew/document/opc/ooxml/namespaces';
import { ooxmlContentTypeForPart } from '@mokrew/document/opc/ooxml/packageModel';
import { decodeOoxmlXmlSource, parseOoxmlXml } from '@mokrew/document/opc/ooxml/xmlAst';
import { inspectPptxRelationshipRules } from './relationshipPolicy.js';
import { pptxThumbnails } from './thumbnails.js';
import { pptxSchemaReport } from './schemaReport.js';
import { inspectPptxPackage } from './package.js';
import { inspectPresentationXmlSource } from './sourceInspection.js';

type Entries = ReadonlyMap<string, Uint8Array>;
type Detail = string | number | boolean | undefined;
type Row = { key: string; detail: Record<string, Detail> };
export type PhysicalEntry = {
  name: string; part: string; compression: number; compressedBytes: number; bytes: number; crc32: number;
  piece?: number; last?: boolean;
};
type Attribute = { name: { namespaceUri: string; qualifiedName: string }; value: string };
type XmlElement = { name: { namespaceUri: string; qualifiedName: string }; attributes: Attribute[] };
type Branches = {
  choices: { requires: { prefix: string; namespace?: string }[]; supported: boolean }[];
  selected: number | 'fallback' | null;
};
type Relationship = { id: string; type: string; targetMode: string; target: string; resolvedTarget: string; diagnostic?: string };
type SignatureReference = { part?: string; uri?: string; status: string; transforms: (string | undefined)[]; selectedIds?: (string | undefined)[]; selectedTypes?: (string | undefined)[] };
type SignatureCertificate = { part: string; validation: string; subject?: string; issuer?: string; fingerprint?: string };
type Signature = {
  part?: unknown; origin?: string; status: string; signingTime?: string; timeFormat?: string; reason?: string;
  coverage?: SignatureReference[]; certificates?: SignatureCertificate[];
};
const sections = ['overview', 'parts', 'relationships', 'zip', 'compatibility', 'source-elements', 'source-attributes', 'signatures', 'relationship-rules'] as const;
type Section = typeof sections[number];
const pageSize = 40;
const vmlDrawingContentType = 'application/vnd.openxmlformats-officedocument.vmldrawing';

function inspectCompatibility(bytes: Uint8Array, part: string): Row[] {
  const rows: Row[] = [];
  const locations = new WeakMap<XmlElement, { start: number; end: number }>();
  const document = parseOoxmlXml(decodeOoxmlXmlSource(bytes), part, { locations });
  const record = (key: string, node: XmlElement, detail: Row['detail']) => rows.push({
    key, detail: { ...detail, part, position: locations.get(node)?.start },
  });
  try {
    processMarkupCompatibility(document, SUPPORTED_PPTX_NAMESPACES, {
      validateOrder: true,
      onScope(node: XmlElement, scope: ReadonlyMap<string, string>) {
        for (const attribute of node.attributes) {
          if (attribute.name.namespaceUri !== OOXML_NAMESPACE.markupCompatibility) continue;
          const prefixes = attribute.value.trim().split(/\s+/u).map(value => value.split(':', 1)[0]).filter(prefix => prefix !== undefined).filter(Boolean);
          const bindings = [...new Set(prefixes)].map(prefix => prefix + ' = ' + (scope.get(prefix) ?? '')).join('\n');
          record(attribute.name.qualifiedName, node, { kind: 'directive', value: attribute.value, bindings });
        }
      },
      onElement(original: XmlElement, projected: XmlElement) {
        for (const attribute of original.attributes) {
          if (projected.attributes.some(value => value.name.qualifiedName === attribute.name.qualifiedName)) continue;
          record(attribute.name.qualifiedName, original, { kind: 'ignored-attribute', value: attribute.value });
        }
      },
      onUnknown(kind: string, name: XmlElement['name'], node: XmlElement, attribute?: Attribute) {
        record(name.qualifiedName, node, { kind: 'unknown-' + kind, namespace: name.namespaceUri, value: attribute?.value });
      },
      onPreserve(node: XmlElement, attribute?: Attribute) {
        const name = attribute?.name ?? node.name;
        record(name.qualifiedName, node, { kind: 'preserved', namespace: name.namespaceUri, value: attribute?.value });
      },
      onAlternate({ choices, selected }: Branches, node: XmlElement) {
        record(node.name.qualifiedName, node, { kind: 'alternate', selected: selected === null ? 'none'
          : selected === 'fallback' ? 'fallback' : `choice ${selected + 1}` });
        for (const [index, choice] of choices.entries()) {
          record(`Choice ${index + 1}`, node, { kind: 'choice', requires: choice.requires.map(value => value.prefix).join(' '),
            bindings: choice.requires.map(value => value.prefix + ' = ' + (value.namespace ?? '')).join('\n'),
            supported: choice.supported, selected: selected === index });
        }
      },
    });
  } catch (error) {
    rows.push({ key: part, detail: { kind: 'diagnostic', message: error instanceof Error ? error.message : String(error) } });
  }
  return rows;
}

export function inspectPptxSourceEntries(entries: Entries, sourceName: string, physical: readonly PhysicalEntry[],
  request: Record<string, unknown>, signal?: AbortSignal, coverReplaced = false) {
  signal?.throwIfAborted();
  const inspection = inspectPptxPackage(entries);
  const { packageModel, profile, parts, identity, contentType } = inspection;
  const main = parts.presentation;
  const requested = request.section ?? 'overview';
  if (typeof requested !== 'string' || !sections.includes(requested as Section)) throw new Error('未知的演示文稿封装视图。');
  const section = requested as Section;
  const path = typeof request.part === 'string' ? request.part : main;
  const contentTypeFor = (part: string) => ooxmlContentTypeForPart(packageModel.contentTypes, part) as string | undefined;
  const sourceView = section === 'source-elements' || section === 'source-attributes';
  const xmlParts = section === 'compatibility' || sourceView ? [...entries.keys()].filter(part => {
    const contentType = contentTypeFor(part)?.toLowerCase() ?? '';
    return /\.(?:xml|rels|vml)$/iu.test(part) || /(?:\+|\/)xml$/u.test(contentType) || contentType === vmlDrawingContentType;
  }).sort() : [];
  const query = typeof request.query === 'string'
    ? (sourceView ? request.query : request.query.slice(0, 512)).trim() : '';
  const offset = typeof request.offset === 'number' && Number.isSafeInteger(request.offset) ? Math.max(0, request.offset) : 0;
  if (sourceView) {
    const bytes = entries.get(path);
    if (!bytes || !xmlParts.includes(path)) throw new Error('请选择当前演示文稿中的 XML 部件。');
    return { section, part: path, xmlParts, offset, pageSize,
      ...inspectPresentationXmlSource(bytes, path, section, query, offset, pageSize,
        { raw: request.sourceRawOffset, decoded: request.sourceValueOffset }, signal) };
  }
  let rows: Row[] = [];
  if (section === 'overview') {
    const thumbnails = pptxThumbnails(entries,packageModel);
    const root = thumbnails.filter(ref=>!ref.source);
    const active = root.filter(ref=>ref.partPath && entries.has(ref.partPath));
    const extension = /\.([^.]+)$/u.exec(sourceName)?.[1]?.toLowerCase();
    rows = [{ key: main, detail: { identity, family: profile.conformance, contentType, partCount: entries.size,
      slideCount: parts.slides.length, signatureCount: packageModel.specialParts.signatures.length,
      thumbnail: active.map(ref=>ref.partPath).join('\n'),
      thumbnailType: active.map(ref=>ref.contentType).join('\n'), thumbnailCount: root.length,
      partThumbnailCount: thumbnails.length-root.length, thumbnailProblems: thumbnails.reduce((n,ref)=>n+ref.problems.length,0),
      thumbnailPolicy: active.length ? 'thumbnail-preserve' : 'thumbnail-no-create',
      ...(active.length ? { thumbnailRefreshed: false, coverReplaced } : {}),
      mismatch: extension !== identity ? extension : undefined } }];
    for (const [key, value] of Object.entries(packageModel.properties.core)) {
      if (typeof value === 'string' || typeof value === 'number') rows.push({ key, detail: { value } });
    }
  } else if (section === 'relationship-rules') {
    rows = inspectPptxRelationshipRules(entries,packageModel,signal);
  } else if (section === 'parts') {
    rows = [...entries].map(([key, bytes]) => ({ key, detail: { contentType: contentTypeFor(key), bytes: bytes.byteLength } }));
  } else if (section === 'relationships') {
    const previews = new Map(pptxThumbnails(entries,packageModel).map(ref=>[ref.link,ref]));
    rows = packageModel.relationshipSets.flatMap(set => set.relationships.map((relationship: Relationship) => ({
      key: relationship.id, detail: { part: set.relationshipPart, source: set.sourcePart || '/', type: relationship.type,
        mode: relationship.targetMode, target: relationship.target, resolvedTarget: relationship.resolvedTarget,
        diagnostic: relationship.diagnostic,
        ...(previews.has(relationship) ? { thumbnailType: previews.get(relationship)?.contentType,
          thumbnailProblems: previews.get(relationship)?.problems.length } : {}) },
    })));
  } else if (section === 'zip') {
    rows = physical.map(({ name, ...detail }) => ({ key: name, detail }));
  } else if (section === 'compatibility') {
    const bytes = entries.get(path);
    if (!bytes || !xmlParts.includes(path)) throw new Error('请选择当前演示文稿中的 XML 部件。');
    rows = inspectCompatibility(bytes, path);
  } else {
    const signatures = inspectOoxmlDigitalSignatures(entries, packageModel as Parameters<typeof inspectOoxmlDigitalSignatures>[1]);
    rows = signatures.signatures.flatMap((signature: Signature) => [
      { key: typeof signature.part === 'string' ? signature.part : signature.origin ?? '', detail: {
        origin: signature.origin, status: signature.status,
        signingTime: signature.signingTime, timeFormat: signature.timeFormat, message: signature.reason } },
      ...((signature.coverage ?? []).map(reference => ({ key: reference.part ?? reference.uri ?? '', detail: {
        uri: reference.uri, status: reference.status, transforms: reference.transforms.join('\n'),
        selectedIds: reference.selectedIds?.join(' '), selectedTypes: reference.selectedTypes?.join('\n'),
      } }))),
      ...((signature.certificates ?? []).map(certificate => ({ key: certificate.part, detail: {
        status: certificate.validation, subject: certificate.subject, issuer: certificate.issuer, fingerprint: certificate.fingerprint,
      } }))),
    ]);
  }
  const plainQuery = query.toLowerCase();
  const filtered = rows.filter(row => {
    signal?.throwIfAborted();
    return !plainQuery || [row.key, ...Object.values(row.detail)].some(value => String(value ?? '').toLowerCase().includes(plainQuery));
  });
  return { section, part: path, xmlParts, rows: filtered.slice(offset, offset + pageSize), total: filtered.length, offset, pageSize };
}

export async function validatePptxSchema(source: Entries | Uint8Array, request: Record<string, unknown>, signal?: AbortSignal, original?: Entries) {
  signal?.throwIfAborted();
  const entries = source instanceof Uint8Array ? readOoxmlArchive(source, { packIri: true }) : source;
  const inspection = inspectPptxPackage(entries);
  const target = typeof request.part === 'string' ? request.part : undefined;
  if (target && !entries.has(target)) throw new Error('请选择当前演示文稿中的 XML 部件。');
  return pptxSchemaReport(entries, inspection.packageModel as Parameters<typeof pptxSchemaReport>[1], inspection.profile.conformance, request, signal, original);
}
