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
import { readArchiveText } from '@mokrew/document/opc/opc/package';
import { ooxmlContentTypeForPart } from '@mokrew/document/opc/ooxml/packageModel';
import {
  childOoxmlElements, firstOoxmlElement, getOoxmlAttribute, parseOoxmlXml,
} from '@mokrew/document/opc/ooxml/xmlAst';
import { pptxRelationshipsFor } from './package.js';

type Entries = ReadonlyMap<string, Uint8Array>;
type Profile = Readonly<{ presentationml: string; relationshipAttributes: string; documentRelationships: string }>;
type PackageModel = Parameters<typeof pptxRelationshipsFor>[0];
type XmlElement = NonNullable<ReturnType<typeof firstOoxmlElement>>;
type Relationship = Readonly<{ id: string; type: string; targetMode: string; target: string; resolvedTarget?: string }>;

function root(entries: Entries, partPath: string | undefined, namespace: string, name: string) {
  if (!partPath || !entries.has(partPath)) return undefined;
  try {
    const document = parseOoxmlXml(readArchiveText(entries, partPath), partPath);
    return firstOoxmlElement(document, namespace, name);
  } catch {
    return undefined;
  }
}

function describeLink(relation: Relationship) {
  return Object.freeze({
    relationshipId: relation.id,
    targetMode: relation.targetMode,
    target: relation.target,
    ...(relation.targetMode === 'Internal' ? { partPath: relation.resolvedTarget } : {}),
  });
}

export function readPptxAttachedMetadata(
  entries: Entries, packageModel: PackageModel, profile: Profile,
  ownerPart: string, owner: XmlElement | undefined, commonSlide?: XmlElement,
) {
  const relationships: readonly Relationship[] = pptxRelationshipsFor(packageModel, ownerPart);
  const p = profile.presentationml;
  const ownerData = commonSlide ?? owner;
  const customerData = ownerData && firstOoxmlElement(ownerData, p, 'custDataLst');
  const declarations = new Set([
    ...(customerData ? childOoxmlElements(customerData, p, 'custData') : []),
    ...(customerData ? childOoxmlElements(customerData, p, 'tags') : []),
    ...(owner ? childOoxmlElements(owner, p, 'smartTags') : []),
    ...(commonSlide ? childOoxmlElements(commonSlide, p, 'tags') : []),
  ].map(node => getOoxmlAttribute(node, profile.relationshipAttributes, 'id')).filter(Boolean));
  const tags = relationships.filter(relation =>
    relation.type === profile.documentRelationships + '/tags' && relation.targetMode === 'Internal').map(relation => {
    const list = root(entries, relation.resolvedTarget, p, 'tagLst');
    const items = (list ? childOoxmlElements(list, p, 'tag') : []).map((tag: XmlElement) => Object.freeze({
      name: getOoxmlAttribute(tag, '', 'name') ?? '',
      value: getOoxmlAttribute(tag, '', 'val') ?? '',
    }));
    return Object.freeze({ ...describeLink(relation), declared: declarations.has(relation.id), readable: Boolean(list), items: Object.freeze(items) });
  });
  const tagged = new Set(tags.map(tag => tag.relationshipId));
  const attachments = relationships.filter(relation => declarations.has(relation.id) && !tagged.has(relation.id))
    .map(relation => Object.freeze({
      ...describeLink(relation), type: relation.type,
      ...(relation.resolvedTarget ? {
        bytes: entries.get(relation.resolvedTarget)?.byteLength,
        contentType: ooxmlContentTypeForPart(packageModel.contentTypes, relation.resolvedTarget),
      } : {}),
    }));
  const sync = relationships.find(relation => relation.type === profile.documentRelationships + '/slideUpdateInfo'
    && relation.targetMode === 'Internal');
  const syncNode = root(entries, sync?.resolvedTarget, p, 'sldSyncPr');
  const server = sync?.resolvedTarget ? (pptxRelationshipsFor(packageModel, sync.resolvedTarget) as Relationship[]).find(relation =>
    relation.type === profile.documentRelationships + '/slideUpdateUrl' && relation.targetMode === 'External') : undefined;
  return tags.length || attachments.length || sync ? Object.freeze({
    ...(tags.length ? { tags: Object.freeze(tags) } : {}),
    ...(attachments.length ? { attachments: Object.freeze(attachments) } : {}),
    ...(sync ? {
      slideSync: Object.freeze({
        ...describeLink(sync),
        readable: Boolean(syncNode),
        serverSlideId: getOoxmlAttribute(syncNode, '', 'serverSldId'),
        serverModifiedAt: getOoxmlAttribute(syncNode, '', 'serverSldModifiedTime'),
        clientInsertedAt: getOoxmlAttribute(syncNode, '', 'clientInsertedTime'),
        ...(server ? { server: describeLink(server) } : {}),
      }),
    } : {}),
  }) : undefined;
}

export function readPptxHtmlPublication(packageModel: PackageModel, profile: Profile, partPath: string,
  settingsRoot: XmlElement | undefined) {
  const declaration = settingsRoot && firstOoxmlElement(settingsRoot, profile.presentationml, 'htmlPubPr');
  if (!declaration) return undefined;
  const id = getOoxmlAttribute(declaration, profile.relationshipAttributes, 'id');
  const relationship = (pptxRelationshipsFor(packageModel, partPath) as Relationship[]).find(relation =>
    relation.id === id && relation.type === profile.documentRelationships + '/htmlPubSaveAs' && relation.targetMode === 'External');
  return Object.freeze({
    partPath,
    title: getOoxmlAttribute(declaration, '', 'title') ?? '',
    outputProfile: getOoxmlAttribute(declaration, '', 'target'),
    showSpeakerNotes: legacyBoolean(declaration, 'showSpeakerNotes', true),
    relationshipId: id,
    ...(relationship ? { location: describeLink(relationship) } : {}),
  });
}

export function readPptxLegacyWebProperties(profile: Profile, settingsRoot: XmlElement | undefined) {
  const web = settingsRoot && firstOoxmlElement(settingsRoot, profile.presentationml, 'webPr');
  if (!web) return undefined;
  return Object.freeze({
    showAnimation: legacyBoolean(web, 'showAnimation', false),
    resizeGraphics: legacyBoolean(web, 'resizeGraphics', true),
    allowPng: legacyBoolean(web, 'allowPng', false),
    relyOnVml: legacyBoolean(web, 'relyOnVml', false),
    organizeInFolders: legacyBoolean(web, 'organizeInFolders', true),
    useLongFilenames: legacyBoolean(web, 'useLongFilenames', true),
    imageSize: getOoxmlAttribute(web, '', 'imgSz') ?? '800x600',
    encoding: getOoxmlAttribute(web, '', 'encoding') ?? '',
    controlColor: getOoxmlAttribute(web, '', 'clr') ?? 'whiteTextOnBlack',
  });
}

function legacyBoolean(element: XmlElement, attribute: string, fallback: boolean) {
  const value = getOoxmlAttribute(element, '', attribute);
  return value === undefined ? fallback : value === '1' || value === 'true';
}
