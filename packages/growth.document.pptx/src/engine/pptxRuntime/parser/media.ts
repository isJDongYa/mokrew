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
import type { DrawingContext } from '../presentation/drawingModel.js';
import { compactPptxFields } from '../ast/dictionary.js';
import type { OoxmlXmlElement } from '@mokrew/document/opc/ooxml/index';
import { OOXML_NAMESPACE } from '@mokrew/document/opc/ooxml/namespaces';
import { ooxmlContentTypeForPart } from '@mokrew/document/opc/ooxml/packageModel';
import { childOoxmlElements, getOoxmlAttribute, visitOoxmlElements } from '@mokrew/document/opc/ooxml/xmlAst';
import { getMimeTypeByPartPath } from '@mokrew/document/opc/projection/pathUtils';
import { parsePptxUniversalTimeOffset } from '../ast/nativeTime.js';
import { pptxMediaPlaybackDefaults } from '../ast/mediaPlayback.js';
import { mediaExtensionSites } from '../ast/drawingExtensionPayload.js';
import { MEDIA_RELATIONSHIP_TYPE, PPTX_MEDIA_TRACK_RELATIONSHIP } from '../presentation/editorConstants.js';

const standardRelationships: readonly string[] = [
  OOXML_NAMESPACE.relationshipAttributes, OOXML_NAMESPACE.strictRelationshipAttributes,
];
const extension = OOXML_NAMESPACE.powerpoint2010;
const mediaFiles = ['audioFile', 'wavAudioFile', 'videoFile', 'quickTimeFile'];

function child(parent: OoxmlXmlElement | undefined, namespace: string, name: string) {
  return parent && childOoxmlElements(parent, namespace, name)[0];
}
function read(node: OoxmlXmlElement | undefined, name: string) {
  return getOoxmlAttribute(node, '', name);
}
function link(node: OoxmlXmlElement | undefined, name: string) {
  return node?.attributes.find(({ name: key }) => key.localName === name
    && standardRelationships.includes(key.namespaceUri))?.value;
}
function compact<T extends Record<string, unknown>>(fields: T) {
  return Object.freeze(compactPptxFields(fields));
}
function blobRelationship(node: OoxmlXmlElement | undefined) {
  // CT_Media and CT_Track give r:link precedence when both attributes exist.
  return link(node, 'link') ?? link(node, 'embed');
}

function readSource(context: DrawingContext, relationshipId: string | undefined, expectedKinds: string[], allowMediaExtension = false) {
  if (!relationshipId) return;
  const relation = context.relationshipMap.get(relationshipId);
  if (!relation || !expectedKinds.some(kind => standardRelationships.some(namespace => relation.type === namespace + '/' + kind))
      && !(allowMediaExtension && relation.type === MEDIA_RELATIONSHIP_TYPE)) return undefined;
  if (relation.targetMode === 'External') return { externalSource: relation.target, relationshipId };
  const part = relation.resolvedTarget;
  if (!part || !context.entries.has(part)) return undefined;
  const mimeType = ooxmlContentTypeForPart(context.packageModel.contentTypes, part) ?? getMimeTypeByPartPath(part);
  return { part, mimeType, relationshipId };
}

function readCaptions(tracks: OoxmlXmlElement | undefined, context: DrawingContext) {
  const ns = OOXML_NAMESPACE.powerpoint2017MediaTracks;
  const list = child(tracks, ns, 'trackLst');
  if (!tracks) return undefined;
  return Object.freeze((list ? childOoxmlElements(list, ns, 'track') : []).map(track => {
    const relationshipId = blobRelationship(track);
    const relation = relationshipId ? context.relationshipMap.get(relationshipId) : undefined;
    const recognized = relation?.type === PPTX_MEDIA_TRACK_RELATIONSHIP;
    const part = recognized && relation.targetMode === 'Internal' && context.entries.has(relation.resolvedTarget)
      ? relation.resolvedTarget : undefined;
    const contentType = part && (ooxmlContentTypeForPart(context.packageModel.contentTypes, part) ?? getMimeTypeByPartPath(part));
    return compact({
      id: read(track, 'id'), label: read(track, 'label'), language: read(track, 'lang'),
      relationshipId, displayLocation: read(tracks, 'displayLoc'),
      resourceId: part && contentType === 'text/vtt' ? context.addResource(part, contentType) : undefined,
      externalSource: recognized && relation.targetMode === 'External' ? relation.target : undefined,
    });
  }));
}

export function parsePptxMediaPicture(picture: OoxmlXmlElement, blip: OoxmlXmlElement | undefined, context: DrawingContext) {
  const pml = picture.name.namespaceUri;
  const drawing = pml === OOXML_NAMESPACE.strictPresentationml ? OOXML_NAMESPACE.strictDrawingml : OOXML_NAMESPACE.drawingml;
  const { nonVisual, media, narration, tracks } = mediaExtensionSites(picture);
  const authored = nonVisual && childOoxmlElements(nonVisual, drawing).find(node => mediaFiles.includes(node.name.localName));
  if (!authored && !media) return undefined;

  const legacyId = blobRelationship(authored);
  const mediaExtensionRelationshipId = blobRelationship(media);
  const explicitType = authored?.name.localName.toLowerCase().includes('audio') ? 'audio' : authored ? 'video' : undefined;
  const kinds = explicitType ? [explicitType] : ['audio', 'video'];
  const legacy = readSource(context, legacyId, kinds, true);
  const modern = readSource(context, mediaExtensionRelationshipId, kinds, true);
  const sameSource = modern && legacy && (modern.part ? modern.part === legacy.part : modern.externalSource === legacy.externalSource);
  const active = sameSource ? legacy : modern ?? legacy;
  const type = explicitType ?? (active?.mimeType?.startsWith('audio/')
    || active && context.relationshipMap.get(active.relationshipId)?.type.endsWith('/audio') ? 'audio' : 'video');
  const relationshipId = legacyId ?? mediaExtensionRelationshipId;
  const posterRelationshipId = link(blip, 'embed') ?? link(blip, 'link');
  const poster = readSource(context, posterRelationshipId, ['image']);
  const trim = child(media, extension, 'trim');
  const fade = child(media, extension, 'fade');
  const marks = child(media, extension, 'bmkLst');
  return compact({
    type,
    relationshipId,
    shapeNarration: type === 'audio' && narration ? boolean(read(narration, 'val'), false) : undefined,
    mediaLegacyRelationshipId: legacyId,
    mediaExtensionRelationshipId,
    activeMediaRelationshipId: active?.relationshipId !== relationshipId ? active?.relationshipId : undefined,
    resourceId: active?.part ? context.addResource(active.part, active.mimeType) : undefined,
    externalSource: active?.externalSource,
    mimeType: active?.mimeType,
    posterRelationshipId,
    posterResourceId: poster?.part ? context.addResource(poster.part, poster.mimeType) : undefined,
    posterExternalSource: poster?.externalSource,
    posterMimeType: poster?.mimeType,
    mediaFade: fade ? Object.freeze({
      inMs: parsePptxUniversalTimeOffset(read(fade, 'in')) ?? 0,
      outMs: parsePptxUniversalTimeOffset(read(fade, 'out')) ?? 0,
    }) : undefined,
    mediaTrim: trim ? Object.freeze({
      startMs: parsePptxUniversalTimeOffset(read(trim, 'st')) ?? 0,
      endMs: parsePptxUniversalTimeOffset(read(trim, 'end')) ?? 0,
    }) : undefined,
    mediaBookmarks: media ? Object.freeze((marks ? childOoxmlElements(marks, extension, 'bmk') : []).map(mark => Object.freeze({
      name: read(mark, 'name') ?? '', timeMs: parsePptxUniversalTimeOffset(read(mark, 'time')) ?? 0,
    }))) : undefined,
    mediaCaptions: readCaptions(tracks, context),
  });
}

function unsigned(value: string | undefined) {
  if (!/^\d+$/u.test(value ?? '')) return undefined;
  const numeric = Number(value);
  return Number.isSafeInteger(numeric) ? numeric : undefined;
}
function boolean(value: string | undefined, fallback: boolean) {
  return value === undefined ? fallback : ['1', 'true'].includes(value);
}
function volumePercentage(value: string | undefined, fallback: number) {
  if (value === undefined) return fallback;
  const parsed = value.endsWith('%') ? Number(value.slice(0, -1)) : Number(value) / 1000;
  return Number.isFinite(parsed) ? Math.max(0, Math.min(100, Math.round(parsed * 1000) / 1000)) : fallback;
}

export function parsePptxMediaPlayback(timing: OoxmlXmlElement | undefined) {
  const output = new Map<string, import('../ast/mediaPlayback.js').MediaPlayback>();
  if (!timing) return output;
  const pml = timing.name.namespaceUri;
  visitOoxmlElements(timing, node => {
    const kind = node.name.localName;
    if (node.name.namespaceUri !== pml || !['audio', 'video'].includes(kind)) return;
    const common = child(node, pml, 'cMediaNode');
    const target = child(child(common, pml, 'tgtEl'), pml, 'spTgt');
    const shapeId = read(target, 'spid');
    if (!shapeId || output.has(shapeId)) return;
    const timeNode = child(common, pml, 'cTn');
    const count = read(timeNode, 'repeatCount');
    const duration = read(timeNode, 'repeatDur');
    const repeatThousands = unsigned(count);
    const startList = child(timeNode, pml, 'stCondLst');
    const starts = startList ? childOoxmlElements(startList, pml, 'cond') : [];
    const start = starts.length === 1 ? starts[0] : undefined;
    const delay = unsigned(read(start, 'delay'));
    const startTarget = child(child(start, pml, 'tgtEl'), pml, 'spTgt');
    const canStartOnLoad = start && !read(start, 'evt') && !childOoxmlElements(start).length && delay !== undefined;
    const startsOnClick = read(start, 'evt') === 'onClick' && read(startTarget, 'spid') === shapeId;
    const defaults = pptxMediaPlaybackDefaults(kind);
    output.set(shapeId, compact({
      ...defaults,
      volume: volumePercentage(read(common, 'vol'), defaults.volume),
      muted: boolean(read(common, 'mute'), defaults.muted),
      playAcrossSlides: unsigned(read(common, 'numSld')) ?? defaults.playAcrossSlides,
      showWhenStopped: boolean(read(common, 'showWhenStopped'), defaults.showWhenStopped),
      loop: count === 'indefinite' || duration === 'indefinite',
      repeatTimes: repeatThousands === undefined ? undefined : repeatThousands / 1000,
      repeatCountIndefinite: count === 'indefinite' ? true : undefined,
      repeatDurationMs: unsigned(duration),
      repeatDurationIndefinite: duration === 'indefinite' ? true : undefined,
      rewind: read(timeNode, 'fill') === 'remove',
      autoplay: canStartOnLoad ? true : startsOnClick ? false : undefined,
      startDelayMs: canStartOnLoad ? delay : undefined,
      ...(kind === 'video' ? { fullScreen: boolean(read(node, 'fullScrn'), 'fullScreen' in defaults && defaults.fullScreen) }
        : { narration: boolean(read(node, 'isNarration'), 'narration' in defaults && defaults.narration) }),
    }));
  });
  return output;
}
