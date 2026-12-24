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
import { omitUndefined, optionalField, isList, itemAt } from '@mokrew/contracts/field-values';
import type { PresentationDrawing, PresentationEdit, PresentationSlide, PresentationSnapshot } from '../presentationTypes.js';
import { localPptxFileAction } from '../ast/drawingAction.js';
import { randomUUID } from 'node:crypto';
import { posix } from 'node:path';
import { createNodeMeta } from '@mokrew/document/metadata/metadata';
import { sha256Hex } from '@mokrew/document/metadata/sha256';
import { pptxMediaPlaybackDefaults } from '../ast/mediaPlayback.js';
import { withPptxMediaTiming } from './interactiveAnimations.js';
import { AUDIO_FORMATS, IMAGE_FORMATS, VIDEO_FORMATS } from '../presentation/editorConstants.js';
import { audioBytes, imageBytes, videoBytes } from '../presentation/editorSlideLifecycle.js';
import { nonemptyString, string } from '../presentation/editorXmlSupport.js';
import { pptxContentPlacement, putPptxContentDrawing, withoutPptxPlaceholderShapeEdits, withPptxContentPlaceholder } from './placeholderContent.js';

const actions = Object.freeze({
  'presentation.addAudio': { mediaType: 'audio', type: 'insert' },
  'presentation.addVideo': { mediaType: 'video', type: 'insert' },
  'presentation.replaceAudio': { mediaType: 'audio', type: 'source' },
  'presentation.replaceVideo': { mediaType: 'video', type: 'source' },
  'presentation.setMediaPoster': { type: 'poster', mediaType: undefined },
  'presentation.deleteMediaCaption': { mediaType: 'video', type: 'track' },
  'presentation.moveMediaCaption': { mediaType: 'video', type: 'track' },
  'presentation.addMediaCaption': { mediaType: 'video', type: 'caption' },
} as const);
const crop = Object.freeze({ left: 0, top: 0, right: 0, bottom: 0 });
export const isPptxMediaResourceEdit = (kind: string): kind is keyof typeof actions => Object.hasOwn(actions, kind);

export function editPptxMediaResource(ast: PresentationSnapshot, command: PresentationEdit) {
  if (!command.kind || !isPptxMediaResourceEdit(command.kind)) throw new Error('Unknown PPTX media command');
  const action = actions[command.kind];
  const index = ast.presentation.slides.findIndex((slide: PresentationSlide) => slide.id === command.slideId);
  if (index < 0) throw new Error(`PPTX slide was not found: ${command.slideId}`);
  const slide = itemAt(ast.presentation.slides, index);
  const inserted = action.type === 'insert';
  const placement = inserted ? pptxContentPlacement(ast, slide, command, action.mediaType) : undefined;
  const placeholder = placement?.placeholder;
  const current: PresentationDrawing | undefined = inserted && placement ? withPptxContentPlaceholder(newMediaShape(command, action.mediaType, placement), placement)
    : findShape(slide.elements, command.shapeId);
  if (!current) throw new Error(`PPTX shape was not found: ${command.shapeId}`);
  if (!['audio', 'video'].includes(current.type) || action.mediaType && current.type !== action.mediaType) {
    throw new TypeError(`PPTX shape is not ${action.mediaType ?? 'audio or video'}: ${current.id}`);
  }
  const sourceInfo = ast.mediaSourcesBySlide?.[slide.id];
  const pending = ast.mediaResourceChanges?.[slide.id]?.[current.id] ?? {};
  const occupied = usedRelationshipIds(ast, slide, sourceInfo);
  const group = action.type === 'insert' || action.type === 'source'
    ? editSource(ast, slide, current, pending, command, occupied, sourceInfo, inserted)
    : action.type === 'poster' ? editPoster(ast, slide, current, command.poster, occupied)
      : action.type === 'track' ? editTrackOrder(current, pending, command)
        : editCaption(ast, slide, current, pending, command, occupied);
  if (!group) return undefined;

  const { field, change } = group;
  const properties = group.properties;
  const after = group.field === 'resourceId' ? group.properties.resourceId
    : group.field === 'externalSource' ? group.properties.externalSource
      : group.field === 'posterResourceId' ? group.properties.posterResourceId
        : group.properties.mediaCaptions;
  const asset = 'asset' in group ? group.asset : undefined;
  const nodeId = `pptx:shape:${slide.id}:${current.id}`;
  const meta = createNodeMeta({ ...ast.meta, dirtyState: 'modified' });
  const targetMeta = createNodeMeta({
    nodeId, ...current.meta, dirtyState: inserted || current.meta?.dirtyState === 'created' ? 'created' : 'modified',
  });
  const elements = placement ? putPptxContentDrawing(slide.elements, Object.freeze(omitUndefined({ ...current, ...properties, meta: targetMeta })), placement)
    : editElementList(slide.elements, current.id, properties, targetMeta);
  const direct = placement ? putPptxContentDrawing(slide.directElements ?? slide.elements, Object.freeze(omitUndefined({ ...current, ...properties })), placement)
    : editElementList(slide.directElements ?? slide.elements, current.id, properties);
  const slides = [...ast.presentation.slides];
  slides[index] = Object.freeze({ ...slide, elements, directElements: direct });
  const changes = Object.freeze(omitUndefined({ ...pending, ...change, ...(inserted ? { inserted: slide.elements.length } : {}),
    ...(placeholder ? { placeholder } : {}) }));
  const mediaResourceChanges = Object.freeze({
    ...ast.mediaResourceChanges,
    [slide.id]: Object.freeze({ ...ast.mediaResourceChanges?.[slide.id], [current.id]: changes }),
  });
  const changedNodeIds = Object.freeze(inserted ? [`pptx:slide:${slide.id}`, nodeId] : [nodeId]);
  const preserved = withoutPptxPlaceholderShapeEdits(ast, slide.id, placement);
  const dirtyFields = preserved.dirtyFields ?? ast.dirtyFields;
  const result = Object.freeze({
    ast: Object.freeze({
      ...ast, ...preserved, meta,
      presentation: Object.freeze({ ...ast.presentation, meta, slides: Object.freeze(slides) }),
      dirtyNodeIds: Object.freeze([...new Set([...ast.dirtyNodeIds, ...changedNodeIds])]),
      dirtyFields: Object.freeze({
        ...dirtyFields, [nodeId]: Object.freeze([...new Set([...(dirtyFields[nodeId] ?? []), 'mediaResources'])]),
      }),
      mediaResourceChanges,
      ...(inserted ? { shapeStructureEdits: Object.freeze([...ast.shapeStructureEdits, Object.freeze({
        kind: 'insertMedia', slideId: slide.id, shapeId: current.id,
      })]) } : {}),
      ...(asset ? {
        mediaAssets: Object.freeze({ ...ast.mediaAssets, [asset.path]: asset.content }),
        resourcePaths: Object.freeze([...new Set([...ast.resourcePaths, asset.path])].sort()),
        resourceMimeTypes: Object.freeze({ ...ast.resourceMimeTypes, [asset.path]: asset.content.mimeType }),
      } : {}),
    }),
    changed: true,
    changedNodeIds,
    structuralChanges: Object.freeze([Object.freeze(placeholder
      ? { kind: 'property', nodeId, property: 'type', before: 'shape', after: current.type }
      : inserted
      ? { kind: 'insert', nodeId, parentNodeId: changedNodeIds[0], position: slide.elements.length }
      : { kind: 'property', nodeId, property: field, before: current[field], after })]),
    inverse: Object.freeze(inserted && !placeholder ? { kind: 'presentation.deleteShape', slideId: slide.id, shapeId: current.id }
      : { kind: 'pptx.internal.restore', commandKind: command.kind }),
  });
  return inserted ? withPptxMediaTiming(result, slide.id, current.id) : result;
}

function newMediaShape(command: PresentationEdit, type: string, { id, bounds }: ReturnType<typeof pptxContentPlacement>) {
  return Object.freeze({
    id,
    type,
    playback: pptxMediaPlaybackDefaults(type),
    name: nonemptyString(command.name, 'name'),
    ...(command.alt ? { description: string(command.alt, 'alt') } : {}),
    bounds,
    transformExplicit: true,
    locks: Object.freeze({ noChangeAspect: true }),
    crop,
  });
}

function editSource(ast: PresentationSnapshot, slide: PresentationSlide, shape: PresentationDrawing, pending: import('../ast/mediaResources.js').PptxMediaChanges, command: PresentationEdit, occupied: Set<string>, info: import('../presentation/presentationModel.js').SlideMediaSource | undefined, inserted: boolean) {
  if (command.externalSource !== undefined) {
    if (!inserted || shape.type !== 'video' || command.dataBase64 !== undefined)
      throw new TypeError('A linked local video cannot also contain embedded data');
    const externalSource = localPptxFileAction(command.externalSource);
    if (!/\.(mp4|webm)$/iu.test(externalSource) || new URL(externalSource).hash)
      throw new TypeError('A local MP4 or WebM file is required');
    const id = reserveRelationship(occupied,shape.id,'Source');
    return {
      field: 'externalSource' as const, change:{ source:Object.freeze({legacyRelationshipId:id,externalSource}) },
      properties:{externalSource,relationshipId:id,mediaLegacyRelationshipId:id},
    };
  }
  const bytes = shape.type === 'audio' ? audioBytes(command) : videoBytes(command);
  const extension = Object.entries(shape.type === 'audio' ? AUDIO_FORMATS : VIDEO_FORMATS).find(([mime]) => mime === command.mimeType)?.[1];
  if (!extension || !command.mimeType) throw new TypeError('PPTX media MIME type is unsupported');
  const asset = makeAsset(ast, slide.id, shape.id, shape.type, extension, command.mimeType, bytes);
  if (shape.resourceId === asset.path && shape.mimeType === command.mimeType) return undefined;
  const roles: {legacyRelationshipId?:string;extensionRelationshipId?:string} = pending.source ?? (inserted ? { legacyRelationshipId: reserveRelationship(occupied, shape.id, 'Source') }
    : replacementRoles(info, shape, occupied));
  const source = Object.freeze({ ...optionalField('legacyRelationshipId', roles.legacyRelationshipId),
    ...optionalField('extensionRelationshipId', roles.extensionRelationshipId), resourceId:asset.path });
  const legacyRelationshipId = source.legacyRelationshipId ?? shape.mediaLegacyRelationshipId;
  const extensionRelationshipId = source.extensionRelationshipId ?? shape.mediaExtensionRelationshipId;
  const relationshipId = legacyRelationshipId ?? extensionRelationshipId;
  const active = source.legacyRelationshipId ?? source.extensionRelationshipId;
  return {
    field: 'resourceId' as const, change: { source }, asset,
    properties: {
      resourceId: asset.path, mimeType: command.mimeType, externalSource: undefined,
      relationshipId, mediaLegacyRelationshipId: legacyRelationshipId, mediaExtensionRelationshipId: extensionRelationshipId,
      activeMediaRelationshipId: active === relationshipId ? undefined : active,
    },
  };
}

function replacementRoles(info: import('../presentation/presentationModel.js').SlideMediaSource | undefined, shape: PresentationDrawing, occupied: Set<string>) {
  const relationships = info?.relationships ?? [];
  const activeId = shape.activeMediaRelationshipId ?? shape.relationshipId;
  const active = relationships.find(link => link.id === activeId && ['media', shape.type].includes(link.type.split('/').at(-1) ?? ''));
  if (!active) {
    throw new Error(`PPTX ${shape.type} relationship is missing: ${shape.id}`);
  }
  const legacyId = shape.mediaLegacyRelationshipId;
  const extensionId = shape.mediaExtensionRelationshipId;
  const target = (relation: import('../ast/mediaResources.js').MediaRelationship) => relation?.targetMode === 'External' ? relation.target : relation?.resolvedTarget;
  const selects = (id: string | undefined): id is string => {
    if (!id) return false;
    if (id === activeId) return true;
    const other = relationships.find(link => link.id === id && ['media', shape.type].includes(link.type.split('/').at(-1) ?? ''));
    return other?.targetMode === active.targetMode && target(other) === target(active);
  };
  const takeLegacy = selects(legacyId);
  const takeExtension = selects(extensionId);
  const shared = takeLegacy && takeExtension && legacyId === extensionId;
  const reserve = (id: string, role: string) => (info?.references[id] ?? 0) <= (shared ? 2 : 1)
    ? id : reserveRelationship(occupied, shape.id, role);
  const legacyRelationshipId = takeLegacy ? reserve(legacyId, 'Source') : undefined;
  return {
    ...optionalField('legacyRelationshipId', legacyRelationshipId),
    ...optionalField('extensionRelationshipId', takeExtension ? (shared ? legacyRelationshipId : reserve(extensionId, 'Extension')) : undefined),
  };
}

function editPoster(ast: PresentationSnapshot, slide: PresentationSlide, shape: PresentationDrawing, input: PresentationEdit['poster'], occupied: Set<string>) {
  if (input === null) {
    if (!shape.posterRelationshipId) return undefined;
    return {
      field: 'posterResourceId' as const, change: { poster: null },
      properties: { posterResourceId: undefined, posterMimeType: undefined, posterRelationshipId: undefined, posterExternalSource: undefined },
    };
  }
  if (!input || typeof input !== 'object' || isList(input)) throw new TypeError('PPTX media poster must be an image object or null');
  const bytes = imageBytes(input);
  const extension = Object.entries(IMAGE_FORMATS).find(([mime]) => mime === input.mimeType)?.[1];
  if (!extension) throw new TypeError('Unsupported PPTX media poster');
  const asset = makeAsset(ast, slide.id, shape.id, 'poster', extension, input.mimeType, bytes);
  if (shape.posterResourceId === asset.path) return undefined;
  const poster = Object.freeze({ relationshipId: reserveRelationship(occupied, shape.id, 'Poster'), resourceId: asset.path });
  return {
    field: 'posterResourceId' as const, change: { poster }, asset,
    properties: { posterResourceId: asset.path, posterMimeType: input.mimeType, posterRelationshipId: poster.relationshipId, posterExternalSource: undefined },
  };
}

function editTrackOrder(shape: PresentationDrawing, pending: import('../ast/mediaResources.js').PptxMediaChanges, command: PresentationEdit) {
  const captionId = nonemptyString(command.captionId, 'caption id');
  const tracks = [...(shape.mediaCaptions ?? [])];
  const index = tracks.findIndex(track => track.id === captionId);
  if (index < 0) throw new Error('PPTX media caption was not found: ' + captionId);
  if (tracks.some(track => !track.id) || new Set(tracks.map(track => track.id)).size !== tracks.length) {
    throw new Error('PPTX media caption identity is missing or ambiguous');
  }
  if (command.kind === 'presentation.moveMediaCaption') {
    const { position } = command;
    if (typeof position !== 'number' || !Number.isSafeInteger(position) || position < 0 || position >= tracks.length) {
      throw new RangeError('PPTX media caption position is out of range');
    }
    if (position === index) return undefined;
    const [track] = tracks.splice(index, 1);
    if (!track) throw new Error('PPTX media caption disappeared');
    tracks.splice(position, 0, track);
  } else {
    tracks.splice(index, 1);
  }
  const order = Object.freeze(tracks.flatMap(track => track.id ? [track.id] : []));
  const captions = Object.freeze((pending.captions ?? []).filter(item => order.includes(item.id)));
  const removePendingExtension = !!pending.captionMediaRelationshipId && !captions.length;
  return {
    field: 'mediaCaptions' as const,
    change: {
      captions, captionOrder: order,
      ...(removePendingExtension ? { captionMediaRelationshipId: undefined } : {}),
    },
    properties: {
      mediaCaptions: Object.freeze(tracks),
      ...(removePendingExtension ? { mediaExtensionRelationshipId: undefined } : {}),
    },
  };
}

function editCaption(ast: PresentationSnapshot, slide: PresentationSlide, shape: PresentationDrawing, pending: import('../ast/mediaResources.js').PptxMediaChanges, command: PresentationEdit, occupied: Set<string>) {
  const label = nonemptyString(command.label, 'caption label');
  const language = command.language === undefined ? undefined : Intl.getCanonicalLocales(command.language)[0];
  if (label.length > 256 || /[\u0000-\u001f]/u.test(label)) throw new TypeError('PPTX caption label is invalid');
  if (typeof command.dataBase64 !== 'string' || command.dataBase64.length > 1_400_000) {
    throw new TypeError('PPTX caption data must contain at most 1 MiB of UTF-8 WebVTT');
  }
  const bytes = Buffer.from(command.dataBase64, 'base64');
  const source = new TextDecoder('utf-8', { fatal: true }).decode(bytes);
  if (bytes.length > 1024 * 1024 || bytes.toString('base64') !== command.dataBase64
    || !/^WEBVTT(?:[ \t][^\r\n]*)?(?:\r\n|\r|\n|$)/u.test(source)) throw new TypeError('PPTX caption must be a WebVTT file');
  const asset = makeAsset(ast, slide.id, shape.id, 'caption', 'vtt', 'text/vtt', bytes);
  const caption = Object.freeze({
    id: '{' + randomUUID().toUpperCase() + '}', label, ...(language ? { language } : {}),
    relationshipId: reserveRelationship(occupied, shape.id, 'Caption'), resourceId: asset.path,
  });
  const captionMediaRelationshipId = pending.captionMediaRelationshipId
    ?? (shape.mediaExtensionRelationshipId ? undefined : reserveRelationship(occupied, shape.id, 'Extension'));
  const displayLocation = shape.mediaCaptions?.[0]?.displayLocation ?? 'media';
  return {
    field: 'mediaCaptions' as const, asset,
    change: {
      captions: Object.freeze([...(pending.captions ?? []), caption]),
      ...(pending.captionOrder ? { captionOrder: Object.freeze([...pending.captionOrder, caption.id]) } : {}),
      ...(captionMediaRelationshipId ? { captionMediaRelationshipId } : {}),
    },
    properties: {
      mediaCaptions: Object.freeze([...(shape.mediaCaptions ?? []), Object.freeze({ ...caption, displayLocation })]),
      ...(captionMediaRelationshipId ? { mediaExtensionRelationshipId: captionMediaRelationshipId } : {}),
    },
  };
}

function usedRelationshipIds(ast: PresentationSnapshot, slide: PresentationSlide, info: {
  relationships?: readonly { id: string }[];
} | undefined) {
  const authored = info?.relationships ?? ast.source.relationshipSets
    .find((set) => set.sourcePart === slide.partPath)?.relationships ?? [];
  const occupied = new Set(authored.map((link) => link.id));
  for (const edit of Object.values(ast.mediaResourceChanges?.[slide.id] ?? {})) {
    for (const link of [edit.poster, ...(edit.captions ?? [])]) if (link) occupied.add(link.relationshipId);
    if (edit.source?.legacyRelationshipId) occupied.add(edit.source.legacyRelationshipId);
    if (edit.source?.extensionRelationshipId) occupied.add(edit.source.extensionRelationshipId);
    if (edit.captionMediaRelationshipId) occupied.add(edit.captionMediaRelationshipId);
  }
  return occupied;
}

function reserveRelationship(occupied: Set<string>, shapeId: string, role: string) {
  const base = 'rIdMokrewMedia' + shapeId + role;
  let id = base;
  for (let index = 1; occupied.has(id); index += 1) id = base + '_' + index;
  occupied.add(id);
  return id;
}

function makeAsset(ast: PresentationSnapshot, slideId: string, shapeId: string, role: string, extension: string, mimeType: string, bytes: Uint8Array) {
  const directory = posix.join(posix.dirname(ast.presentation.partPath), 'media');
  const token = sha256Hex(bytes).slice(0, 24);
  const stem = `mokrew-${role}-${slideId}-${shapeId}-${token}`;
  const source = new Set([
    ...ast.source.parts.map((part) => part.partPath), ...Object.keys(ast.importedSlideAssets ?? {}),
  ]);
  const dataBase64 = Buffer.from(bytes).toString('base64');
  const content = Object.freeze({ mimeType, dataBase64 });
  for (let index = 0;; index += 1) {
    const candidate = posix.join(directory, stem + (index ? '-' + index : '') + '.' + extension);
    const staged = ast.mediaAssets?.[candidate];
    if (!source.has(candidate) && (!staged || staged.mimeType === mimeType && staged.dataBase64 === dataBase64)) {
      return { path: candidate, content };
    }
  }
}

function findShape(elements: readonly PresentationDrawing[], id: string | undefined): PresentationDrawing | undefined {
  for (const shape of elements) {
    if (shape.id === id) return shape;
    const found = shape.children && findShape(shape.children, id);
    if (found) return found;
  }
  return undefined;
}

type MediaProperties = NonNullable<ReturnType<typeof editSource | typeof editPoster | typeof editTrackOrder | typeof editCaption>>['properties'];

function editElementList(elements: readonly PresentationDrawing[], id: string, properties: MediaProperties, meta?: ReturnType<typeof createNodeMeta>): readonly PresentationDrawing[] {
  let changed = false;
  const next = elements.map(shape => {
    if (shape.id === id) {
      changed = true;
      return Object.freeze(omitUndefined({ ...shape, ...properties, ...(meta ? { meta } : {}) }));
    }
    if (!shape.children) return shape;
    const children = editElementList(shape.children, id, properties, meta);
    if (children === shape.children) return shape;
    changed = true;
    return Object.freeze({ ...shape, children });
  });
  return changed ? Object.freeze(next) : elements;
}
