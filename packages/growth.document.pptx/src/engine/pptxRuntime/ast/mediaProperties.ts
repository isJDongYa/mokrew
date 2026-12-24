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
import { omitUndefined, isList } from '@mokrew/contracts/field-values';
import type { PresentationDrawing, PresentationEdit, PresentationSlide, PresentationSnapshot } from '../presentationTypes.js';
import type { OoxmlArchiveEntries } from '@mokrew/document/opc/ooxml/index';
import { createNodeMeta } from '@mokrew/document/metadata/metadata';
import { pptxMediaDuration } from './mediaDuration.js';
import { readPptxResourceBytes } from './resourceBytes.js';
import { pptxMediaPlaybackDefaults, type MediaPlayback } from './mediaPlayback.js';

export function editPptxAstMediaProperties(ast: PresentationSnapshot, command: PresentationEdit, sourceEntries: OoxmlArchiveEntries) {
  if (!command.kind || !['presentation.setMediaTrim', 'presentation.setMediaBookmarks', 'presentation.setMediaPlayback'].includes(command.kind)) return undefined;
  const target = mediaContext(ast, command.slideId, command.shapeId);
  const property = command.kind === 'presentation.setMediaTrim'
    ? 'mediaTrim'
    : command.kind === 'presentation.setMediaBookmarks' ? 'mediaBookmarks' : 'playback';
  type MediaField = 'mediaTrim' | 'mediaBookmarks' | 'playback' | 'mediaFade' | 'shapeNarration';
  // An absent key means unchanged. An explicit undefined clears the old media property.
  const changes: { [Key in MediaField]?: PresentationDrawing[Key] | undefined } = {};
  const previous = target.media[property];
  if (property === 'mediaTrim') {
    const value = command.trim === undefined && command.fade !== undefined ? target.media.mediaTrim : validatedTrim(command.trim);
    if (JSON.stringify(previous) !== JSON.stringify(value)) changes.mediaTrim = value;
    const prior = target.media.mediaFade;
    let fade = prior;
    if (command.fade !== undefined) {
      if (command.fade === null) fade = undefined;
      else {
        const {inMs = 0, outMs = 0} = command.fade;
        if (typeof command.fade !== 'object' || isList(command.fade)
            || ![inMs,outMs].every(ms=>Number.isSafeInteger(ms)&&ms>=0))
          throw new TypeError('PPTX fades require nonnegative integer milliseconds');
        fade = inMs || outMs ? Object.freeze({inMs,outMs}) : undefined;
      }
    }
    const cut = (value?.startMs ?? 0) + (value?.endMs ?? 0);
    if (fade || cut && target.media.resourceId) {
      const input=target.media.resourceId ? readPptxResourceBytes(ast,sourceEntries,target.media.resourceId) : undefined;
      const duration=input && pptxMediaDuration(input);
      if (duration===undefined) throw new RangeError('PPTX trim requires a verifiable embedded media duration');
      if (cut >= duration) throw new RangeError('PPTX trim must leave a positive duration inside the embedded media');
      const available = Math.floor(duration-cut);
      if (fade && fade.inMs+fade.outMs > available) {
        if (command.fade !== undefined) throw new RangeError('PPTX fades exceed the playable duration');
        // Retain the proportions of both ends when shrinking a trimmed clip.
        const inMs=Math.round(available*fade.inMs/(fade.inMs+fade.outMs));
        fade=available>0 ? Object.freeze({inMs,outMs:available-inMs}) : undefined;
      }
    }
    if (JSON.stringify(prior) !== JSON.stringify(fade)) changes.mediaFade = fade;
  } else if (property === 'mediaBookmarks') {
    const value = validatedBookmarks(command.bookmarks, target.slide, target.media.id);
    if (JSON.stringify(previous) !== JSON.stringify(value)) changes.mediaBookmarks = value;
  } else {
    const value = validatedPlayback(command, target.media);
    if (JSON.stringify(previous) !== JSON.stringify(value)) changes.playback = value;
    // Shape metadata and timing are independent in imported files. An unrelated
    // playback edit must leave even a conflicting pair of source values intact.
    if (target.media.type === 'audio') {
      const clear = command.playback === null;
      const marked = clear ? false : (command.playback ?? command).narration;
      if (marked !== undefined && marked !== target.media.shapeNarration
          && (marked || target.media.shapeNarration !== undefined)) changes.shapeNarration = marked;
    }
  }
  const fields=Object.keys(changes).filter((key): key is MediaField =>
    ['mediaTrim', 'mediaBookmarks', 'playback', 'mediaFade', 'shapeNarration'].includes(key));
  if (!fields.length) return noChange(ast);
  const elements = updateElement(target.slide.elements, target.media.id, (element) => Object.freeze(omitUndefined({
    ...element, ...changes,
    meta: dirtyNodeMeta(element.meta),
  })));
  const slides = [...ast.presentation.slides];
  slides[target.slideIndex] = Object.freeze({ ...target.slide, elements });
  const rootMeta = dirtyNodeMeta(ast.meta);
  return Object.freeze({
    ast: Object.freeze({
      ...ast,
      meta: rootMeta,
      presentation: Object.freeze({ ...ast.presentation, meta: rootMeta, slides: Object.freeze(slides) }),
      dirtyNodeIds: Object.freeze([...new Set([...ast.dirtyNodeIds, target.nodeId])]),
      dirtyFields: addDirtyFields(ast.dirtyFields, target.nodeId, fields),
    }),
    changed: true,
    changedNodeIds: Object.freeze([target.nodeId]),
    structuralChanges: Object.freeze(fields.map(key=>Object.freeze({
      kind: 'property', nodeId: target.nodeId, property:key, before:target.media[key], after:changes[key],
    }))),
    inverse: Object.freeze({
      kind: command.kind,
      slideId: target.slide.id,
      shapeId: target.media.id,
      ...(fields.includes('mediaFade') ? {fade:target.media.mediaFade ?? null} : {}),
      [property === 'mediaTrim' ? 'trim' : property === 'mediaBookmarks' ? 'bookmarks' : 'playback']:
        property === 'mediaTrim'
          ? (previous ?? null)
          : property === 'mediaBookmarks' ? (previous ?? Object.freeze([])) : (previous ?? null),
    }),
  });
}

function mediaContext(ast: PresentationSnapshot, slideId: string | undefined, shapeId: string | undefined) {
  const slideIndex = ast.presentation.slides.findIndex(({ id }: { id: string }) => id === slideId);
  const slide = ast.presentation.slides[slideIndex];
  if (!slide) throw new Error(`PPTX slide was not found: ${slideId}`);
  const media = findElement(slide.elements, shapeId);
  if (!media) throw new Error(`PPTX shape was not found: ${shapeId}`);
  if (!['audio', 'video'].includes(media.type)) {
    throw new TypeError(`PPTX shape is not audio or video: ${shapeId}`);
  }
  return { slideIndex, slide, media, nodeId: `pptx:shape:${slide.id}:${media.id}` };
}

function validatedTrim(value: PresentationEdit['trim']) {
  if (value === null) return undefined;
  if (!value || typeof value !== 'object' || isList(value)) {
    throw new TypeError('PPTX media trim must be an object or null');
  }
  for (const field of ['startMs', 'endMs'] as const) {
    if (!Number.isFinite(value[field]) || value[field] < 0) {
      throw new TypeError(`PPTX trim.${field} must be nonnegative`);
    }
  }
  return Object.freeze({ startMs: value.startMs, endMs: value.endMs });
}

function validatedBookmarks(value: PresentationEdit['bookmarks'], slide: PresentationSlide, mediaShapeId: string) {
  if (!isList(value)) throw new TypeError('PPTX media bookmarks must be an array');
  if (value.length > 1_000) throw new RangeError('PPTX media cannot have more than 1,000 bookmarks');
  const entries: NonNullable<PresentationEdit['bookmarks']> = value;
  const bookmarks = Object.freeze(entries.map((bookmark, index) => {
    if (!bookmark || typeof bookmark !== 'object' || isList(bookmark)) {
      throw new TypeError(`PPTX media bookmark ${index + 1} must be an object`);
    }
    if (typeof bookmark.name !== 'string' || bookmark.name.length === 0) {
      throw new TypeError(`PPTX media bookmark ${index + 1} name must be non-empty text`);
    }
    if (!Number.isFinite(bookmark.timeMs) || bookmark.timeMs < 0) {
      throw new TypeError(`PPTX media bookmark ${index + 1} timeMs must be nonnegative`);
    }
    return Object.freeze({ name: bookmark.name, timeMs: bookmark.timeMs });
  }));
  if (new Set(bookmarks.map(({ name }) => name)).size !== bookmarks.length) {
    throw new Error('PPTX media bookmark names must be unique');
  }
  if (new Set(bookmarks.map(({ timeMs }) => timeMs)).size !== bookmarks.length) {
    throw new Error('PPTX media bookmark times must be unique');
  }
  const retained = new Set(bookmarks.map(({ name }) => name));
  const referenced = (slide.animations ?? [])
    .flatMap(({ mediaBookmarkTrigger }) => mediaBookmarkTrigger && mediaBookmarkTrigger.mediaShapeId === mediaShapeId
      ? [mediaBookmarkTrigger.bookmarkName] : []);
  const missing = referenced.find((name: string) => !retained.has(name));
  if (missing !== undefined) {
    throw new Error(`PPTX media bookmark is still referenced by an animation: ${missing}`);
  }
  return bookmarks;
}

function validatedPlayback(command: PresentationEdit, media: PresentationDrawing) {
  if (command.playback === null) return undefined;
  const input = command.playback && typeof command.playback === 'object' && !isList(command.playback)
    ? command.playback
    : command;
  const fields = ['volume', 'muted', 'playAcrossSlides', 'showWhenStopped', 'loop', 'rewind', 'fullScreen', 'narration', 'autoplay', 'startDelayMs'] as const;
  const touched = fields.filter((field) => input[field] !== undefined);
  if (touched.length === 0) throw new TypeError('PPTX media playback edit must change at least one property');
  if (input.fullScreen !== undefined && media.type !== 'video') {
    throw new TypeError('PPTX fullScreen applies only to video');
  }
  if (input.narration !== undefined && media.type !== 'audio') {
    throw new TypeError('PPTX narration applies only to audio');
  }
  const base = media.playback ?? pptxMediaPlaybackDefaults(media.type);
  const value: { -readonly [K in keyof MediaPlayback]: MediaPlayback[K] } = { ...base };
  for (const field of touched) {
    if (field === 'volume') {
      const candidate = input.volume;
      if (typeof candidate !== 'number' || !Number.isFinite(candidate) || candidate < 0 || candidate > 100) {
        throw new TypeError('PPTX volume must be between 0 and 100');
      }
      value.volume = candidate;
    } else if (field === 'playAcrossSlides') {
      const candidate = input.playAcrossSlides;
      if (typeof candidate !== 'number' || !Number.isSafeInteger(candidate) || candidate <= 0) {
        throw new TypeError('PPTX playAcrossSlides must be a positive integer');
      }
      value.playAcrossSlides = candidate;
    } else if (field === 'startDelayMs') {
      const candidate = input.startDelayMs;
      if (typeof candidate !== 'number' || !Number.isSafeInteger(candidate) || candidate < 0) throw new TypeError('PPTX startDelayMs must be a nonnegative integer');
      value.startDelayMs = candidate;
    } else {
      const candidate = input[field];
      if (typeof candidate !== 'boolean') throw new TypeError(`PPTX ${field} must be a boolean`);
      value[field] = candidate;
    }
  }
  if (input.startDelayMs !== undefined && input.autoplay === undefined) value.autoplay = true;
  if (value.autoplay === true) value.startDelayMs ??= 0;
  if (value.autoplay === false) delete value.startDelayMs;
  if (input.loop !== undefined && input.loop !== base.loop) {
    delete value.repeatTimes;
    delete value.repeatCountIndefinite;
    delete value.repeatDurationMs;
    delete value.repeatDurationIndefinite;
    if (value.loop) value.repeatCountIndefinite = true;
  }
  return Object.freeze(value);
}

function findElement(elements: readonly PresentationDrawing[], shapeId: string | undefined): PresentationDrawing | undefined {
  for (const element of elements) {
    if (element.id === shapeId) return element;
    const nested = findElement(element.children ?? [], shapeId);
    if (nested) return nested;
  }
  return undefined;
}

function updateElement(elements: readonly PresentationDrawing[], shapeId: string, update: (element: PresentationDrawing) => PresentationDrawing): readonly PresentationDrawing[] {
  return Object.freeze(elements.map((element) => {
    if (element.id === shapeId) return update(element);
    if (!element.children) return element;
    const children = updateElement(element.children, shapeId, update);
    return children === element.children ? element : Object.freeze({ ...element, children });
  }));
}

function addDirtyFields(current: PresentationSnapshot['dirtyFields'], nodeId: string, fields: string[]) {
  return Object.freeze({
    ...current,
    [nodeId]: Object.freeze([...new Set([...(current[nodeId] ?? []), ...fields])]),
  });
}

function dirtyNodeMeta(meta: PresentationDrawing['meta']) {
  if (!meta) throw new Error('PPTX shape metadata is missing');
  if (meta.dirtyState === 'modified') return meta;
  return createNodeMeta({ ...meta, dirtyState: 'modified' });
}

function noChange(ast: PresentationSnapshot) {
  return Object.freeze({ ast, changed: false, changedNodeIds: Object.freeze([]) });
}
