// @ts-nocheck
// Ported from Echo Ink Studio echoink.growth.document.pptx/src/pptxRuntime/ast/mediaProperties.mjs
import { createNodeMeta } from '@mokrew/document/metadata/metadata';
import { pptxMediaPlaybackDefaults } from './mediaPlayback.js';

export function editPptxAstMediaProperties(ast, command) {
  if (!['presentation.setMediaTrim', 'presentation.setMediaBookmarks', 'presentation.setMediaPlayback'].includes(command.kind)) return undefined;
  const target = mediaContext(ast, command.slideId, command.shapeId);
  const property = command.kind === 'presentation.setMediaTrim'
    ? 'mediaTrim'
    : command.kind === 'presentation.setMediaBookmarks' ? 'mediaBookmarks' : 'playback';
  const value = property === 'mediaTrim'
    ? validatedTrim(command.trim)
    : property === 'mediaBookmarks'
      ? validatedBookmarks(command.bookmarks, target.slide, target.media.id)
      : validatedPlayback(command, target.media);
  const previous = target.media[property];
  if (JSON.stringify(previous) === JSON.stringify(value)) return noChange(ast);

  const elements = updateElement(target.slide.elements, target.media.id, (element) => Object.freeze({
    ...element,
    [property]: value,
    meta: dirtyNodeMeta(element.meta),
  }));
  const slides = [...ast.presentation.slides];
  slides[target.slideIndex] = Object.freeze({ ...target.slide, elements });
  const rootMeta = dirtyNodeMeta(ast.meta);
  return Object.freeze({
    ast: Object.freeze({
      ...ast,
      meta: rootMeta,
      presentation: Object.freeze({ ...ast.presentation, meta: rootMeta, slides: Object.freeze(slides) }),
      dirtyNodeIds: Object.freeze([...new Set([...ast.dirtyNodeIds, target.nodeId])]),
      dirtyFields: addDirtyFields(ast.dirtyFields, target.nodeId, [property]),
    }),
    changed: true,
    changedNodeIds: Object.freeze([target.nodeId]),
    structuralChanges: Object.freeze([Object.freeze({
      kind: 'property', nodeId: target.nodeId, property, before: previous, after: value,
    })]),
    inverse: Object.freeze({
      kind: command.kind,
      slideId: target.slide.id,
      shapeId: target.media.id,
      [property === 'mediaTrim' ? 'trim' : property === 'mediaBookmarks' ? 'bookmarks' : 'playback']:
        property === 'mediaTrim'
          ? (previous ?? null)
          : property === 'mediaBookmarks' ? (previous ?? Object.freeze([])) : (previous ?? null),
    }),
  });
}

function mediaContext(ast, slideId, shapeId) {
  const slideIndex = ast.presentation.slides.findIndex(({ id }) => id === slideId);
  if (slideIndex < 0) throw new Error(`PPTX slide was not found: ${slideId}`);
  const slide = ast.presentation.slides[slideIndex];
  const media = findElement(slide.elements, shapeId);
  if (!media) throw new Error(`PPTX shape was not found: ${shapeId}`);
  if (!['audio', 'video'].includes(media.type)) {
    throw new TypeError(`PPTX shape is not audio or video: ${shapeId}`);
  }
  return { slideIndex, slide, media, nodeId: `pptx:shape:${slide.id}:${media.id}` };
}

function validatedTrim(value) {
  if (value === null) return undefined;
  if (!value || typeof value !== 'object' || Array.isArray(value)) {
    throw new TypeError('PPTX media trim must be an object or null');
  }
  for (const field of ['startMs', 'endMs']) {
    if (!Number.isFinite(value[field]) || value[field] < 0) {
      throw new TypeError(`PPTX trim.${field} must be nonnegative`);
    }
  }
  return Object.freeze({ startMs: value.startMs, endMs: value.endMs });
}

function validatedBookmarks(value, slide, mediaShapeId) {
  if (!Array.isArray(value)) throw new TypeError('PPTX media bookmarks must be an array');
  if (value.length > 1_000) throw new RangeError('PPTX media cannot have more than 1,000 bookmarks');
  const bookmarks = Object.freeze(value.map((bookmark, index) => {
    if (!bookmark || typeof bookmark !== 'object' || Array.isArray(bookmark)) {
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
    .filter(({ mediaBookmarkTrigger }) => mediaBookmarkTrigger?.mediaShapeId === mediaShapeId)
    .map(({ mediaBookmarkTrigger }) => mediaBookmarkTrigger.bookmarkName);
  const missing = referenced.find((name) => !retained.has(name));
  if (missing !== undefined) {
    throw new Error(`PPTX media bookmark is still referenced by an animation: ${missing}`);
  }
  return bookmarks;
}

function validatedPlayback(command, media) {
  if (command.playback === null) return undefined;
  const input = command.playback && typeof command.playback === 'object' && !Array.isArray(command.playback)
    ? command.playback
    : command;
  const fields = ['volume', 'muted', 'playAcrossSlides', 'showWhenStopped', 'loop', 'rewind', 'fullScreen', 'narration', 'autoplay', 'startDelayMs'];
  const touched = fields.filter((field) => input[field] !== undefined);
  if (touched.length === 0) throw new TypeError('PPTX media playback edit must change at least one property');
  if (input.fullScreen !== undefined && media.type !== 'video') {
    throw new TypeError('PPTX fullScreen applies only to video');
  }
  if (input.narration !== undefined && media.type !== 'audio') {
    throw new TypeError('PPTX narration applies only to audio');
  }
  const base = media.playback ?? pptxMediaPlaybackDefaults(media.type);
  const value = { ...base };
  for (const field of touched) {
    const candidate = input[field];
    if (field === 'volume') {
      if (!Number.isFinite(candidate) || candidate < 0 || candidate > 100) {
        throw new TypeError('PPTX volume must be between 0 and 100');
      }
    } else if (field === 'playAcrossSlides') {
      if (!Number.isSafeInteger(candidate) || candidate <= 0) {
        throw new TypeError('PPTX playAcrossSlides must be a positive integer');
      }
    } else if (field === 'startDelayMs') {
      if (!Number.isSafeInteger(candidate) || candidate < 0) throw new TypeError('PPTX startDelayMs must be a nonnegative integer');
    } else if (typeof candidate !== 'boolean') {
      throw new TypeError(`PPTX ${field} must be a boolean`);
    }
    value[field] = candidate;
  }
  if (input.startDelayMs !== undefined && input.autoplay === undefined) value.autoplay = true;
  if (value.autoplay === true) value.startDelayMs ??= 0;
  if (value.autoplay === false) delete value.startDelayMs;
  if (input.loop !== undefined && input.loop !== base.loop) {
    delete value.repeatTimes;
    delete value.repeatCountIndefinite;
    delete value.repeatDurationMs;
    delete value.repeatDurationIndefinite;
  }
  return Object.freeze(value);
}

function findElement(elements, shapeId) {
  for (const element of elements) {
    if (element.id === shapeId) return element;
    const nested = findElement(element.children ?? [], shapeId);
    if (nested) return nested;
  }
  return undefined;
}

function updateElement(elements, shapeId, update) {
  return Object.freeze(elements.map((element) => {
    if (element.id === shapeId) return update(element);
    if (!element.children) return element;
    const children = updateElement(element.children, shapeId, update);
    return children === element.children ? element : Object.freeze({ ...element, children });
  }));
}

function addDirtyFields(current, nodeId, fields) {
  return Object.freeze({
    ...current,
    [nodeId]: Object.freeze([...new Set([...(current[nodeId] ?? []), ...fields])]),
  });
}

function dirtyNodeMeta(meta) {
  if (meta.dirtyState === 'modified') return meta;
  return createNodeMeta({ ...meta, dirtyState: 'modified' });
}

function noChange(ast) {
  return Object.freeze({ ast, changed: false, changedNodeIds: Object.freeze([]) });
}
