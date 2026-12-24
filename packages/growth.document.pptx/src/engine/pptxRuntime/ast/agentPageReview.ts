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
import { optionalField } from '@mokrew/contracts/field-values';
import { staticModelPreview } from './model3d.js';
import { AUDIO_FORMATS, VIDEO_FORMATS } from '../presentation/editorConstants.js';
import { pptxMediaPlaybackDefaults } from './mediaPlayback.js';
import type { Shape } from './agentView.js';
import type { PresentationDrawing, PresentationSlide } from '../presentationTypes.js';

function narration(playback: Shape['playback']) {
  if (playback && typeof playback === 'object' && 'narration' in playback && typeof playback.narration === 'boolean')
    return playback.narration;
  return undefined;
}

export function staticMediaReview(shape: Shape | PresentationDrawing) {
  const formats = shape.type === 'audio' ? AUDIO_FORMATS : VIDEO_FORMATS;
  // A saved WAV can use the alias already accepted by drawingAction. Preserve
  // the declared MIME and keep the insertion allowlist separate from review.
  const knownMime = typeof shape.mimeType === 'string' && (Object.hasOwn(formats, shape.mimeType)
    || (shape.type === 'audio' && shape.mimeType === 'audio/x-wav'));
  const source = shape.resourceId ? 'embedded' : shape.externalSource ? 'external' : 'missing';
  // Container support alone says nothing about the codec, output device, or
  // successful playback. In particular, never follow a link during a read.
  return {
    source, resourceId:shape.resourceId, mimeType:shape.mimeType,
    sourceRelationshipId:shape.activeMediaRelationshipId ?? shape.relationshipId,
    poster:shape.posterResourceId ? 'embedded' : shape.posterExternalSource ? 'external' : 'missing',
    posterResourceId:shape.posterResourceId, posterRelationshipId:shape.posterRelationshipId,
    ...(shape.type === 'audio' ? {
      shapeNarration:shape.shapeNarration, narration:shape.shapeNarration ?? narration(shape.playback) ?? false,
    } : {}),
    trim:shape.mediaTrim, fade:shape.mediaFade, playback:shape.playback ?? pptxMediaPlaybackDefaults(shape.type),
    playbackCheck:source !== 'embedded' ? 'unavailable' : knownMime ? 'not-tested' : 'unsupported-container',
    preview:'static-only',
  };
}

type Metadata = {
  appearanceCrops?: readonly { shapeId:string; inherited:boolean; reason:string; coverage:string;
    pixels?: {x:number;y:number;width:number;height:number} }[];
  limitations: readonly string[]; failureCount: number; unchecked: readonly string[];
  failures: readonly {reason: string; resourceId?: string; shapeId?: string; inherited?: boolean}[];
};
const textChecks = new Set(['bidi-selection', 'estimated-cluster-advances', 'missing-font-resource',
  'cross-run-grapheme', 'text-warp', 'text-3d', 'vertical-glyph-orientation', 'unresolved-font']);

// Only augment the Agent response. Cache entries and the print renderer still
// use "incomplete" to mean an actual raster failure.
export function agentPageReview(slide: PresentationSlide, metadata: Metadata) {
  const { limitations, failureCount, failures, unchecked } = metadata;
  const status = failureCount ? 'failed-objects' : limitations.length ? 'limited' : 'unchecked';
  const base = { status, requiresAstReview: !!(failureCount || limitations.length || unchecked.length),
    unchecked, visualFidelityVerified:false };
  if (!limitations.length && !failureCount) return { ...base, objects: [], truncated:false };
  const targets = new Map<string, {shape: PresentationDrawing; inherited: boolean}[]>();
  const visit = (elements: readonly PresentationDrawing[], inherited: boolean) => {
    for (const shape of elements) {
      const items = targets.get(shape.id) ?? [];
      items.push({shape, inherited});
      targets.set(shape.id, items);
      if (shape.children) visit(shape.children, inherited);
    }
  };
  visit(slide.elements, false);
  visit(slide.inheritedElements ?? [], true);
  const objects: { issue: string; reason: string; selector: {scope:string; slideId?:string; shapeId?:string;
    cellId?:string; detail?:boolean}; appearance?: NonNullable<typeof metadata.appearanceCrops>[number]; shapeId?:string;
    inherited?:boolean; model?: ReturnType<typeof staticModelPreview> & {selector:{ scope:string; slideId:string;
    shapeId?:string }}; media?: ReturnType<typeof staticMediaReview> }[] = [];
  const issues = new Map<string, typeof failures[number][]>();
  for (const failure of failures) {
    const key = failure.reason + ':' + (failure.resourceId ?? failure.shapeId ?? 'background');
    const records = issues.get(key) ?? [];
    records.push(failure);
    issues.set(key, records);
  }
  let truncated = failureCount > failures.length;
  for (const issue of limitations) {
    const separator = issue.indexOf(':');
    const reason = issue.slice(0,separator);
    const id = issue.slice(separator + 1);
    const cell = /:cell:\d+:\d+$/u.test(id);
    const owner = cell ? id.slice(0, id.lastIndexOf(':cell:')) : id;
    const matches = issues.get(issue)?.flatMap(failure =>
      (targets.get(failure.shapeId ?? '') ?? []).filter(item => item.inherited === !!failure.inherited))
      ?? targets.get(owner);
    for (const target of matches?.length ? matches : [undefined]) {
      if (objects.length >= 256) return { ...base, objects, truncated:true };
      const shape = target?.shape;
      const scope = !shape ? 'slide' : target?.inherited ? 'master' : shape.type === 'table' ? 'table'
        : shape.type === 'chart' ? 'chart' : shape.type === 'diagram' && shape.diagram ? 'diagram'
        : reason === 'math-approximation' ? 'math' : textChecks.has(reason) && shape.textBody ? 'text' : 'shape';
      const selector = scope === 'master' ? { scope } : { scope, slideId:slide.id,
        ...(shape && { shapeId:shape.id }), ...(cell && { cellId:id }), ...(scope === 'shape' && { detail:true }) };
      const model = shape && !target?.inherited && slide.models3d?.find(m=>m.drawingId===shape.id);
      const appearance = metadata.appearanceCrops?.find(area => area.reason===reason &&
        area.shapeId===shape?.id && area.inherited===!!target?.inherited);
      objects.push({ issue, reason, selector, ...(appearance ? { appearance } : {}), ...optionalField('shapeId', shape?.id), ...optionalField('inherited', target?.inherited),
        ...(model ? { model: { ...staticModelPreview(model, shape?.resourceId), selector: { scope:'model3d', slideId:slide.id, shapeId:shape?.id } } } : {}),
        ...(shape?.type === 'video' || shape?.type === 'audio' ? { media:staticMediaReview(shape) } : {}) });
    }
  }
  return { ...base, objects, truncated };
}
