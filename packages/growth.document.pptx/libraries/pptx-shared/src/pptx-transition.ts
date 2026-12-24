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
import { finite, isObject } from '@mokrew/contracts/field-values';
/** Effective duration in milliseconds. Advance delay is a separate slideshow
 * setting. Preserve an authored zero and never write defaults back into OOXML. */
export function pptxTransitionDuration(transition: Readonly<Record<string, unknown>>): number {
  const explicit = transition.durationMs;
  if (typeof explicit === 'number' && Number.isFinite(explicit)) return Math.max(0, explicit);
  if (transition.speed === 'slow') return 1000;
  if (transition.speed === 'med') return 750;
  return 250;
}

type Fields = Readonly<Record<string, unknown>>;
export type PptxTextMatch = { from: string; to: string; sourceStart: number; targetStart: number; length: number };
type ObjectMatch = { from: string; to: string; scale: string; translate: string };

type MorphObject = {
  id: string; type: string | undefined; text: string | undefined; rotation: number | undefined;
  bounds: { x: number; y: number; width: number; height: number } | undefined;
};
function matchText(source: MorphObject, target: MorphObject, segmenter: Intl.Segmenter, matches: PptxTextMatch[]) {
  if (typeof source.text !== 'string' || typeof target.text !== 'string' || source.rotation || matches.length >= 1024) return;
  // Offsets remain in the original UTF-16 text. A grapheme can contain several
  // code points. Pair repeated words in reading order within the same shape.
  const entries = new Map<string, { offsets: number[]; cursor: number }>();
  for (const { segment, index } of segmenter.segment(source.text)) {
    if (index >= 32768) break;
    if (!segment.trim()) continue;
    let group = entries.get(segment);
    if (!group) { group = { offsets: [], cursor: 0 }; entries.set(segment, group) }
    group.offsets.push(index);
  }
  for (const { segment, index } of segmenter.segment(target.text)) {
    if (index >= 32768 || matches.length >= 1024) break;
    const group = entries.get(segment);
    if (!group || group.cursor >= group.offsets.length) continue;
    const sourceStart = group.offsets[group.cursor++];
    if (sourceStart === undefined) continue;
    matches.push({ from:String(source.id), to:String(target.id), sourceStart,
      targetStart:index, length:segment.length });
  }
}

const playable = new Set(['none', 'cut', 'fade', 'push', 'cover', 'pull', 'wipe', 'split', 'wheel',
  'zoom', 'comb', 'blinds', 'newsflash', 'dissolve', 'wedge', 'circle', 'diamond', 'plus', 'strips',
  'randomBar', 'checker', 'random', 'prism', 'doors']);

export function pptxTransitionPlayback(authored: Fields, fallback: Fields = {},
  incoming: readonly Fields[] = [], previous: readonly Fields[] = []) {
  const type = String(authored.type ?? 'none');
  const matches: ObjectMatch[] = [];
  if (playable.has(type)) return { type, mode: 'direct' as const, matches, transition: authored };
  if (type === 'prstTrans' && (authored.preset === 'airplane' || authored.preset === 'peelOff')) {
    const transition: Fields = { ...authored, type: authored.preset };
    return { type: authored.preset, mode: 'direct' as const, matches, transition };
  }
  const objectMode = type === 'morph' && (authored.morphOption ?? 'byObject') === 'byObject';
  const textMode = type === 'morph' && (authored.morphOption === 'byWord' || authored.morphOption === 'byChar');
  if (objectMode || textMode) {
    const tokens: PptxTextMatch[] = [];
    const words = authored.morphOption === 'byWord';
    const segmenter = textMode ? new Intl.Segmenter('zh', { granularity:words ? 'word' : 'grapheme' }) : undefined;
    // Numeric drawing IDs are slide-local. Reject ambiguous names on either
    // side, including repeated default names. Group children use local frames.
    const unique = (items: readonly Fields[]) => {
      const map = new Map<string, MorphObject | undefined>();
      for (const item of items) {
        if (item.hidden || typeof item.name !== 'string' || !item.name.trim() || typeof item.id !== 'string') continue;
        const key = item.type + '\0' + item.name;
        map.set(key, map.has(key) ? undefined : {
          id: item.id, type: typeof item.type === 'string' ? item.type : undefined,
          text: typeof item.text === 'string' ? item.text : undefined,
          rotation: typeof item.rotation === 'number' ? item.rotation : undefined,
          bounds: isBox(item.bounds) ? item.bounds : undefined,
        });
      }
      return map;
    };
    const sources = unique(previous);
    function isBox(v: unknown): v is { x: number; y: number; width: number; height: number } {
      return isObject(v) && finite(v.x) && finite(v.y) && finite(v.width) && finite(v.height) && v.width > 0 && v.height > 0;
    }
    for (const [key, target] of unique(incoming)) {
      const source = sources.get(key);
      if (!target || !source || source.rotation !== target.rotation) continue;
      const a = source.bounds, b = target.bounds;
      if (!a || !b) continue;
      if (segmenter) {
        if (source.type === 'shape') matchText(source, target, segmenter, tokens);
        continue;
      }
      const dx = ((a.x - b.x) + (a.width - b.width) / 2) / b.width;
      const dy = ((a.y - b.y) + (a.height - b.height) / 2) / b.height;
      matches.push({ from: String(source.id), to: String(target.id),
        translate: dx * 100 + '% ' + dy * 100 + '%', scale: a.width / b.width + ' ' + a.height / b.height });
    }
    if (tokens.length) return { type, mode: words ? 'word' as const : 'character' as const, matches:tokens, transition:authored };
    if (matches.length) return { type, mode: 'object' as const, matches, transition: authored };
  }
  const reason = objectMode ? 'no-unique-pair' : textMode ? 'no-text-pair' : 'unsupported-effect';
  const transition: Fields = playable.has(String(fallback.type)) ? fallback : { type: 'fade', durationMs: pptxTransitionDuration(authored) };
  return { type: String(transition.type), mode: fallback === transition ? 'authored-fallback' as const : 'fade' as const, reason, matches, transition };
}
