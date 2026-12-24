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
export const PPTX_DRAWING_ACTION_DEFAULTS = Object.freeze({ history: true, highlightClick: false, endSound: false });

export const PPTX_RELATIVE_SHAPE_ACTIONS = Object.freeze({
  nextSlide: 'nextslide', previousSlide: 'previousslide', firstSlide: 'firstslide',
  lastSlide: 'lastslide', endShow: 'endshow',
});

type RelativeJump = keyof typeof PPTX_RELATIVE_SHAPE_ACTIONS;
function isRelativeJump(key: string): key is RelativeJump {
  return Object.hasOwn(PPTX_RELATIVE_SHAPE_ACTIONS, key);
}

type PowerPointAction =
  | { readonly kind: 'slide' }
  | { readonly kind: 'relative'; readonly jump: RelativeJump }
  | { readonly kind: 'lastViewed' | 'file' | 'media' | 'program' | 'none' | 'unknown' }
  | { readonly kind: 'slideNumber' | 'presentation'; readonly slideNumber: number }
  | { readonly kind: 'customShow'; readonly showId: string; readonly returnToPresentation: boolean }
  | { readonly kind: 'macro'; readonly name: string }
  | { readonly kind: 'ole'; readonly verb: number };

export type PptxDrawingAction = Readonly<{
  kind: 'external' | 'slide' | 'relative' | 'native' | 'unresolved';
  target?: string;
  targetSlideId?: string;
  requiresRebind?: true;
  jump?: RelativeJump;
  tooltip?: string;
  rawAction?: string;
  actionSetting?: PowerPointAction;
  targetFrame?: string;
  invalidUrl?: string;
  history: boolean;
  highlightClick: boolean;
  endSound: boolean;
  relationshipId?: string;
  relationshipType?: string;
  relationshipTargetMode?: 'Internal' | 'External';
  relationshipTarget?: string;
  sound?: Readonly<{
    relationshipId?: string;
    name?: string;
    builtIn: boolean;
    partPath?: string;
    mimeType?: string;
    resourceId?: string;
  }>;
}>;

export function readPptxActionSetting(raw: string | undefined): PowerPointAction | undefined {
  if (!raw) return undefined;
  if (raw === 'ppaction://hlinksldjump') return Object.freeze({ kind: 'slide' });
  if (raw === 'ppaction://hlinkfile') return Object.freeze({ kind: 'file' });
  if (raw === 'ppaction://media') return Object.freeze({ kind: 'media' });
  if (raw === 'ppaction://program') return Object.freeze({ kind: 'program' });
  if (raw === 'ppaction://noaction') return Object.freeze({ kind: 'none' });
  const relative = /^ppaction:\/\/hlinkshowjump\?jump=(.+)$/u.exec(raw)?.[1];
  if (relative) {
    if (relative === 'lastslideviewed') return Object.freeze({ kind: 'lastViewed' });
    const selection = Object.entries(PPTX_RELATIVE_SHAPE_ACTIONS).find(([, value]) => value === relative);
    if (selection && isRelativeJump(selection[0])) return Object.freeze({ kind: 'relative', jump: selection[0] });
    const slideNumber = integer(relative);
    if (slideNumber !== undefined) return Object.freeze({ kind: 'slideNumber', slideNumber });
  }
  const show = /^ppaction:\/\/customshow\?id=(\d+)(?:&return=(true|false))?$/u.exec(raw);
  if (show?.[1]) return Object.freeze({ kind: 'customShow', showId: show[1], returnToPresentation: show[2] === 'true' });
  const presentation = integer(/^ppaction:\/\/hlinkpres\?slideindex=(\d+)$/u.exec(raw)?.[1]);
  if (presentation !== undefined) return Object.freeze({ kind: 'presentation', slideNumber: presentation });
  const macro = /^ppaction:\/\/macro\?name=(.+)$/u.exec(raw)?.[1];
  if (macro) return Object.freeze({ kind: 'macro', name: macro });
  const ole = integer(/^ppaction:\/\/ole\?verb=(-?\d+)$/u.exec(raw)?.[1], true);
  if (ole !== undefined) return Object.freeze({ kind: 'ole', verb: ole });
  return Object.freeze({ kind: 'unknown' });
}

function integer(value: string | undefined, signed = false): number | undefined {
  if (value === undefined || !(signed ? /^-?\d+$/u : /^\d+$/u).test(value)) return undefined;
  const numeric = Number(value);
  return Number.isSafeInteger(numeric) ? numeric : undefined;
}


// File actions are serialized as inert presentation metadata. They never
// enter the web-link opener or the document resource reader.
export function localPptxFileAction(value: unknown): string {
  if (typeof value !== 'string' || value.length > 2048 || !/^file:\/\/\/(?!\/)/iu.test(value)
    || /[\\\u0000-\u001f\u007f]|%(?:0[0-9a-f]|1[0-9a-f]|7f|5c|2f)/iu.test(value)) {
    throw new TypeError('Expected an absolute local file URI');
  }
  const parsed = new URL(value);
  if (parsed.protocol !== 'file:' || parsed.hostname || parsed.pathname.length < 2 || parsed.search) {
    throw new TypeError('Only a local file can be linked');
  }
  return parsed.href;
}
