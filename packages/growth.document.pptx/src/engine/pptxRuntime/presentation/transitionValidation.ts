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
import type { ProjectedTransition } from '../ast/transitionMarkup.js';

type TransitionSchema = Readonly<Record<string, ReadonlySet<string> | true>>;

export const PPTX_STANDARD_TRANSITION_TYPES = Object.freeze([
  'blinds', 'checker', 'circle', 'comb', 'cover', 'cut', 'diamond', 'dissolve', 'fade', 'newsflash',
  'none', 'plus', 'pull', 'push', 'random', 'randomBar', 'split', 'strips', 'wedge', 'wheel', 'wipe', 'zoom',
]);

const STANDARD_TRANSITION_TYPES = new Set(PPTX_STANDARD_TRANSITION_TYPES);
const SIDE_DIRECTIONS = new Set(['l', 'u', 'r', 'd']);
const CORNER_DIRECTIONS = new Set(['lu', 'ru', 'ld', 'rd']);
const EIGHT_DIRECTIONS = new Set([...SIDE_DIRECTIONS, ...CORNER_DIRECTIONS]);
const ORIENTATIONS = new Set(['horz', 'vert']);
const IN_OUT_DIRECTIONS = new Set(['out', 'in']);

const TRANSITION_EFFECT_SCHEMAS: Readonly<Record<string, TransitionSchema>> = Object.freeze({
  blinds: Object.freeze({ direction: ORIENTATIONS }),
  checker: Object.freeze({ direction: ORIENTATIONS }),
  circle: Object.freeze({}),
  comb: Object.freeze({ direction: ORIENTATIONS }),
  cover: Object.freeze({ direction: EIGHT_DIRECTIONS }),
  cut: Object.freeze({ throughBlack: true }),
  diamond: Object.freeze({}),
  dissolve: Object.freeze({}),
  fade: Object.freeze({ throughBlack: true }),
  newsflash: Object.freeze({}),
  none: Object.freeze({}),
  plus: Object.freeze({}),
  pull: Object.freeze({ direction: EIGHT_DIRECTIONS }),
  push: Object.freeze({ direction: SIDE_DIRECTIONS }),
  random: Object.freeze({}),
  randomBar: Object.freeze({ direction: ORIENTATIONS }),
  split: Object.freeze({ direction: IN_OUT_DIRECTIONS, orientation: ORIENTATIONS }),
  strips: Object.freeze({ direction: CORNER_DIRECTIONS }),
  wedge: Object.freeze({}),
  wheel: Object.freeze({ spokes: true }),
  wipe: Object.freeze({ direction: SIDE_DIRECTIONS }),
  zoom: Object.freeze({ direction: IN_OUT_DIRECTIONS }),
});

// MS-PPTX §§5.1, 5.2. The file format also permits effects for which
// slideshow playback uses the fallback supplied by the author.
const LEFT_RIGHT = new Set(['l', 'r']);
const SIDE = { direction: SIDE_DIRECTIONS };
const HORIZONTAL = { direction: LEFT_RIGHT };
const ORIENTED = { direction: ORIENTATIONS };
const EXTENSIONS = Object.freeze({
  conveyor: HORIZONTAL, ferris: HORIZONTAL, flip: HORIZONTAL, gallery: HORIZONTAL, switch: HORIZONTAL,
  doors: ORIENTED, window: ORIENTED,
  flash: {}, honeycomb: {}, pan: SIDE, vortex: SIDE,
  warp: { direction: IN_OUT_DIRECTIONS },
  flythrough: { direction: IN_OUT_DIRECTIONS, hasBounce: true },
  glitter: { direction: SIDE_DIRECTIONS, pattern: new Set(['diamond', 'hexagon']) },
  prism: { ...SIDE, isContent: true, isInverted: true },
  reveal: { ...HORIZONTAL, throughBlack: true },
  ripple: { direction: new Set([...CORNER_DIRECTIONS, 'center']) },
  shred: { direction: IN_OUT_DIRECTIONS, pattern: new Set(['strip', 'rectangle']) },
  wheelReverse: { spokes: true },
  prstTrans: { invX: true, invY: true, preset: new Set(['fallOver', 'drape', 'curtains', 'wind', 'prestige', 'fracture',
    'crush', 'peelOff', 'pageCurlDouble', 'pageCurlSingle', 'airplane', 'origami']) },
  morph: {},
} as const);
const EXTENSION_FLAGS: readonly (keyof ProjectedTransition)[] = ['isContent', 'isInverted', 'invX', 'invY', 'hasBounce'];
const EXTENSION_ATTRIBUTES: Readonly<Record<string, string>> = { direction: 'dir', throughBlack: 'thruBlk', preset: 'prst' };
export const pptx2010TransitionAttributes = Object.freeze(Object.fromEntries(Object.entries(EXTENSIONS)
  .filter(([key]) => !['prstTrans', 'morph'].includes(key))
  .map(([key, schema]) => [key, Object.freeze(Object.fromEntries(
    Object.keys(schema).map(name => [name, EXTENSION_ATTRIBUTES[name] ?? name])))])));

export function editablePptxExtensionTransition(effect: Partial<ProjectedTransition> | undefined) {
  if (!effect) return false;
  return typeof effect.type === 'string' && Object.hasOwn(EXTENSIONS, effect.type)
    && (effect.type !== 'prstTrans' || EXTENSIONS.prstTrans.preset.has(effect.preset ?? ''));
}

export function validatePptxExtensionTransition(effect: Partial<ProjectedTransition> | undefined) {
  if (!effect) return;
  const schemas: Readonly<Record<string, TransitionSchema>> = EXTENSIONS;
  const schema = effect.type && Object.hasOwn(schemas, effect.type) ? schemas[effect.type] ?? {} : {};
  for (const key of EXTENSION_FLAGS) validateBooleanProperty(effect, effect.type, schema, key);
  validateEnumProperty(effect, effect.type, schema, 'pattern');
  if (effect.preset !== undefined && effect.type !== 'prstTrans') throw new TypeError('PPTX preset requires prstTrans');
  if (!editablePptxExtensionTransition(effect)) return;
  validateEnumProperty(effect, effect.type, schema, 'direction');
  validateEnumProperty(effect, effect.type, schema, 'orientation');
  validateBooleanProperty(effect, effect.type, schema, 'throughBlack');
  validateSpokes(effect, effect.type, schema);
}

// A type change is a replacement of the effect child. The slide timing and
// sound belong to the parent transition, not to the old effect.
export function patchPptxTransition(previous: import('../ast/transitionMarkup.js').ProjectedTransition | undefined, patch: Partial<import('../ast/transitionMarkup.js').ProjectedTransition>): Partial<import('../ast/transitionMarkup.js').ProjectedTransition> {
  const prior = patch.type === undefined || patch.type === previous?.type ? previous :
    Object.fromEntries(Object.entries(previous ?? {}).filter(([name]) =>
      ['durationMs', 'advanceAfterMs', 'advanceOnClick', 'speed', 'sound', 'stopSound'].includes(name)));
  return Object.fromEntries(Object.entries({ type: 'none', ...prior, ...patch }).filter(([, value]) => value !== null));
}

export function validatePptxTransitionEffect(transition: Partial<ProjectedTransition>) {
  const type = transition?.type;
  if (typeof type !== 'string' || type.length === 0) throw new TypeError('PPTX transition.type must be a non-empty string');
  if (!STANDARD_TRANSITION_TYPES.has(type)) throw new TypeError(`PPTX transition type is unsupported: ${type}`);
  const schema = TRANSITION_EFFECT_SCHEMAS[type] ?? {};
  validateEnumProperty(transition, type, schema, 'direction');
  validateEnumProperty(transition, type, schema, 'orientation');
  validateBooleanProperty(transition, type, schema, 'throughBlack');
  validateSpokes(transition, type, schema);
  return type;
}

function validateEnumProperty(transition: Partial<ProjectedTransition>, type: string | undefined, schema: TransitionSchema, property: keyof ProjectedTransition) {
  if (transition[property] === undefined) return;
  const values = schema[property];
  if (!values || values === true) throw new TypeError(`PPTX ${type} transition does not support ${property}`);
  const value = transition[property];
  if (typeof value !== 'string' || !values.has(value)) {
    throw new TypeError(`PPTX ${type} transition ${property} is invalid: ${transition[property]}`);
  }
}

function validateBooleanProperty(transition: Partial<ProjectedTransition>, type: string | undefined, schema: TransitionSchema, property: keyof ProjectedTransition) {
  if (transition[property] === undefined) return;
  if (!schema[property]) throw new TypeError(`PPTX ${type} transition does not support ${property}`);
  if (typeof transition[property] !== 'boolean') {
    throw new TypeError(`PPTX ${type} transition ${property} must be boolean`);
  }
}

function validateSpokes(transition: Partial<ProjectedTransition>, type: string | undefined, schema: TransitionSchema) {
  if (transition.spokes === undefined) return;
  if (!schema.spokes) throw new TypeError(`PPTX ${type} transition does not support spokes`);
  if (!Number.isInteger(transition.spokes) || transition.spokes < 0 || transition.spokes > 0xFFFFFFFF) {
    throw new TypeError(`PPTX wheel transition spokes must be an unsigned integer: ${transition.spokes}`);
  }
}
