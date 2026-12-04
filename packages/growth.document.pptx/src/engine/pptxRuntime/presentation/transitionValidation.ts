// @ts-nocheck
// Ported from Echo Ink Studio echoink.growth.document.pptx/src/pptxRuntime/presentation/transitionValidation.mjs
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

const TRANSITION_EFFECT_SCHEMAS = Object.freeze({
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

export function validatePptxTransitionEffect(transition) {
  const type = transition?.type;
  if (typeof type !== 'string' || type.length === 0) throw new TypeError('PPTX transition.type must be a non-empty string');
  if (!STANDARD_TRANSITION_TYPES.has(type)) throw new TypeError(`PPTX transition type is unsupported: ${type}`);
  const schema = TRANSITION_EFFECT_SCHEMAS[type];
  validateEnumProperty(transition, type, schema, 'direction');
  validateEnumProperty(transition, type, schema, 'orientation');
  validateBooleanProperty(transition, type, schema, 'throughBlack');
  validateSpokes(transition, type, schema);
  return type;
}

function validateEnumProperty(transition, type, schema, property) {
  if (transition[property] === undefined) return;
  const values = schema[property];
  if (!values) throw new TypeError(`PPTX ${type} transition does not support ${property}`);
  if (!values.has(transition[property])) {
    throw new TypeError(`PPTX ${type} transition ${property} is invalid: ${transition[property]}`);
  }
}

function validateBooleanProperty(transition, type, schema, property) {
  if (transition[property] === undefined) return;
  if (!schema[property]) throw new TypeError(`PPTX ${type} transition does not support ${property}`);
  if (typeof transition[property] !== 'boolean') {
    throw new TypeError(`PPTX ${type} transition ${property} must be boolean`);
  }
}

function validateSpokes(transition, type, schema) {
  if (transition.spokes === undefined) return;
  if (!schema.spokes) throw new TypeError(`PPTX ${type} transition does not support spokes`);
  if (!Number.isInteger(transition.spokes) || transition.spokes < 0 || transition.spokes > 0xFFFFFFFF) {
    throw new TypeError(`PPTX wheel transition spokes must be an unsigned integer: ${transition.spokes}`);
  }
}
