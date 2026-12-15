export const optionalAnimationFields = ['triggerShapeId', 'repeatTimes', 'accelerate', 'decelerate', 'autoReverse', 'color', 'motionPath', 'paragraphBuild'] as const;

export function validatePptxAnimationSettings(source: Record<string, unknown>, preset: string) {
  const checked: Record<string, string | number | boolean | null> = {};
  if (source.autoReverse !== undefined) {
    if (typeof source.autoReverse !== 'boolean' && source.autoReverse !== null) throw new TypeError('PPTX autoReverse must be boolean or null');
    checked.autoReverse = source.autoReverse;
  }
  for (const field of ['repeatTimes', 'accelerate', 'decelerate'] as const) {
    const value = source[field];
    if (value === undefined) continue;
    if (value === null) {
      checked[field] = null;
      continue;
    }
    const maximum = field === 'repeatTimes' ? 1000 : 100;
    if (typeof value !== 'number' || !Number.isFinite(value) || value < (field === 'repeatTimes' ? 1 : 0) || value > maximum) {
      throw new RangeError(`PPTX ${field} must be within its allowed range`);
    }
    checked[field] = value;
  }
  if (Number(checked.accelerate ?? 0) + Number(checked.decelerate ?? 0) > 100) {
    throw new RangeError('PPTX acceleration and deceleration must total at most 100 percent');
  }
  if (source.color !== undefined) {
    if (preset !== 'change-fill-color' || typeof source.color !== 'string' || !/^#[0-9a-f]{6}$/iu.test(source.color)) {
      throw new TypeError('PPTX animation color must be a six-digit RGB color on a fill effect');
    }
    checked.color = source.color.toUpperCase();
  }
  if (source.motionPath !== undefined) {
    if (preset !== 'motion-path' || typeof source.motionPath !== 'string' || !validPath(source.motionPath)) {
      throw new TypeError('PPTX motion path must use normalized M, L, C, Z and E commands');
    }
    checked.motionPath = source.motionPath.trim().replace(/\s+/gu, ' ').toUpperCase();
  }
  if (source.paragraphBuild !== undefined) {
    if (source.paragraphBuild !== null && source.paragraphBuild !== 'p' && source.paragraphBuild !== 'allAtOnce') {
      throw new TypeError('PPTX paragraph build must be p, allAtOnce or null');
    }
    checked.paragraphBuild = source.paragraphBuild;
  }
  return checked;
}

function validPath(value: string): boolean {
  if (value.length > 24_000) return false;
  const tokens = value.trim().toUpperCase().split(/\s+/u);
  if (tokens[0] !== 'M' || tokens.at(-1) !== 'E') return false;
  const coordinates: Readonly<Record<string, number>> = { M: 2, L: 2, C: 6, Z: 0 };
  for (let index = 0; index < tokens.length - 1;) {
    const length = coordinates[tokens[index++]!];
    if (length === undefined || index + length >= tokens.length) return false;
    for (let point = 0; point < length; point++) {
      const token = tokens[index++]!;
      if (!/^[+-]?(?:\d*\.\d+|\d+(?:\.\d*)?)$/u.test(token) || Math.abs(Number(token)) > 10) return false;
    }
  }
  return true;
}
