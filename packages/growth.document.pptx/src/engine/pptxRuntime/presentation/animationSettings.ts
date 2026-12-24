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
import { itemAt } from '@mokrew/contracts/field-values';
import { pptxEffectPreset } from '@mokrew/pptx-shared/pptx-timeline';
export const optionalAnimationFields = ['triggerShapeId', 'repeatTimes', 'accelerate', 'decelerate', 'bounceEnd', 'presetBounceEnd', 'autoReverse', 'color', 'motionPath', 'paragraphBuild', 'paragraphStart', 'paragraphEnd', 'textIntervalMs'] as const;

export function validatePptxAnimationSettings(source: Pick<import('../presentationTypes.js').PresentationEdit, typeof optionalAnimationFields[number]>, preset: string) {
  const checked: {
    autoReverse?: boolean | null;
    repeatTimes?: number | null;
    accelerate?: number | null;
    decelerate?: number | null;
    bounceEnd?: number | null;
    presetBounceEnd?: number | null;
    color?: string;
    motionPath?: string;
    textIntervalMs?: number | null;
    paragraphBuild?: 'p' | 'allAtOnce' | null;
    paragraphStart?: number | null;
    paragraphEnd?: number | null;
  } = {};
  if (source.autoReverse !== undefined) {
    if (typeof source.autoReverse !== 'boolean' && source.autoReverse !== null) throw new TypeError('PPTX autoReverse must be boolean or null');
    checked.autoReverse = source.autoReverse;
  }
  for (const field of ['repeatTimes', 'accelerate', 'decelerate', 'bounceEnd', 'presetBounceEnd'] as const) {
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
    if (!pptxEffectPreset(preset)?.colorAttribute || typeof source.color !== 'string' || !/^#[0-9a-f]{6}$/iu.test(source.color)) {
      throw new TypeError('PPTX animation color must be a six-digit RGB color on a color effect');
    }
    checked.color = source.color.toUpperCase();
  }
  if (source.motionPath !== undefined) {
    if (preset !== 'motion-path' || typeof source.motionPath !== 'string' || !validPath(source.motionPath)) {
      throw new TypeError('PPTX motion path must use normalized M, L, C, Z and E commands');
    }
    checked.motionPath = source.motionPath.trim().replace(/\s+/gu, ' ').replace(/e$/u,'E');
  }
  if(source.textIntervalMs !== undefined) {
    const ms=source.textIntervalMs;
    if(ms!==null && (typeof ms!=='number'||!Number.isSafeInteger(ms)||ms<0||ms>2147483647)) {
      throw new TypeError('PPTX textIntervalMs must be a nonnegative whole number of milliseconds');
    }
    checked.textIntervalMs=ms;
  }
  if (source.paragraphStart !== undefined || source.paragraphEnd !== undefined) {
    const start=source.paragraphStart,end=source.paragraphEnd===undefined?start:source.paragraphEnd;
    if(start===null && end===null) checked.paragraphStart=checked.paragraphEnd=null;
    else {
      if(typeof start!=='number' || !Number.isSafeInteger(start) || start<0 ||
          typeof end!=='number' || !Number.isSafeInteger(end) || end<start) {
        throw new RangeError('PPTX paragraph animation requires a valid inclusive range');
      }
      checked.paragraphStart=start;
      checked.paragraphEnd=end;
    }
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
    const length = coordinates[itemAt(tokens, index++)];
    if (length === undefined || index + length >= tokens.length) return false;
    for (let point = 0; point < length; point++) {
      const token = itemAt(tokens, index++);
      if (!/^[+-]?(?:\d*\.\d+|\d+(?:\.\d*)?)$/u.test(token) || Math.abs(Number(token)) > 10) return false;
    }
  }
  return true;
}
