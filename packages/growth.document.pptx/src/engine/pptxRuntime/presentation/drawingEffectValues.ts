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
import { isList } from '@mokrew/contracts/field-values';
import { validateColor } from './editorXmlSupport.js';

export const pptxDrawingEffectOrder = Object.freeze(['blur', 'fillOverlay', 'glow', 'innerShdw', 'outerShdw', 'prstShdw', 'reflection', 'softEdge']);
const supported = new Set(['innerShdw', 'outerShdw', 'softEdge', 'glow', 'reflection']);

export const isPptxDrawingEffect = (effect: string | undefined): effect is string => typeof effect === 'string' && supported.has(effect);

function effectNumber(value: number | undefined, minimum: number, maximum: number, label: string) {
  if (typeof value !== 'number' || !Number.isFinite(value) || value < minimum || value > maximum) {
    throw new RangeError(`PPTX ${label} must be between ${minimum} and ${maximum}`);
  }
  return value;
}

export function normalizePptxDrawingEffect(effect: string, settings: NonNullable<import('../presentationTypes.js').PresentationEdit['settings']>) {
  if (!isPptxDrawingEffect(effect)) throw new TypeError('Unsupported PPTX drawing effect');
  if (!settings || typeof settings !== 'object' || isList(settings)) throw new TypeError('PPTX drawing effect settings are required');
  const unit = (value: number | undefined, max: number, label: string) => Math.round(effectNumber(value,0,max,label)*12700);
  const percentage = (value: number | undefined, label: string) => Math.round(effectNumber(value,0,100,label)*1000);
  const radius = unit(settings.radius,100,'blur radius');
  if (effect === 'softEdge') return { attrs:{ rad:radius } };
  if (effect === 'reflection') return { attrs:{
    blurRad:radius, dist:unit(settings.distance,400,'reflection distance'),
    dir:5400000, fadeDir:5400000, sy:-100000, algn:'bl', rotWithShape:1,
    stA:percentage(settings.opacity,'reflection opacity'), stPos:0, endA:0,
    endPos:Math.round(effectNumber(settings.extent,1,100,'reflection reach')*1000),
  } };
  const rgb = validateColor(settings.color).slice(1);
  const opacity = percentage(settings.opacity,'effect opacity');
  return {
    attrs:effect === 'glow' ? { rad:radius } : {
      blurRad:radius, dist:unit(settings.distance,400,'shadow distance'),
      dir:Math.round(effectNumber(settings.direction,0,360,'shadow direction')*60000)%21600000,
      ...(effect==='outerShdw'?{algn:'ctr',rotWithShape:1}:{}),
    },
    color:{ rgb,opacity },
  };
}

function fixed(value: number, places: number) {
  const precision = 10 ** places;
  return Math.round(value * precision) / precision;
}

export function pptxDrawingEffectAppearance(type: string, values: ReturnType<typeof normalizePptxDrawingEffect>) {
  const { attrs, color } = values;
  const required = (value: number | undefined) => {
    if (value === undefined) throw new Error('Missing PPTX drawing effect parameter: ' + type);
    return value;
  };
  const points = (value: number | undefined) => fixed(required(value) / 12_700, 4);
  const degrees = (value: number | undefined) => fixed(required(value) / 60_000, 6);
  const radius = points(attrs.rad ?? attrs.blurRad);
  if (type === 'softEdge') return Object.freeze({ type, radius });
  if (type === 'reflection') return Object.freeze({
    type, radius, distance: points(attrs.dist), direction: degrees(attrs.dir),
    fadeDirection: degrees(attrs.fadeDir), startOpacity: required(attrs.stA) / 1000, endOpacity: required(attrs.endA) / 1000,
    startPosition: required(attrs.stPos) / 1000, endPosition: required(attrs.endPos) / 1000, scaleX: 100, scaleY: required(attrs.sy) / 1000,
  });
  if (!color) throw new Error('Missing PPTX effect color: ' + type);
  const paint = { color: '#' + color.rgb, transparency: fixed(100 - color.opacity / 1000, 4) };
  return Object.freeze(type === 'glow' ? { type, radius, ...paint }
    : { type, radius, distance: points(attrs.dist), direction: degrees(attrs.dir), ...paint });
}
