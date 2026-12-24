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
type Shape = 'arrow' | 'flag' | 'light' | 'framedLight' | 'diamond' | 'triangle' | 'symbol' | 'plainSymbol' | 'rating' | 'quarters';
type Glyph = { shape: Shape; color: string; angle?: number; mark?: string; progress?: number };

const red = '#ce493e';
const amber = '#dfac40';
const green = '#428b5e';
const gray = '#5f6871';
const blue = '#367ba9';
const signals = [red, amber, green];
const signalGlyphs = (shape: Shape, colors = signals) => colors.map(color => ({ shape, color }));
const arrows = (count: number, grayscale = false): Glyph[] => {
  const angles = count === 3 ? [180, 90, 0] : count === 4 ? [180, 135, 45, 0] : [180, 135, 90, 45, 0];
  return angles.map((angle, index) => ({
    shape: 'arrow', angle, color: grayscale ? gray : index === 0 ? red : index === angles.length - 1 ? green : amber,
  }));
};
const ratings = (count: number): Glyph[] => Array.from({ length: count }, (_, index) => ({
  shape: 'rating', color: blue, progress: count === 4 ? index + 1 : index,
}));
const symbols = (shape: Shape): Glyph[] => signals.map((color, index) => ({
  shape, color, ...optionalField('mark', ['×', '!', '✓'][index]),
}));
const palettes: Record<string, readonly Glyph[]> = {
  '3Arrows': arrows(3), '3ArrowsGray': arrows(3, true),
  '3Flags': signalGlyphs('flag'),
  '3TrafficLights1': signalGlyphs('light'), '3TrafficLights2': signalGlyphs('framedLight'),
  '3Signs': [{ shape: 'diamond', color: red }, { shape: 'triangle', color: amber }, { shape: 'light', color: green }],
  '3Symbols': symbols('symbol'), '3Symbols2': symbols('plainSymbol'),
  '4Arrows': arrows(4), '4ArrowsGray': arrows(4, true),
  '4RedToBlack': signalGlyphs('light', ['#25282a', '#9b9fa1', '#ed9195', '#c9352d']),
  '4Rating': ratings(4), '4TrafficLights': signalGlyphs('light', [gray, ...signals]),
  '5Arrows': arrows(5), '5ArrowsGray': arrows(5, true),
  '5Rating': ratings(5),
  '5Quarters': Array.from({ length: 5 }, (_, progress) => ({ shape: 'quarters', color: '#56616b', progress })),
};

export function sheetConditionalIcon(document: Document, set: string, index: number, count: number, scale: number): HTMLElement | undefined {
  const glyph = palettes[set]?.[index];
  if (!glyph) return undefined;
  const node = document.createElement('span');
  node.className = 'worksheet-conditional-icon';
  node.dataset.iconSet = set;
  node.dataset.iconIndex = String(index);
  node.dataset.iconShape = glyph.shape;
  node.style.transform = 'translateY(-50%) scale(' + scale + ')';
  node.style.setProperty('--worksheet-icon-color', glyph.color);
  node.setAttribute('role', 'img');
  node.setAttribute('aria-label', set + ' ' + (index + 1) + '/' + count);
  const icon = document.createElement('i');
  icon.className = 'worksheet-icon-' + glyph.shape;
  icon.setAttribute('aria-hidden', 'true');
  if (glyph.angle !== undefined) {
    node.dataset.iconAngle = String(glyph.angle);
    icon.style.rotate = glyph.angle + 'deg';
  }
  if (glyph.mark !== undefined) icon.textContent = glyph.mark;
  if (glyph.progress !== undefined) {
    node.dataset.iconProgress = String(glyph.progress);
    if (glyph.shape === 'rating') {
      for (let bar = 0; bar < 4; bar += 1) {
        const stem = document.createElement('span');
        stem.style.blockSize = 4 + bar * 2 + 'px';
        if (bar < glyph.progress) stem.dataset.filled = '';
        icon.append(stem);
      }
    } else icon.style.setProperty('--worksheet-icon-progress', glyph.progress * 90 + 'deg');
  }
  node.append(icon);
  return node;
}
