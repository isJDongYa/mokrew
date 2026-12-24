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
import { type Buffer, type CellPatch } from './buffer.js';
import { hasAnsiStyle, mergeStyle, styleEquals, styleToAnsi, type Style, type StyleRenderOptions } from './style.js';

export interface RenderAnsiOptions extends StyleRenderOptions {
  baseStyle?: Style;
}

export function renderAnsi(
  buffer: Buffer,
  patches: CellPatch[] = buffer.patches(),
  options: RenderAnsiOptions = {},
): string {
  if (!patches.some(patch => !patch.cell.continuation)) return '';
  let output = '';
  let activeStyle = options.baseStyle ?? {};
  if (hasAnsiStyle(activeStyle, options)) {
    output += styleToAnsi(activeStyle, options);
  }

  let expectedX = -1;
  let expectedY = -1;
  for (const patch of patches) {
    if (patch.cell.continuation) continue;
    if (patch.x !== expectedX || patch.y !== expectedY) output += moveCursor(patch.x, patch.y);
    const cellStyle = options.baseStyle ? mergeStyle(options.baseStyle, patch.cell.style) : patch.cell.style;
    if (!styleEquals(activeStyle, cellStyle)) {
      if (hasAnsiStyle(activeStyle, options)) output += '\x1b[0m';
      const ansi = styleToAnsi(cellStyle, options);
      if (ansi) output += ansi;
      activeStyle = cellStyle;
    }
    output += patch.cell.symbol || ' ';
    expectedX = patch.x + patch.cell.width;
    expectedY = patch.y;
  }

  if (hasAnsiStyle(activeStyle, options)) output += '\x1b[0m';
  return output;
}

function moveCursor(x: number, y: number): string {
  return `\x1b[${y + 1};${x + 1}H`;
}
