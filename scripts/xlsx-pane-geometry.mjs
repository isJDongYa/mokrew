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
// Executed in the renderer. A pane can have its own zoom inside a zoomed grid.
// Express both frozen rules in the same viewport pixels as cell rectangles.
export function frozenEdges(layer, viewport) {
  const frame = layer.getBoundingClientRect();
  const zoom = layer.currentCSSZoom;
  const rule = pseudo => {
    const css = getComputedStyle(layer, pseudo);
    if (css.content === 'none') return null;
    return {
      left: frame.left - viewport.left + parseFloat(css.left) * zoom,
      top: frame.top - viewport.top + parseFloat(css.top) * zoom,
      width: parseFloat(css.width) * zoom,
      height: parseFloat(css.height) * zoom,
      events: css.pointerEvents,
    };
  };
  return { x:rule('::after'), y:rule('::before') };
}
