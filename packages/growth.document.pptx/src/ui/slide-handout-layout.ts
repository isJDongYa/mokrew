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
// The paper and the handout master use the same slots, including empty
// slots on the last sheet. A portrait or landscape slide fits either axis.
export function configureHandoutGrid(grid: HTMLElement, count: number, width: number, height: number, order: unknown = 'row') {
  const columns = count >= 9 ? 3 : count >= 4 ? 2 : 1;
  const rows = Math.ceil(count / columns);
  grid.dataset.handoutCount = String(count);
  grid.style.gridAutoFlow = order === 'column' ? 'column' : 'row';
  grid.style.gridTemplateColumns = 'repeat(' + columns + ', minmax(0, 1fr))';
  grid.style.gridTemplateRows = 'repeat(' + rows + ', minmax(0, 1fr))';
  grid.style.setProperty('--slot-aspect', String(width / height / rows));
  grid.style.setProperty('--slot-gaps', String((rows - 1) * 8) + 'px');
}
