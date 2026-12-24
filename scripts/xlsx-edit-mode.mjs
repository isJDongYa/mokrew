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
// The grid uses a darker outline than the ribbon so it stays readable on white cells.
export function sheetOutlineColor(evaluate) {
  return evaluate(`(() => {
    const style = document.createElement('span').style;
    style.color = getComputedStyle(document.querySelector('.worksheet')).getPropertyValue('--sheet-active-outline');
    return style.color;
  })()`);
}

// A template can already be open as an editable workbook.
export async function editWorkbook({ hit, evaluate, ui, until }) {
  const editable = () => evaluate('Boolean(' + ui('.worksheet-formula-editing') + ')');
  if (!await editable()) await hit('open workbook edit ribbon', 'button.document-mode[aria-label="编辑"]');
  await until(editable, 'editable worksheet and formula bar');
}

export async function startContinuousPainter({ mousePoint, call, evaluate, until, ui }) {
  const point = await mousePoint('.document-ribbon button[aria-label="格式刷"]:not(:disabled)');
  for (const clickCount of [1, 2]) {
    for (const type of ['mousePressed', 'mouseReleased']) {
      await call('Input.dispatchMouseEvent', { type, ...point, button: 'left', buttons: type === 'mousePressed' ? 1 : 0, clickCount });
    }
    await evaluate('new Promise(done => requestAnimationFrame(() => requestAnimationFrame(() => done(true))))');
  }
  await until(() => evaluate('Boolean(' + ui('.worksheet-grid[data-format-painter=persistent]') + ')'),
    'double-clicking the format painter keeps it active');
}
