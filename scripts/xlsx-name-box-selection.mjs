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
// A rectangular name-box entry leaves the top-left cell active. The accessible
// description retains the entire selection even while Enter and Tab cycle within it.
export async function selectNameBoxRange({ pressEnter, evaluate, ui, until }, selector, range) {
  await pressEnter(selector, range);
  const first = range.split(':')[0];
  await until(async () => {
    const result = await evaluate('(() => { const box = ' + ui(selector) +
      '; return box && [box.value, box.getAttribute("aria-description")] })()');
    return result?.[0] === first && result[1] === range;
  }, 'active cell ' + first + ' and selected range ' + range);
}
