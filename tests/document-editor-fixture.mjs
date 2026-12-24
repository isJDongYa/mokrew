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
export function documentEditorFixture(t, formats) {
  const prior = Object.getOwnPropertyDescriptor(globalThis, 'document');
  t.after(() => prior ? Object.defineProperty(globalThis, 'document', prior) : delete globalThis.document);
  const documentEditors = JSON.stringify(formats);
  Object.defineProperty(globalThis, 'document', {
    configurable: true, value: { documentElement: { dataset: { documentEditors } } },
  });
}
