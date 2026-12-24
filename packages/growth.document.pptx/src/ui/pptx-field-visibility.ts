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
// Each dialog field wraps its control and caption in one label.
export function setFieldsHidden(hidden: boolean, ...controls: HTMLElement[]): void {
  for (const control of controls) {
    if (control.parentElement) control.parentElement.hidden = hidden;
  }
}
