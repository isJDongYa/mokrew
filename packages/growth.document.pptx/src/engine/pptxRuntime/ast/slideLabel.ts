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
// An ordinal belongs to the current roster, not to an immutable slide node.
// Only pages with no authored cSld/@name follow their current position.
export function pptxSlideLabel(slide: { name?: string; inferredName?: boolean }, position: number) {
  return slide.inferredName ? `Slide ${position + 1}` : slide.name;
}
