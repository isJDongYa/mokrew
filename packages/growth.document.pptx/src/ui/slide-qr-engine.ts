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
import { toDataURL } from 'qrcode';

export function encodeSlideQr(value: string): Promise<string> {
  return toDataURL(value, { errorCorrectionLevel: 'M', margin: 4, scale: 8 });
}
