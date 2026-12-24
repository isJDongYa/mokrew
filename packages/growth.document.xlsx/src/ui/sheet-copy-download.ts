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
import { downloadFile } from '@mokrew/workbench/ui/download';
import { decodeBase64 } from '@mokrew/workbench/ui/values';

export function downloadSheetCopy(filename: string, base64: string) {
  const type = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet';
  downloadFile(new Blob([decodeBase64(base64)], { type }), filename, 30_000);
}
