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
export function safeFilename(value: string, fallback: string): string {
  return value.replace(/[\x00-\x1f\x7f\/:*?"<>|]/gu, '_').trim().replace(/^[.]+|[.]+$/gu, '').slice(0, 120) || fallback;
}
export function downloadFile(asset: Blob, filename: string, releaseAfter = 2000): void {
  const url = URL.createObjectURL(asset);
  try {
    const link = document.createElement('a');
    link.href = url;
    link.download = filename;
    link.click();
  } finally {
    // The browser consumes the URL asynchronously after the click.
    setTimeout(() => URL.revokeObjectURL(url), releaseAfter);
  }
}
