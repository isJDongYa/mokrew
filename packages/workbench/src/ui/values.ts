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
import { itemAt } from '@mokrew/contracts/field-values';
export type PrintablePage = { node: HTMLElement; width: number; height: number };
export type Caption = readonly [chinese: string, english: string];

export const officeLabel = (app: { readonly language: string }, caption: Caption): string => caption[app.language.startsWith('zh') ? 0 : 1];

export const officePoints = (value: unknown): string => typeof value === 'number' && Number.isFinite(value) ? value + 'pt' : '';

export function officeLinkTarget(value: string): string | undefined {
  try {
    const url = new URL(value);
    if (['http:', 'https:', 'mailto:'].includes(url.protocol)) return url.href;
  } catch { /* Only absolute links can be opened. */ }
  return undefined;
}

// Encode all fragments together so a partial three-byte group continues into the next fragment.
export function encodeBase64(...parts: Uint8Array[]): string {
  let binary = '';
  for (const bytes of parts) {
    for (let offset = 0; offset < bytes.length; offset += 8192) {
      binary += String.fromCharCode(...bytes.subarray(offset, offset + 8192));
    }
  }
  return btoa(binary);
}

export function blobBase64(blob: Blob): Promise<string> {
  return new Promise((resolve, reject) => {
    const reader = new FileReader();
    reader.onload = () => resolve(itemAt(String(reader.result).split(',', 2), 1));
    reader.onerror = () => reject(reader.error);
    reader.readAsDataURL(blob);
  });
}

export function decodeBase64(base64: string): Uint8Array<ArrayBuffer> {
  const binary = atob(base64);
  const bytes = new Uint8Array(binary.length);
  for (let i = 0; i < binary.length; ++i) bytes[i] = binary.charCodeAt(i);
  return bytes;
}
