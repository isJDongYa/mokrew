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
declare module 'utif' {
  interface Directory {
    width?: number;
    height?: number;
    data?: Uint8Array;
  }
  const utif: {
    decode(bytes: ArrayBuffer): Directory[];
    decodeImage(bytes: ArrayBuffer, page: Directory): void;
    toRGBA8(page: Directory): Uint8Array;
  };
  export default utif;
}
