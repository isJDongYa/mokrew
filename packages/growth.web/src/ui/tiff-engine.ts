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
import utif from 'utif';

export function openTiff(bytes: ArrayBuffer) {
  const pages = utif.decode(bytes);
  return {
    pages: pages.length,
    image(index: number): ImageData {
      const page = pages[index];
      if (!page) throw new Error('TIFF 页码无效');
      try {
        utif.decodeImage(bytes, page);
        const { width, height } = page;
        const pixels = utif.toRGBA8(page);
        if (!width || !height || pixels.length !== width * height * 4) throw new Error('TIFF 图像尺寸无效');
        return new ImageData(new Uint8ClampedArray(pixels), width, height);
      } finally {
        delete page.data;
      }
    },
  };
}
