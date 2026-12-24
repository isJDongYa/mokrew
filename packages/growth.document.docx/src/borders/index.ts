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
import { unzipSync } from 'fflate';
import type { ImageCollection } from '@mokrew/contracts/server';
import type { Wiring } from '@mokrew/growth';
import type { ResourceContext } from '@mokrew/growth/module';

const archive = 'assets/ooxml-art-borders/OfficeOpenXML-WordprocessingMLArtBorders.zip';
const tile = /^[A-Za-z0-9]+_(?:top|bottom|left|right|topLeft|topRight|bottomLeft|bottomRight)\.png$/u;

export function start(_wiring: Wiring, { readResource }: ResourceContext): ImageCollection {
  const tiles = unzipSync(readResource(archive), { filter: item => tile.test(item.name) });
  return {
    image(name) {
      return tile.test(name) && Object.hasOwn(tiles, name) ? tiles[name]?.slice() : undefined;
    },
  };
}
