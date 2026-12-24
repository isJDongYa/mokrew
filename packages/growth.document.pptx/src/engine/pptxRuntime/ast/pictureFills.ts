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
import { isObject } from '@mokrew/contracts/field-values';
export type PictureFillAsset = Readonly<{ mimeType: string; dataBase64: string }>;

type RelativeRectangle = Readonly<{ l: number; t: number; r: number; b: number }>;
type Tile = Readonly<{
  scaleX: number;
  scaleY: number;
  offsetX: number;
  offsetY: number;
  alignment: string;
  flip: string;
}>;
export type PictureFillPlacement = Readonly<
  { mode: 'stretch'; stretchBounds: RelativeRectangle } |
  { mode: 'tile'; tile: Tile }
>;
type PictureFillSource = Readonly<{
  kind: 'image';
  relationshipId?: string;
  resourceId?: string;
  partPath?: string;
  width?: number;
  height?: number;
  externalSource?: string;
  dpi?: number;
  rotateWithShape?: boolean;
  sourceBounds?: RelativeRectangle;
  transparency?: number;
  layeredOpacity?: boolean;
}>;
export type ShapePictureFill = PictureFillSource & PictureFillPlacement;
// Existing markup can omit placement details that a newly authored fill supplies.
export type PictureFillProjection = PictureFillSource & Readonly<{
  mode: 'tile' | 'stretch';
  stretchBounds?: RelativeRectangle;
  tile?: Omit<Tile, 'alignment' | 'flip'> & Partial<Pick<Tile, 'alignment' | 'flip'>>;
}>;

export const emptyPictureFillBounds = Object.freeze({ l: 0, t: 0, r: 0, b: 0 });

export function normalizePictureFillPlacement(input: unknown): PictureFillPlacement {
  const source = isObject(input) ? input : undefined;
  if (source?.mode === 'stretch') return Object.freeze({ mode: 'stretch', stretchBounds: emptyPictureFillBounds });
  if (source?.mode !== 'tile') throw new TypeError('PPTX picture fill requires a tile or stretch mode');
  const tile = isObject(source.tile) ? source.tile : undefined;
  return Object.freeze({
    mode: 'tile',
    tile: Object.freeze({
      scaleX: tileScale(tile?.scaleX, 'x'),
      scaleY: tileScale(tile?.scaleY, 'y'),
      offsetX: tileOffset(tile?.offsetX, 'x'),
      offsetY: tileOffset(tile?.offsetY, 'y'),
      alignment: tileChoice(tile?.alignment, ['tl', 't', 'tr', 'l', 'ctr', 'r', 'bl', 'b', 'br'], 'alignment'),
      flip: tileChoice(tile?.flip, ['none', 'x', 'y', 'xy'], 'flip mode'),
    }),
  });
}

function tileScale(value: unknown, axis: string): number {
  const scale = value === undefined ? 100 : value;
  if (typeof scale !== 'number' || !Number.isFinite(scale) || scale <= 0) {
    throw new TypeError('PPTX picture tile scale ' + axis + ' must be positive and finite');
  }
  if (scale < 1 || scale > 1000) throw new RangeError('PPTX picture tile scales must be between 1 and 1000 percent');
  return Math.round(scale * 1000) / 1000;
}

function tileOffset(value: unknown, axis: string): number {
  const offset = value ?? 0;
  if (typeof offset !== 'number' || !Number.isFinite(offset)) throw new TypeError('PPTX picture tile offset must be finite');
  const emu = Math.round(offset);
  if (emu < -2_147_483_648 || emu > 2_147_483_647) throw new RangeError('PPTX picture tile ' + axis + ' must fit ST_Coordinate32');
  return emu || 0;
}

function tileChoice(value: unknown, allowed: readonly string[], field: string): string {
  const choice = value ?? allowed[0];
  if (typeof choice !== 'string' || !allowed.includes(choice)) throw new TypeError('Invalid PPTX tile ' + field);
  return choice;
}

type AssetConsumer = {
  readonly fill?: { readonly resourceId?: string; readonly kind?:string } | null;
  readonly children?: readonly AssetConsumer[];
  readonly rows?: readonly { readonly cells: readonly AssetConsumer[] }[];
  readonly diagram?: { readonly drawing?: readonly AssetConsumer[] };
};
type PictureFillAssetSnapshot = {
  readonly pictureFillAssets?: Readonly<Record<string, PictureFillAsset>>;
  readonly presentation: { readonly slides: readonly {
    readonly elements: readonly AssetConsumer[];
    readonly directBackground?: { readonly fill?: AssetConsumer['fill'] };
  }[] };
  readonly resourcePaths: readonly string[];
  readonly resourceMimeTypes?: Readonly<Record<string, string>>;
};

export function pruneUnusedPictureFillAssets<T extends PictureFillAssetSnapshot>(ast: T): T {
  const assets = ast.pictureFillAssets;
  if (!assets) return ast;
  const used = new Set<string>();
  const collect = (elements: readonly AssetConsumer[]) => {
    for (const element of elements) {
      const id = element.fill?.resourceId;
      if (id && Object.hasOwn(assets, id)) used.add(id);
      if (element.children) collect(element.children);
      if (element.rows) for (const row of element.rows) collect(row.cells);
      if (element.diagram?.drawing) collect(element.diagram.drawing);
    }
  };
  for (const slide of ast.presentation.slides) {
    collect(slide.elements);
    const background = slide.directBackground?.fill?.resourceId;
    if (background && Object.hasOwn(assets, background)) used.add(background);
  }
  if (Object.keys(assets).length === used.size) return ast;
  const removed = new Set(Object.keys(assets).filter(id => !used.has(id)));
  const mimeTypes = Object.fromEntries(Object.entries(ast.resourceMimeTypes ?? {}).filter(([id]) => !removed.has(id)));
  return Object.freeze({
    ...ast,
    pictureFillAssets: used.size ? Object.freeze(Object.fromEntries([...used].map(id => [id, assets[id]]))) : undefined,
    resourcePaths: Object.freeze(ast.resourcePaths.filter(id => !removed.has(id))),
    resourceMimeTypes: Object.freeze(mimeTypes),
  });
}
