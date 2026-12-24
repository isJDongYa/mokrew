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
import type { OoxmlXmlElement } from '@mokrew/document/opc/ooxml/index';
import { ooxmlElement, ooxmlName } from '@mokrew/document/opc/ooxml/xmlAst';
import type { PictureFillProjection, ShapePictureFill } from '../ast/pictureFills.js';
import { firstChildInNamespace, removeNode } from './editorXmlSupport.js';

type NamespaceProfile = { readonly drawingml: string; readonly conformance: 'strict' | 'transitional' };
type Rectangle = NonNullable<ShapePictureFill['sourceBounds']>;

export function pictureFillElement(profile: NamespaceProfile, name: string, values: Record<string, string | number> = {},
  children: OoxmlXmlElement[] = []): OoxmlXmlElement {
  return ooxmlElement(ooxmlName('a', name, profile.drawingml),
    Object.entries(values).map(([key, value]) => ({ name: ooxmlName('', key, ''), value: String(value) })), children);
}

export function pictureFillRect(profile: NamespaceProfile, name: string, bounds?: Rectangle) {
  const values = Object.fromEntries(Object.entries(bounds ?? {}).filter(([, value]) => value !== 0)
    .map(([key, value]) => [key, drawingPercentage(value, profile)]));
  return pictureFillElement(profile, name, values);
}

export function writePictureFillPlacement(picture: OoxmlXmlElement, placement: Pick<PictureFillProjection, 'mode' | 'tile' | 'stretchBounds'>, profile: NamespaceProfile) {
  for (const mode of ['tile', 'stretch']) {
    const old = firstChildInNamespace(picture, mode, profile.drawingml);
    if (old) removeNode(picture, old);
  }
  picture.children.push(picturePlacementElement(profile,placement.mode==='tile' ? placement.tile : undefined,
    placement.mode==='stretch' ? placement.stretchBounds : undefined));
}

export function picturePlacementElement(profile: NamespaceProfile, tile?: PictureFillProjection['tile'], stretch?: Rectangle) {
  if (!tile) return pictureFillElement(profile,'stretch',{},[pictureFillRect(profile,'fillRect',stretch)]);
  return pictureFillElement(profile,'tile',{
    sx:drawingPercentage(tile.scaleX,profile), sy:drawingPercentage(tile.scaleY,profile),
    tx:tile.offsetX, ty:tile.offsetY, algn:tile.alignment ?? 'tl', flip:tile.flip ?? 'none',
  });
}

function drawingPercentage(value: number, profile: NamespaceProfile): number | string {
  return profile.conformance === 'strict' ? value + '%' : Math.round(value * 1000);
}
