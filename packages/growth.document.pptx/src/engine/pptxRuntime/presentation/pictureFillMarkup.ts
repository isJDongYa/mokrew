import type { OoxmlXmlElement } from '@mokrew/document/opc/ooxml/index';
import { ooxmlElement, ooxmlName } from '@mokrew/document/opc/ooxml/xmlAst';
import type { PictureFillPlacement, ShapePictureFill } from '../ast/pictureFills.js';
import { firstChildInNamespace, removeNode } from './editorXmlSupport.js';

type XmlName = ReturnType<typeof ooxmlName>;
type XmlAttribute = { name: XmlName; value: string };
type XmlNode = { kind: 'element'; name: XmlName; attributes: XmlAttribute[]; children: unknown[] };
const drawingElement = ooxmlElement as unknown as (name: XmlName, attributes: XmlAttribute[], children: XmlNode[]) => XmlNode;
type NamespaceProfile = { readonly drawingml: string; readonly conformance: 'strict' | 'transitional' };
type Rectangle = NonNullable<ShapePictureFill['sourceBounds']>;

export function pictureFillElement(profile: NamespaceProfile, name: string, values: Record<string, string | number> = {},
  children: XmlNode[] = []): XmlNode {
  return drawingElement(ooxmlName('a', name, profile.drawingml),
    Object.entries(values).map(([key, value]) => ({ name: ooxmlName('', key, ''), value: String(value) })), children);
}

export function pictureFillRect(profile: NamespaceProfile, name: string, bounds?: Rectangle) {
  const values = Object.fromEntries(Object.entries(bounds ?? {}).filter(([, value]) => value !== 0)
    .map(([key, value]) => [key, drawingPercentage(value, profile)]));
  return pictureFillElement(profile, name, values);
}

export function writePictureFillPlacement(picture: XmlNode, placement: PictureFillPlacement, profile: NamespaceProfile) {
  for (const mode of ['tile', 'stretch']) {
    const old = firstChildInNamespace(picture as OoxmlXmlElement, mode, profile.drawingml);
    if (old) removeNode(picture as OoxmlXmlElement, old);
  }
  picture.children.push(picturePlacementElement(profile,placement.mode==='tile' ? placement.tile : undefined,
    placement.mode==='stretch' ? placement.stretchBounds : undefined));
}

export function picturePlacementElement(profile: NamespaceProfile, tile?: Extract<PictureFillPlacement,{mode:'tile'}>['tile'], stretch?: Rectangle) {
  if (!tile) return pictureFillElement(profile,'stretch',{},[pictureFillRect(profile,'fillRect',stretch)]);
  return pictureFillElement(profile,'tile',{
    sx:drawingPercentage(tile.scaleX,profile), sy:drawingPercentage(tile.scaleY,profile),
    tx:tile.offsetX, ty:tile.offsetY, algn:tile.alignment, flip:tile.flip,
  });
}

function drawingPercentage(value: number, profile: NamespaceProfile): number | string {
  return profile.conformance === 'strict' ? value + '%' : Math.round(value * 1000);
}
