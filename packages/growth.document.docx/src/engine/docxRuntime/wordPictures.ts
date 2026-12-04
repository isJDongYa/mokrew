// @ts-nocheck
import { OOXML_NAMESPACE, childOoxmlElements, getOoxmlAttribute, ooxmlElement, ooxmlName, setOoxmlAttribute } from '@mokrew/document/opc/ooxml/index';

const sides = { left: 'l', top: 't', right: 'r', bottom: 'b' };
const drawingNamespaces = new Set([OOXML_NAMESPACE.drawingml, OOXML_NAMESPACE.strictDrawingml]);
const pictureNamespaces = new Set([OOXML_NAMESPACE.picture, OOXML_NAMESPACE.strictPicture]);
const directChild = (parent, name, namespaces) => parent && childOoxmlElements(parent)
  .find(node => node.name.localName === name && namespaces.has(node.name.namespaceUri));

export function wordPicturePart(placement) {
  const graphic = directChild(placement, 'graphic', drawingNamespaces);
  const data = directChild(graphic, 'graphicData', drawingNamespaces);
  const picture = directChild(data, 'pic', pictureNamespaces);
  const fill = directChild(picture, 'blipFill', pictureNamespaces);
  const blip = directChild(fill, 'blip', drawingNamespaces);
  if (picture && fill && blip) return { picture, fill, blip };
}

export function readWordPictureCrop(fill) {
  const source = directChild(fill, 'srcRect', drawingNamespaces);
  if (!source) return undefined;
  return Object.fromEntries(Object.entries(sides).map(([side, localName]) => {
    const token = getOoxmlAttribute(source, '', localName)?.trim() ?? '';
    const value = /^-?[0-9]+$/u.test(token) ? Number(token) / 1000
      : /^-?(?:[0-9]+(?:\.[0-9]+)?|\.[0-9]+)%$/u.test(token) ? Number(token.slice(0, -1)) : 0;
    return [side, Number.isFinite(value) ? value : 0];
  }));
}

export function writeWordPictureCrop({ fill, blip }, crop) {
  if (!crop || typeof crop !== 'object' || Array.isArray(crop)) throw new TypeError('Invalid DOCX picture crop');
  const entries = Object.entries(sides).map(([side, localName]) => {
    const value = crop[side];
    if (!Number.isFinite(value) || value < -100 || value > 100) throw new TypeError(`Invalid DOCX picture crop ${side}`);
    return [localName, Math.round(value * 1000)];
  });
  const offsets = Object.fromEntries(entries);
  if (offsets.l + offsets.r >= 100_000 || offsets.t + offsets.b >= 100_000) {
    throw new RangeError('The DOCX picture crop must leave a visible area');
  }
  let source = directChild(fill, 'srcRect', drawingNamespaces);
  if (!source) {
    source = ooxmlElement(ooxmlName(blip.name.prefix, 'srcRect', blip.name.namespaceUri));
    fill.children.splice(fill.children.indexOf(blip) + 1, 0, source);
  }
  for (const [localName, value] of entries) {
    setOoxmlAttribute(source, ooxmlName('', localName, ''), source.name.namespaceUri === OOXML_NAMESPACE.strictDrawingml
      ? String(value / 1000) + '%' : String(value));
  }
}
