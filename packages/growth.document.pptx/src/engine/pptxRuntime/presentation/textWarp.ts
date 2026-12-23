import type { PresentationNamespaces } from '../presentationTypes.js';
import type { OoxmlXmlAttribute, OoxmlXmlElement } from '@mokrew/document/opc/ooxml/index';
import { drawingTextWarpNames } from '@mokrew/document/drawing/shape-geometry';
import { OOXML_NAMESPACE } from '@mokrew/document/opc/ooxml/namespaces';
import { ooxmlElement, ooxmlName, setOoxmlAttribute } from '@mokrew/document/opc/ooxml/xmlAst';
import { attribute, elementChildrenInNamespace, firstChildInNamespace } from './editorXmlSupport.js';

export function setPptxTextWarp(layout: OoxmlXmlElement | undefined, change: any, profile: Pick<PresentationNamespaces, 'drawingml' | 'presentationml' | 'relationshipAttributes'>) {
  const { preset, adjustments } = change ?? {};
  if (!drawingTextWarpNames.includes(preset)) throw new TypeError('Unsupported PPTX text warp');
  const namespace = profile.drawingml;
  const child = (parent: OoxmlXmlElement, name: string) => firstChildInNamespace(parent, name, namespace);
  const current = child(layout!, 'prstTxWarp');
  const unchangedPreset = attribute(current, 'prst') === preset;
  if (unchangedPreset && adjustments === undefined) return false;
  if (adjustments !== undefined && (!Array.isArray(adjustments) || adjustments.length > 32
    || adjustments.some(guide => !guide || typeof guide.name !== 'string' || !/^[A-Za-z]\w{0,31}$/u.test(guide.name)
      || !Number.isInteger(guide.value) || guide.value < -2_147_483_648 || guide.value > 2_147_483_647)
    || new Set(adjustments.map(guide => guide.name)).size !== adjustments.length)) {
    throw new TypeError('Invalid PPTX text warp adjustments');
  }
  const plain = (key: string, value: string) => ({ name: ooxmlName('', key, ''), value: String(value) });
  const a = (name: string, attrs: OoxmlXmlAttribute[] = [], children: OoxmlXmlElement[] = []) => ooxmlElement(ooxmlName('a', name, namespace), attrs, children);
  const warp = a('prstTxWarp', [plain('prst', preset)], [a('avLst', [], (adjustments ?? []).map((guide: Record<string, any>) => a('gd', [
    plain('name', guide.name), plain('fmla', 'val ' + guide.value),
  ])))]);
  setOoxmlAttribute(warp, ooxmlName('xmlns', 'a', OOXML_NAMESPACE.xmlns), namespace);
  if (current) layout!.children.splice(layout!.children.indexOf(current), 1, warp);
  else {
    const following = elementChildrenInNamespace(layout, undefined, namespace)[0];
    if (following) layout!.children.splice(layout!.children.indexOf(following), 0, warp);
    else layout!.children.push(warp);
  }
  return true;
}
