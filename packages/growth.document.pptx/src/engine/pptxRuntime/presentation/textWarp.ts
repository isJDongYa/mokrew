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
import { isList } from '@mokrew/contracts/field-values';
import type { PresentationNamespaces } from '../presentationTypes.js';
import type { OoxmlXmlAttribute, OoxmlXmlElement } from '@mokrew/document/opc/ooxml/index';
import { drawingTextWarpNames } from '@mokrew/document/drawing/shape-geometry';
import { OOXML_NAMESPACE } from '@mokrew/document/opc/ooxml/namespaces';
import { ooxmlElement, ooxmlName, setOoxmlAttribute } from '@mokrew/document/opc/ooxml/xmlAst';
import { attribute, elementChildrenInNamespace, firstChildInNamespace } from './editorXmlSupport.js';

export function setPptxTextWarp(layout: OoxmlXmlElement | undefined, change: import('../presentationTypes.js').PresentationEdit['textWarp'], profile: Pick<PresentationNamespaces, 'drawingml' | 'presentationml' | 'relationshipAttributes'>) {
  const { preset, adjustments } = change ?? {};
  const guides = adjustments ?? [];
  if (!preset || !drawingTextWarpNames.some(name => name === preset)) throw new TypeError('Unsupported PPTX text warp');
  if (!layout) throw new Error('Missing PPTX text layout');
  const namespace = profile.drawingml;
  const child = (parent: OoxmlXmlElement, name: string) => firstChildInNamespace(parent, name, namespace);
  const current = child(layout, 'prstTxWarp');
  const unchangedPreset = attribute(current, 'prst') === preset;
  if (unchangedPreset && adjustments === undefined) return false;
  if (adjustments !== undefined && (!isList(adjustments) || adjustments.length > 32
    || adjustments.some((guide: {name:string; value:number}) => !guide || typeof guide.name !== 'string' || !/^[A-Za-z]\w{0,31}$/u.test(guide.name)
      || !Number.isInteger(guide.value) || guide.value < -2_147_483_648 || guide.value > 2_147_483_647)
    || new Set(adjustments.map((guide: {name:string; value:number}) => guide.name)).size !== adjustments.length)) {
    throw new TypeError('Invalid PPTX text warp adjustments');
  }
  const plain = (key: string, value: string) => ({ name: ooxmlName('', key, ''), value: String(value) });
  const a = (name: string, attrs: OoxmlXmlAttribute[] = [], children: OoxmlXmlElement[] = []) => ooxmlElement(ooxmlName('a', name, namespace), attrs, children);
  const warp = a('prstTxWarp', [plain('prst', preset)], [a('avLst', [], guides.map(guide => a('gd', [
    plain('name', guide.name), plain('fmla', 'val ' + guide.value),
  ])))]);
  setOoxmlAttribute(warp, ooxmlName('xmlns', 'a', OOXML_NAMESPACE.xmlns), namespace);
  if (current) layout.children.splice(layout.children.indexOf(current), 1, warp);
  else {
    const following = elementChildrenInNamespace(layout, undefined, namespace)[0];
    if (following) layout.children.splice(layout.children.indexOf(following), 0, warp);
    else layout.children.push(warp);
  }
  return true;
}
