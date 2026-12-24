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
import type { PresentationEdit, PresentationNamespaces } from '../presentationTypes.js';
import type { OoxmlXmlDocument } from '@mokrew/document/opc/ooxml/index';
import { ooxmlElement, ooxmlName, serializeOoxmlXml } from '@mokrew/document/opc/ooxml/xmlAst';
import { writeArchiveText } from '@mokrew/document/opc/opc/package';
import { OOXML_NAMESPACE } from '@mokrew/document/opc/ooxml/namespaces';
import { assertShapeUnlocked, elementChildren, elementChildrenInNamespace, firstChild,
  firstChildInNamespace, firstDescendant, insertBeforeNamedChildren, removeNode, requiredShape, shapeIdentity, slideEditContext } from './editorXmlSupport.js';

import { isPptxDrawingEffect, normalizePptxDrawingEffect, pptxDrawingEffectOrder } from './drawingEffectValues.js';

export function pptxDrawingEffectElement(effect: string, settings: NonNullable<PresentationEdit['settings']>, profile: Pick<PresentationNamespaces, 'drawingml' | 'presentationml' | 'relationshipAttributes'>) {
  return drawingEffectElement(effect, normalizePptxDrawingEffect(effect, settings), profile);
}

function drawingEffectElement(effect: string, { attrs, color }: NonNullable<import('../presentationTypes.js').DrawingEffectEdit['source']>, profile: Pick<PresentationNamespaces, 'drawingml' | 'presentationml' | 'relationshipAttributes'>) {
  const xmlns = { name: ooxmlName('xmlns', 'a', OOXML_NAMESPACE.xmlns), value: profile.drawingml };
  const name = (local: string) => ooxmlName('a', local, profile.drawingml);
  const plain = (local: string, value: unknown) => ({ name: ooxmlName('', local, ''), value: String(value) });
  const colorNode = color && ooxmlElement(name('srgbClr'), [plain('val', color.rgb)], [
    ooxmlElement(name('alpha'), [plain('val', color.opacity)]),
  ]);
  return ooxmlElement(name(effect), [xmlns, ...Object.entries(attrs).map(([local, value]) => plain(local, value))],
    colorNode ? [colorNode] : []);
}

export function applyPptxDrawingObjectEffectEdit(entries: Map<string, Uint8Array>, command: PresentationEdit) {
  if (!command.effect || command.settings === undefined) throw new TypeError('Missing PPTX drawing effect');
  const source = command.settings === null ? null : normalizePptxDrawingEffect(command.effect, command.settings);
  return writePptxDrawingObjectEffect(entries, { ...command, table: Boolean(command.table), source }, { validateLocks: true });
}

export function writePptxDrawingObjectEffect(entries: Map<string, Uint8Array>, command: import('../presentationTypes.js').DrawingEffectEdit, { validateLocks = false }: {validateLocks?: boolean} = {}) {
  const context = slideEditContext(entries,command.slideId);
  const shape = requiredShape(context.slideRoot,command.shapeId);
  const profile = context.inspection.profile;
  const table = command.table && firstDescendant(shape,'tbl');
  if (table) {
    if (shape.name.localName !== 'graphicFrame') throw new TypeError('PPTX table effects need a graphic frame');
  } else if (command.kind === 'presentation.setShapeEffect') {
    if (shape.name.localName !== 'sp') throw new TypeError('PPTX shape effects require a drawing shape');
  } else {
    const nonVisual = firstChild(firstChild(shape,'nvPicPr'),'nvPr');
    if (shape.name.localName !== 'pic' || !firstChildInNamespace(shape,'blipFill',profile.presentationml)
      || ['audioFile','videoFile','quickTimeFile','media'].some(name => firstDescendant(nonVisual,name))) {
      throw new TypeError('PPTX picture effects require a still picture');
    }
  }
  if (validateLocks) assertShapeUnlocked(shape, 'noSelect', 'drawing effects');
  const effect = command.effect;
  if (!isPptxDrawingEffect(effect)) throw new TypeError('Unsupported PPTX drawing effect');
  let properties = table ? firstChildInNamespace(table,'tblPr',profile.drawingml)
    : firstChildInNamespace(shape,'spPr',profile.presentationml);
  if (table && !properties && command.source !== null) {
    properties = ooxmlElement(ooxmlName('a','tblPr',profile.drawingml),
      [{ name:ooxmlName('xmlns','a',OOXML_NAMESPACE.xmlns), value:profile.drawingml }]);
    insertBeforeNamedChildren(table,properties,['tblGrid','tr']);
  }
  if (!properties || firstChildInNamespace(properties,'effectDag',profile.drawingml)) {
    throw new Error('PPTX drawing object has a complex effect container');
  }
  let list = firstChildInNamespace(properties,'effectLst',profile.drawingml);
  const existing = elementChildrenInNamespace(list,effect,profile.drawingml);
  if (existing.length > 1) throw new Error('PPTX drawing object contains duplicate effects');
  const previous = existing[0];
  if (command.source === null) {
    if (!previous) return shapeIdentity(shape);
    removeNode(list,previous);
    if (list && !elementChildren(list).length && list.attributes.every(item => item.name.namespaceUri === OOXML_NAMESPACE.xmlns)) {
      removeNode(properties,list);
    }
  } else {
    if (!command.source) throw new TypeError('Missing PPTX drawing effect settings');
    const next = drawingEffectElement(effect, command.source, profile);
    const xmlns = { name:ooxmlName('xmlns','a',OOXML_NAMESPACE.xmlns), value:profile.drawingml };
    const name = (local: string) => ooxmlName('a',local,profile.drawingml);
    if (previous && serializeOoxmlXml({ children:[previous] } as OoxmlXmlDocument) === serializeOoxmlXml({ children:[next] } as OoxmlXmlDocument)) return shapeIdentity(shape);
    if (!list) {
      list = ooxmlElement(name('effectLst'),[xmlns]);
      insertBeforeNamedChildren(properties,list,table ? ['tableStyle','tableStyleId','extLst'] : ['scene3d','sp3d','extLst']);
    }
    if (previous) list.children.splice(list.children.indexOf(previous),1,next);
    else insertBeforeNamedChildren(list,next,pptxDrawingEffectOrder.slice(pptxDrawingEffectOrder.indexOf(effect) + 1));
  }
  writeArchiveText(entries,context.slide.partPath,serializeOoxmlXml(context.slideDocument));
  return shapeIdentity(shape);
}

export const applyPptxPictureShapeEffectEdit = applyPptxDrawingObjectEffectEdit;
