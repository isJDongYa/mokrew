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
import { cloneOoxmlNode } from '@mokrew/document/opc/ooxml/xmlAst';
import { projectInkMl } from '@mokrew/document/opc/ooxml/ink-ml';
import { inkContextSites } from '../ast/drawingContent.js';
import type { PresentationDrawing, PresentationEdit } from '../presentationTypes.js';
// Setting a dormant property to undefined removes the visible value when the patch is merged.
type ExtensionField = 'drawingExtensions' | 'drawingExtensionChanges' | 'appearance3d' | 'drawing3dMarkup'
  | 'styleInheritance' | 'fill' | 'line' | 'effects' | 'ink' | 'relationshipIds';
type DrawingPatch = { [K in ExtensionField]?: PresentationDrawing[K] | undefined };

export function extensionChange(shape: PresentationDrawing, command: PresentationEdit, dirty: readonly string[]) {
  const { extension, operation, host } = command;
  if (typeof extension !== 'string' || (operation !== 'show' && operation !== 'hide' && operation !== 'remove')
    || host !== undefined && typeof host !== 'string') throw new TypeError('Invalid drawing extension operation');
  const before = shape.drawingExtensions ?? [];
  const legacy = extension==='legacySignatureId';
  const matches = before.filter(({summary})=>(legacy ? summary.kind==='signatureLine' && summary.deprecatedId : summary.kind===extension)
    && (!host || host===summary.host));
  const item=matches[0];
  if (matches.length!==1 || !item) throw new Error('Missing or ambiguous PPTX drawing extension');
  if (shape.locks?.noSelect || shape.locks?.noChangeShapeType) throw new Error('PPTX drawing extension is locked');
  const { summary }=item;
  const visible=operation==='show';
  const patch:DrawingPatch={};
  if (legacy && operation==='remove') {
    const { deprecatedId:_deprecated, ...kept }=summary;
    patch.drawingExtensions=Object.freeze(before.map(entry=>entry===item ?
      Object.freeze({...entry,summary:Object.freeze(kept)}) : entry));
  } else if (operation==='remove') {
    if (!('removable' in summary) || !summary.removable) throw new Error('PPTX extension requires preservation');
    const remaining=before.filter(entry=>entry!==item);
    patch.drawingExtensions=remaining.length?Object.freeze(remaining):undefined;
    if(summary.host==='traceGroup'&&item.exposed&&item.partPath){
      const syntax=cloneOoxmlNode(item.exposed);
      const [site]=inkContextSites(syntax);
      if (!site) throw new Error('PPTX ink recognition context is missing');
      site.owner.children.splice(site.owner.children.indexOf(site.remove),1);
      patch.ink=Object.freeze(projectInkMl(syntax,item.partPath));
    }
    if(summary.host==='gvml'&&summary.kind==='contentPart'){
      const rid=summary.attributes.relationshipId;
      patch.relationshipIds=Object.freeze((shape.relationshipIds ?? []).filter(id=>id!==rid));
    }
  } else {
    if (!('exposed' in item) || !item.exposed || !('visible' in summary)) throw new Error('PPTX extension has no restorable property');
    const field = item.field;
    if (!field) throw new Error('Missing PPTX drawing extension property');
    if (dirty.some(value=>value===field || field==='effects' && value==='drawingEffect'
      || ['scene','format'].includes(field) && value==='drawing3dMarkup' || field==='fill' && value==='pictureFill')) {
      throw new Error('Reload the changed PPTX property before toggling its dormant value');
    }
    if (summary.visible===visible) return;
    patch.drawingExtensions=Object.freeze(before.map(entry=>entry!==item ? entry :
      Object.freeze({...item,summary:Object.freeze({...summary,visible})})));
    if (field==='scene' || field==='format') {
      const appearance = { ...shape.appearance3d };
      const markup = { ...shape.drawing3dMarkup };
      if (item.field === 'scene' && visible && item.value) appearance.scene = item.value;
      else if (item.field === 'format' && visible && item.value) appearance.format = item.value;
      else delete appearance[field];
      if (visible) markup[field] = item.exposed;
      else delete markup[field];
      patch.appearance3d = Object.keys(appearance).length ? Object.freeze(appearance) : undefined;
      patch.drawing3dMarkup = Object.keys(markup).length ? Object.freeze(markup) : undefined;
    } else {
      if (item.field === 'effects') patch.effects = visible ? item.value : Object.freeze([]);
      else if (item.field === 'line') patch.line = visible ? item.value : Object.freeze({kind:'none',alignment:'ctr',width:0});
      else if (item.field === 'fill') patch.fill = visible ? item.value : Object.freeze({kind:'none'});
      if (shape.styleInheritance) {
        const own=field==='fill'?'localFill':field==='line'?'localLine':'localEffects';
        patch.styleInheritance=Object.freeze({...shape.styleInheritance,[own]:true});
      }
    }
  }
  const changes=(shape.drawingExtensionChanges ?? []).filter(entry=>
    entry.summary.host!==summary.host || entry.summary.kind!==summary.kind);
  patch.drawingExtensionChanges=Object.freeze([...changes,Object.freeze({...item,operation,legacySignatureId:legacy} as const)]);
  return { patch, summary,partPath:item.partPath };
}
