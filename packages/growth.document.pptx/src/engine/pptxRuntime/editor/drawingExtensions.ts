import { cloneOoxmlNode } from '@mokrew/document/opc/ooxml/xmlAst';
import { projectInkMl } from '@mokrew/document/opc/ooxml/ink-ml';
import { inkContextSites } from '../ast/drawingContent.js';
import type { DrawingExtension } from '../ast/drawingExtensions.js';
type Fields = Readonly<Record<string, any>>;

export function extensionChange(shape: Fields, command: Fields, dirty: readonly string[]) {
  const { extension, operation, host } = command;
  if (typeof extension !== 'string' || !['show','hide','remove'].includes(operation)
    || host !== undefined && typeof host !== 'string') throw new TypeError('Invalid drawing extension operation');
  const before: readonly DrawingExtension[] = shape.drawingExtensions ?? [];
  const legacy = extension==='legacySignatureId';
  const matches = before.filter(({summary})=>(legacy ? summary.kind==='signatureLine' && summary.deprecatedId : summary.kind===extension)
    && (!host || host===summary.host));
  const item=matches[0];
  if (matches.length!==1 || !item) throw new Error('Missing or ambiguous PPTX drawing extension');
  if (shape.locks?.noSelect || shape.locks?.noChangeShapeType) throw new Error('PPTX drawing extension is locked');
  const { summary }=item;
  const visible=operation==='show';
  let patch:Record<string,unknown>={};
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
      patch.ink=Object.freeze(projectInkMl(syntax as Parameters<typeof projectInkMl>[0],item.partPath));
    }
    if(summary.host==='gvml'&&summary.kind==='contentPart'){
      const rid=summary.attributes.relationshipId;
      patch.relationshipIds=Object.freeze(shape.relationshipIds.filter((id:string)=>id!==rid));
    }
  } else {
    if (!('exposed' in item) || !item.exposed || !('visible' in summary)) throw new Error('PPTX extension has no restorable property');
    const field=item.field!;
    if (dirty.some(value=>value===field || field==='effects' && value==='drawingEffect'
      || ['scene','format'].includes(field) && value==='drawing3dMarkup' || field==='fill' && value==='pictureFill')) {
      throw new Error('Reload the changed PPTX property before toggling its dormant value');
    }
    if (summary.visible===visible) return;
    patch.drawingExtensions=Object.freeze(before.map(entry=>entry!==item ? entry :
      Object.freeze({...item,summary:Object.freeze({...summary,visible})})));
    if (field==='scene' || field==='format') {
      const rewrite=(current: Fields | undefined, value: unknown)=>{
        const next={...current};
        if (visible) next[field]=value; else delete next[field];
        return Object.keys(next).length ? Object.freeze(next) : undefined;
      };
      patch.appearance3d=rewrite(shape.appearance3d,item.value);
      patch.drawing3dMarkup=rewrite(shape.drawing3dMarkup,item.exposed);
    } else {
      patch[field]=visible ? item.value : field==='effects' ? Object.freeze([]) : field==='line' ?
        Object.freeze({kind:'none',alignment:'ctr',width:0}) : Object.freeze({kind:'none'});
      if (shape.styleInheritance) {
        const own=field==='fill'?'localFill':field==='line'?'localLine':'localEffects';
        patch.styleInheritance=Object.freeze({...shape.styleInheritance,[own]:true});
      }
    }
  }
  const changes=(shape.drawingExtensionChanges ?? []).filter((entry: DrawingExtension)=>
    entry.summary.host!==summary.host || entry.summary.kind!==summary.kind);
  patch.drawingExtensionChanges=Object.freeze([...changes,Object.freeze({...item,operation,legacySignatureId:legacy})]);
  return { patch, summary,partPath:item.partPath };
}
