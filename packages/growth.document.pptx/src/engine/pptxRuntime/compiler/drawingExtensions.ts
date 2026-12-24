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
import { itemAt } from '@mokrew/contracts/field-values';
import type { OoxmlXmlElement, OoxmlXmlNode } from '@mokrew/document/opc/ooxml/index';
import { readArchiveText, writeArchiveText } from '@mokrew/document/opc/opc/package';
import { OOXML_NAMESPACE } from '@mokrew/document/opc/ooxml/namespaces';
import { parseOoxmlXml, cloneOoxmlNode, ooxmlElement, ooxmlName, serializeOoxmlXml, setOoxmlAttribute } from '@mokrew/document/opc/ooxml/xmlAst';
import { extensionSites, type DrawingExtension, type DrawingNode } from '../ast/drawingExtensions.js';
import { drawingPartSites, inkActionSites, inkContextSites } from '../ast/drawingContent.js';
import { root, firstDescendant, requiredShape, slideEditContext, insertBeforeNamedChildren, removeNode, pairedModelDrawing, elementChildrenInNamespace, firstChildInNamespace } from '../presentation/editorXmlSupport.js';

type Edit = import('../ast/drawingExtensions.js').DrawingExtensionChange;
const order=['fill','line','effects','scene','format'];
const successors=['ln','effectLst','effectDag','scene3d','sp3d','extLst'];

function removeSite(sites:ReturnType<typeof drawingPartSites>,summary:DrawingExtension['summary']) {
  const matches=sites.filter(site=>site.summary.host===summary.host&&site.summary.kind===summary.kind&&site.summary.uri===summary.uri
    &&site.summary.attributes.relationshipId===summary.attributes.relationshipId);
  const site=matches[0];
  if(matches.length!==1||!site?.summary.removable)throw new Error('PPTX drawing content is missing or ambiguous');
  const {owner,remove,replacement}=site;
  if (!replacement) return removeNode(owner as OoxmlXmlElement,remove as OoxmlXmlNode);
  const fallback=firstChildInNamespace(remove as OoxmlXmlElement,'Fallback',OOXML_NAMESPACE.markupCompatibility);
  const copy=cloneOoxmlNode(replacement);
  // Namespace bindings on the retired MC wrapper are no longer inherited.
  for (const container of [fallback,remove]) for (const decl of container?.attributes ?? []) {
    if(decl.name.namespaceUri===OOXML_NAMESPACE.xmlns && !copy.attributes.some((item:DrawingNode['attributes'][0])=>
      item.name.namespaceUri===decl.name.namespaceUri&&item.name.localName===decl.name.localName)){
      setOoxmlAttribute(copy,decl.name,decl.value);
    }
  }
  owner.children.splice(owner.children.indexOf(remove),1,copy);
}

export function writeDrawingExtensions(entries: Map<string,Uint8Array>, slideId: string, shapeId: string, edits: readonly Edit[]) {
  const context=slideEditContext(entries,slideId);
  const drawing=requiredShape(context.slideRoot,shapeId);
  let writeSlide=false;
  for (const change of edits) {
    const { summary, operation }=change;
    if ('uri' in summary && 'partPath' in change && change.partPath && operation==='remove' && ['traceGroup','chartDrawing'].includes(summary.host)) {
      const syntax=parseOoxmlXml(readArchiveText(entries,change.partPath),change.partPath);
      const sites=summary.host==='traceGroup'?inkContextSites(root(syntax) as DrawingNode):drawingPartSites(root(syntax) as DrawingNode,true);
      removeSite(sites,summary);
      writeArchiveText(entries,change.partPath,serializeOoxmlXml(syntax));
      continue;
    }
    writeSlide=true;
    if(summary.host==='gvml' && operation==='remove'){
      removeSite(drawingPartSites(firstDescendant(drawing,'graphicData') as DrawingNode),summary);
      continue;
    }
    if(summary.host==='inkAlternative'&&operation==='remove'){
      removeSite(inkActionSites(firstDescendant(context.slideRoot,'spTree') as DrawingNode).get(shapeId)??[],summary);
      continue;
    }
    if (summary.kind==='animPr' && operation==='remove') {
      const paired = pairedModelDrawing(context.slideRoot,drawing);
      const list=firstChildInNamespace(paired?.model,'extLst','http://schemas.microsoft.com/office/drawing/2017/model3d');
      const matches=(elementChildrenInNamespace(list,'ext',context.inspection.profile.drawingml) as DrawingNode[])
        .flatMap((ext:DrawingNode)=>(elementChildrenInNamespace(ext as OoxmlXmlElement,'embedAnim','http://schemas.microsoft.com/office/drawing/2018/animation/model3d') as DrawingNode[])
          .map((marker:DrawingNode)=>({ext,marker})));
      if(matches.length!==1)throw new Error('PPTX model animation is missing or ambiguous');
      // animPr is mandatory in CT_EmbeddedAnimation. Remove the binding,
      // retaining the poster selector, raster, model and other extensions.
      removeNode(itemAt(matches, 0).ext as OoxmlXmlElement,itemAt(matches, 0).marker as OoxmlXmlNode);
      if (!itemAt(matches, 0).ext.children.some((node)=>node.kind==='element')) removeNode(list,itemAt(matches, 0).ext as OoxmlXmlNode);
      continue;
    }
    if (summary.host === 'embedAnim') throw new Error('Invalid PPTX model extension');
    const matches=extensionSites(drawing as DrawingNode).filter(({host,kind,uri})=>summary.host===host && summary.kind===kind && summary.uri===uri);
    const site=matches[0];
    if (!site || matches.length!==1) throw new Error('Cannot locate the authored PPTX extension');
    const { owner, list, ext, marker, rule, a }=site;
    if (operation==='remove' && ('legacySignatureId' in change && change.legacySignatureId) && summary.kind==='signatureLine') {
      marker.attributes=marker.attributes.filter(item=>item.name.localName!=='id' ||
        item.name.namespaceUri!=='http://schemas.microsoft.com/office/thememl/2012/main');
      continue;
    }
    if (operation==='remove' && rule.removable) {
      removeNode(ext as OoxmlXmlElement,marker as OoxmlXmlNode);
      if (!ext.children.some(node=>node.kind==='element')) removeNode(list as OoxmlXmlElement,ext as OoxmlXmlNode);
      if (!list.children.some(node=>node.kind==='element')) removeNode(owner as OoxmlXmlElement,list as OoxmlXmlNode);
      continue;
    }
    if (!rule.active || !('exposed' in change) || !change.field || !change.exposed) throw new Error('Unsupported PPTX property');
    const { field,exposed }=change;
    const previous=owner.children.find(node=>node.kind==='element' && node.name.namespaceUri===a && rule.active?.includes(node.name.localName));
    if (previous) removeNode(owner as OoxmlXmlElement,previous as OoxmlXmlNode);
    // hiddenFill/hiddenEffects are containers. The other three markers
    // carry their line, scene or shape attributes on the marker itself.
    if (change.authoredVisible && operation==='hide') {
      const native=cloneOoxmlNode(exposed);
      if (field==='fill'||field==='effects') marker.children=[native];
      else {
        native.name=marker.name;
        for (const decl of marker.attributes.filter(item=>item.name.namespaceUri===OOXML_NAMESPACE.xmlns))
          setOoxmlAttribute(native,decl.name,decl.value);
        ext.children[ext.children.indexOf(marker)]=native;
      }
    }
    const child=(name:string):DrawingNode=>ooxmlElement(ooxmlName('a',name,a)) as DrawingNode;
    let next:DrawingNode | undefined;
    if (operation==='show') next=cloneOoxmlNode(exposed);
    else if (field==='fill') next=child('noFill');
    else if (field==='line') { next=child('ln');next.children.push(child('noFill')); }
    else if (field==='effects') next=child('effectLst');
    if (next) {
      setOoxmlAttribute(next,ooxmlName('xmlns','a',OOXML_NAMESPACE.xmlns),a);
      const index=order.indexOf(field);
      insertBeforeNamedChildren(owner as OoxmlXmlElement,next as OoxmlXmlElement,successors.slice(index+(index>=2?1:0)));
    }
  }
  if(writeSlide)writeArchiveText(entries,context.slide.partPath,serializeOoxmlXml(context.slideDocument));
}
