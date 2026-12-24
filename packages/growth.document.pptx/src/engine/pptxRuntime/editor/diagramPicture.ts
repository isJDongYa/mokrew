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
import { omitUndefined, itemAt } from '@mokrew/contracts/field-values';
import type {
  PresentationDrawing, PresentationEdit, PresentationNamespaces, PresentationSlide,
  PresentationSnapshot,
} from '../presentationTypes.js';
import type { OoxmlArchiveEntries, OoxmlXmlDocument, OoxmlXmlElement, OoxmlXmlNode, OoxmlPackageRelationship } from '@mokrew/document/opc/ooxml/index';
import { picturePlacementElement } from '../presentation/pictureFillMarkup.js';
import { pptxCropPercentage } from '../presentation/coordinates.js';
import { processMarkupCompatibility } from '@mokrew/document/opc/ooxml/mce';
import { OOXML_NAMESPACE, SUPPORTED_PPTX_NAMESPACES } from '@mokrew/document/opc/ooxml/namespaces';
import { cloneOoxmlNode, ooxmlElement, ooxmlName, setOoxmlAttribute } from '@mokrew/document/opc/ooxml/xmlAst';
import { removePptxPictureSources, writePptxPictureSourceMarkup } from '../ast/pictureCreation.js';
import { isPictureBlipExtension } from '../ast/pictureEffectMarkup.js';
import { readPptxResourceBytes } from '../ast/resourceBytes.js';
import { replacePptxDiagramNodes } from '../ast/textBody.js';
import { stagePptxPictureFill } from './shapePictureFill.js';
import { emptyPictureFillBounds } from '../ast/pictureFills.js';
import { allDescendants, allocateRelationshipId, attribute, relativeTarget, firstChild, insertBeforeNamedChildren, referencedPptxRelationshipIds, removeNode, root } from '../presentation/editorXmlSupport.js';

export function currentPptxDiagramPicture(ast: PresentationSnapshot, slide: PresentationSlide, shape: PresentationDrawing, profile: Pick<PresentationNamespaces, 'drawingml' | 'presentationml' | 'relationshipAttributes'>, sourceEntries: OoxmlArchiveEntries) {
  const { embedded, link, vector, vectorLink, original } = shape.pictureSources ?? {};
  if (!embedded?.resourceId || !embedded.relationshipId || !readPptxResourceBytes(ast, sourceEntries, embedded.resourceId)) {
    throw new Error('Each selected SmartArt picture requires an embedded image');
  }
  const native = shape.pictureFillMarkup;
  if (!native) throw new Error('Selected picture has no native fill syntax');
  const picture = cloneOoxmlNode(native.syntax);
  bindMovedNamespaces(picture);
  const raw = new WeakMap<OoxmlXmlElement, OoxmlXmlElement>();
  const projected = root(processMarkupCompatibility({ kind:'document',children:[picture] }, SUPPORTED_PPTX_NAMESPACES,
    { ignorePreservation:true, onElement(source, active) { raw.set(active,source); } }));
  const lookup = (element?: OoxmlXmlElement) => element && raw.get(element);
  const blip = lookup(firstChild(projected,'blip'));
  if (!blip) throw new Error('Selected picture has no native blip');
  const projectedSvg = allDescendants(firstChild(projected,'blip')).find(node =>
    node.name.namespaceUri === OOXML_NAMESPACE.drawingSvg && node.name.localName === 'svgBlip');
  const svg = projectedSvg && raw.get(projectedSvg);
  const relation = (node: OoxmlXmlElement | undefined, name: string) => node?.attributes.find(item =>
    item.name.namespaceUri === profile.relationshipAttributes && item.name.localName === name)?.value;
  if (relation(blip,'embed') !== embedded.relationshipId || relation(svg,'embed') !== vector?.relationshipId) {
    const retainExistingSvg = svg && vector && [link,vectorLink,original].some(Boolean);
    if (!retainExistingSvg) removePptxPictureSources(blip);
    writePptxPictureSourceMarkup(blip,profile,embedded.relationshipId,vector?.relationshipId,retainExistingSvg ? svg : undefined);
  }
  const fields = ast.dirtyFields['pptx:shape:' + slide.id + ':' + shape.id] ?? [];
  if (fields.includes('crop') && shape.crop) {
    const existing = lookup(firstChild(projected,'srcRect'));
    const attributes = Object.entries({l:shape.crop.left,t:shape.crop.top,r:shape.crop.right,b:shape.crop.bottom})
      .filter(([,value])=>value!==0).map(([key,value])=>({name:ooxmlName('',key,''),value:pptxCropPercentage(value, profile.drawingml)}));
    if (existing) replaceNativeChild(picture,existing,attributes.length ? ooxmlElement(ooxmlName('a','srcRect',profile.drawingml),attributes) : undefined);
    else if (attributes.length) insertBeforeNamedChildren(picture,ooxmlElement(ooxmlName('a','srcRect',profile.drawingml),attributes),['tile','stretch']);
  }
  if (fields.includes('fillMode')) {
    const mode = shape.fillMode;
    const existing = lookup(firstChild(projected,'tile') ?? firstChild(projected,'stretch'));
    const replacement = picturePlacementElement({...profile, conformance:ast.source.conformance},mode==='tile' ? shape.tile : undefined);
    if (existing) replaceNativeChild(picture,existing,replacement);
    else picture.children.push(replacement);
  }
  if (fields.includes('pictureEffectMarkup') && shape.pictureEffectMarkup) {
    const extensions = blip.children.filter(node => isPictureBlipExtension(node,profile.drawingml));
    blip.children = [...shape.pictureEffectMarkup.children.flatMap((node) =>
      isPictureBlipExtension(node,profile.drawingml) ? extensions.splice(0,1) : [cloneOoxmlNode(node)]), ...extensions];
  }
  const available = new Map(native.relationships.filter((item) => item.type.endsWith('/image')).map((item) => [item.id,item]));
  const imageType = profile.relationshipAttributes + '/image';
  for (const source of [embedded,link,vector,vectorLink,original]) {
    if (!source?.relationshipId) continue;
    if (source.resourceId) available.set(source.relationshipId,{ id:source.relationshipId,type:imageType,
      targetMode:'Internal',resolvedTarget:source.resourceId,target:source.target ?? relativeTarget(slide.partPath, source.resourceId) });
    else if (source.targetMode === 'External' && source.target !== undefined) available.set(source.relationshipId,{
      id:source.relationshipId,type:imageType,targetMode:'External',target:source.target,resolvedTarget:source.target,
    });
  }
  const relationships = new Map<string, OoxmlPackageRelationship>();
  for (const id of referencedPptxRelationshipIds(picture)) {
    const candidate = available.get(id);
    if (!candidate || (candidate.targetMode === 'Internal' && !readPptxResourceBytes(ast,sourceEntries,candidate.resolvedTarget))) {
      throw new Error('The selected picture contains a missing native image dependency: ' + id);
    }
    relationships.set(id,candidate);
  }
  return { picture,relationships };
}

function replaceNativeChild(picture: OoxmlXmlElement, old: OoxmlXmlNode, replacement: OoxmlXmlNode | undefined) {
  const owner = [picture,...allDescendants(picture)].find(node => node.children.includes(old));
  if (!owner) throw new Error('Native picture fill source is unavailable');
  const index = owner.children.indexOf(old);
  if (replacement) owner.children.splice(index,1,replacement);
  else removeNode(owner,old);
}

function bindMovedNamespaces(picture: OoxmlXmlElement) {
  const visited = new Set<string>(picture.attributes.filter(item => item.name.namespaceUri === OOXML_NAMESPACE.xmlns)
    .map(item => item.name.localName));
  const names = [picture,...allDescendants(picture)].flatMap(node => [node.name,...node.attributes.map(item=>item.name)]);
  for (const {prefix,namespaceUri} of names) {
    if (!prefix || !namespaceUri || prefix === 'xml' || prefix === 'xmlns' || visited.has(prefix)) continue;
    setOoxmlAttribute(picture,ooxmlName('xmlns',prefix,OOXML_NAMESPACE.xmlns),namespaceUri);
    visited.add(prefix);
  }
}

// A data model and its cached drawing have independent relationship spaces.
// A coincident rId in the two files never establishes their ownership.
export function replaceDiagramNodePicture(ast: PresentationSnapshot,slide: PresentationSlide,shape: PresentationDrawing,docs: Record<string, OoxmlXmlDocument>,profile: Pick<PresentationNamespaces, 'relationshipAttributes'>,command: PresentationEdit,sourceEntries: OoxmlArchiveEntries,targeted: boolean) {
  const node=shape.diagram?.nodes.find(item=>item.id===command.nodeId);
  if (!node?.editable || !node.picture || shape.locks?.noChangePicture || shape.locks?.noSelect) {
    throw new Error('PPTX diagram node has no editable embedded picture');
  }
  if (command.imageResourceId!==undefined) {
    const resource=command.imageResourceId;
    if (command.dataBase64!==undefined || typeof resource!=='string' || !ast.resourcePaths.includes(resource)) {
      throw new Error('PPTX diagram source resource is unavailable');
    }
    const bytes=readPptxResourceBytes(ast,sourceEntries,resource);
    if (!bytes) throw new Error('PPTX diagram source resource is unavailable');
    command = omitUndefined({ ...command, dataBase64: Buffer.from(bytes).toString('base64'), mimeType: ast.resourceMimeTypes[resource] });
  }
  if (!command.dataBase64 || command.svgBase64 || command.replacementMode || command.focalPoint) {
    throw new Error('A diagram node requires one embedded raster picture');
  }
  const staged=stagePptxPictureFill(ast,slide,undefined,command,{
    placement:{mode:'stretch',stretchBounds:emptyPictureFillBounds},
    partStem:'mokrew-diagram-'+slide.id+'-'+shape.id,relationshipStem:'rIdMokrewDiagram',
  });
  const path=staged.fill.partPath;
  if (!path || !staged.asset) throw new Error('PPTX diagram picture requires a new embedded asset');
  const bindings: Record<string, Pick<import('../presentation/diagramModel.js').DiagramMarkup[string], 'relationships' | 'retiredImageIds'>>={};
  const ids=new Set([node.id,...node.drawingIds ?? []]);
  const pictureResource = node.picture.resourceId;
  for(const slot of ['data','drawing']) {
    const part=shape.diagramMarkup?.[slot];
    if (!part) throw new Error('Missing PPTX diagram part: ' + slot);
    const doc = docs[slot];
    if (!doc) throw new Error('Missing PPTX diagram syntax: ' + slot);
    const owner=root(doc);
    const shapes=allDescendants(owner).filter(item=>item.name.localName===(slot==='data'?'pt':'sp')
      && ids.has(attribute(item,'modelId') ?? ''));
    const images=shapes.flatMap(item=>{
      const blip=firstChild(firstChild(firstChild(item,'spPr'),'blipFill'),'blip');
      if (!blip) return [];
      const id=blip.attributes.find(a=>a.name.namespaceUri===profile.relationshipAttributes && a.name.localName==='embed')?.value;
      const relation=part.relationships.find(rel=>rel.id===id);
      if (!relation || relation.targetMode!=='Internal' || !relation.type.endsWith('/image') ||
          blip.attributes.some(a=>a.name.localName==='link') || allDescendants(blip).some(item=>item.name.localName==='svgBlip')) {
        throw new Error('Unsupported linked or layered diagram picture');
      }
      return [{blip,relation}];
    });
    if (!images.length) continue;
    if (images.some(item=>item.relation.resolvedTarget!==pictureResource)) {
      throw new Error('The diagram node has multiple conflicting picture sources');
    }
    const available=part.relationships;
    const id=allocateRelationshipId(available);
    const edits=new Map<OoxmlXmlElement, OoxmlXmlElement>();
    for(const {blip} of images) {
      const replacement=targeted?cloneOoxmlNode(blip):blip;
      setOoxmlAttribute(replacement,ooxmlName('r','embed',profile.relationshipAttributes),id);
      if(targeted) edits.set(blip,replacement);
    }
    if(targeted) docs[slot]=replacePptxDiagramNodes(doc,edits);
    const used=referencedPptxRelationshipIds(root(docs[slot] ?? doc));
    const retired=new Set(images.filter(i=>!used.has(i.relation.id)).map(i=>i.relation.id));
    const replacement=Object.freeze({...itemAt(images, 0).relation,id,target:relativeTarget(part.partPath,path),resolvedTarget:path});
    bindings[slot]={
      relationships:Object.freeze([...available.filter(r=>!retired.has(r.id)),replacement]),
      // Track only former owned image links. Other unknown dependencies survive.
      retiredImageIds:Object.freeze([...new Set([...(part.retiredImageIds??[]),...retired])].filter(r=>r!==id)),
    };
  }
  if (!bindings.drawing) throw new Error('The diagram picture has no native drawing reference');
  const resources={
    pictureFillAssets:Object.freeze({...ast.pictureFillAssets,[path]:staged.asset}),
    resourcePaths:Object.freeze([...new Set([...ast.resourcePaths,path])].sort()),
    resourceMimeTypes:Object.freeze({...ast.resourceMimeTypes,[path]:staged.asset.mimeType}),
  };
  return {bindings,resources};
}
