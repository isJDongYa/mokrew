// @ts-nocheck
import { picturePlacementElement } from '../presentation/pictureFillMarkup.js';
import { pptxCropPercentage } from '../presentation/coordinates.js';
import { processMarkupCompatibility } from '@mokrew/document/opc/ooxml/mce';
import { OOXML_NAMESPACE, SUPPORTED_PPTX_NAMESPACES } from '@mokrew/document/opc/ooxml/namespaces';
import { cloneOoxmlNode, ooxmlElement, ooxmlName, setOoxmlAttribute } from '@mokrew/document/opc/ooxml/xmlAst';
import { removePptxPictureSources, writePptxPictureSourceMarkup } from '../ast/pictureCreation.js';
import { isPictureBlipExtension } from '../ast/pictureEffectMarkup.js';
import { readPptxResourceBytes } from '../ast/resourceBytes.js';
import { allDescendants, firstChild, insertBeforeNamedChildren, referencedPptxRelationshipIds, removeNode, root } from '../presentation/editorXmlSupport.js';

export function currentPptxDiagramPicture(ast, slide, shape, profile, sourceEntries) {
  const { embedded, link, vector, vectorLink, original } = shape.pictureSources ?? {};
  if (!embedded?.resourceId || !readPptxResourceBytes(ast, sourceEntries, embedded.resourceId)) {
    throw new Error('Each selected SmartArt picture requires an embedded image');
  }
  const native = shape.pictureFillMarkup;
  if (!native) throw new Error('Selected picture has no native fill syntax');
  const picture = cloneOoxmlNode(native.syntax);
  bindMovedNamespaces(picture);
  const raw = new WeakMap();
  const projected = root(processMarkupCompatibility({ kind:'document',children:[picture] }, SUPPORTED_PPTX_NAMESPACES,
    { ignorePreservation:true, onElement(source, active) { raw.set(active,source); } }));
  const blip = raw.get(firstChild(projected,'blip'));
  if (!blip) throw new Error('Selected picture has no native blip');
  const projectedSvg = allDescendants(firstChild(projected,'blip')).find(node =>
    node.name.namespaceUri === OOXML_NAMESPACE.drawingSvg && node.name.localName === 'svgBlip');
  const svg = projectedSvg && raw.get(projectedSvg);
  const relation = (node, name) => node?.attributes.find(item =>
    item.name.namespaceUri === profile.relationshipAttributes && item.name.localName === name)?.value;
  if (relation(blip,'embed') !== embedded.relationshipId || relation(svg,'embed') !== vector?.relationshipId) {
    const retainExistingSvg = svg && vector && [link,vectorLink,original].some(Boolean);
    if (!retainExistingSvg) removePptxPictureSources(blip);
    writePptxPictureSourceMarkup(blip,profile,embedded.relationshipId,vector?.relationshipId,retainExistingSvg ? svg : undefined);
  }
  const fields = ast.dirtyFields['pptx:shape:' + slide.id + ':' + shape.id] ?? [];
  if (fields.includes('crop')) {
    const existing = raw.get(firstChild(projected,'srcRect'));
    const attributes = Object.entries({l:shape.crop.left,t:shape.crop.top,r:shape.crop.right,b:shape.crop.bottom})
      .filter(([,value])=>value!==0).map(([key,value])=>({name:ooxmlName('',key,''),value:pptxCropPercentage(value, profile.drawingml)}));
    if (existing) replaceNativeChild(picture,existing,attributes.length ? ooxmlElement(ooxmlName('a','srcRect',profile.drawingml),attributes) : undefined);
    else if (attributes.length) insertBeforeNamedChildren(picture,ooxmlElement(ooxmlName('a','srcRect',profile.drawingml),attributes),['tile','stretch']);
  }
  if (fields.includes('fillMode')) {
    const mode = shape.fillMode;
    const existing = raw.get(firstChild(projected,'tile') ?? firstChild(projected,'stretch'));
    const replacement = picturePlacementElement(profile,mode==='tile' ? shape.tile : undefined);
    if (existing) replaceNativeChild(picture,existing,replacement);
    else picture.children.push(replacement);
  }
  if (fields.includes('pictureEffectMarkup') && shape.pictureEffectMarkup) {
    const extensions = blip.children.filter(node => isPictureBlipExtension(node,profile.drawingml));
    blip.children = [...shape.pictureEffectMarkup.children.flatMap(node =>
      isPictureBlipExtension(node,profile.drawingml) ? extensions.splice(0,1) : [cloneOoxmlNode(node)]), ...extensions];
  }
  const available = new Map(native.relationships.filter(item => item.type.endsWith('/image')).map(item => [item.id,item]));
  const imageType = profile.relationshipAttributes + '/image';
  for (const source of [embedded,link,vector,vectorLink,original].filter(Boolean)) {
    if (source.resourceId) available.set(source.relationshipId,{ id:source.relationshipId,type:imageType,
      targetMode:'Internal',resolvedTarget:source.resourceId,target:source.target });
    else if (source.targetMode === 'External') available.set(source.relationshipId,{
      id:source.relationshipId,type:imageType,targetMode:'External',target:source.target,
    });
  }
  const relationships = new Map();
  for (const id of referencedPptxRelationshipIds(picture)) {
    const candidate = available.get(id);
    if (!candidate || (candidate.targetMode === 'Internal' && !readPptxResourceBytes(ast,sourceEntries,candidate.resolvedTarget))) {
      throw new Error('The selected picture contains a missing native image dependency: ' + id);
    }
    relationships.set(id,candidate);
  }
  return { picture,relationships };
}

function replaceNativeChild(picture, old, replacement) {
  const owner = [picture,...allDescendants(picture)].find(node => node.children.includes(old));
  if (!owner) throw new Error('Native picture fill source is unavailable');
  const index = owner.children.indexOf(old);
  if (replacement) owner.children.splice(index,1,replacement);
  else removeNode(owner,old);
}

function bindMovedNamespaces(picture) {
  const visited = new Set(picture.attributes.filter(item => item.name.namespaceUri === OOXML_NAMESPACE.xmlns)
    .map(item => item.name.localName));
  const names = [picture,...allDescendants(picture)].flatMap(node => [node.name,...node.attributes.map(item=>item.name)]);
  for (const {prefix,namespaceUri} of names) {
    if (!prefix || !namespaceUri || prefix === 'xml' || prefix === 'xmlns' || visited.has(prefix)) continue;
    setOoxmlAttribute(picture,ooxmlName('xmlns',prefix,OOXML_NAMESPACE.xmlns),namespaceUri);
    visited.add(prefix);
  }
}
