// @ts-nocheck
import { posix } from 'node:path';
import { INKML_NAMESPACE } from '@mokrew/document/opc/ooxml/ink-ml';
import { updateOoxmlContentTypes } from '@mokrew/document/opc/ooxml/contentTypes';
import { updateOoxmlRelationships } from '@mokrew/document/opc/ooxml/relationships';
import { ooxmlContentTypeForPart } from '@mokrew/document/opc/ooxml/packageModel';
import { OOXML_NAMESPACE } from '@mokrew/document/opc/ooxml/namespaces';
import { cloneOoxmlNode, ooxmlElement, ooxmlName, serializeOoxmlXml } from '@mokrew/document/opc/ooxml/xmlAst';
import { writeArchiveText } from '@mokrew/document/opc/opc/package';
import { allocatePart, allocateRelationshipId, attribute, deletePart, findParent, firstChild, relativeTarget, removeNode,
  requiredShape, shapeIdentity, slideEditContext } from './editorXmlSupport.js';
import { isExclusivelyReferencedBy, relationshipReferences } from './editorSlideLifecycle.js';
import { applyPptxAddImageEdit } from './editorShapesMedia.js';

const contentType = 'application/inkml+xml';
const namespaceAttribute = (prefix, value) => ({ name: ooxmlName('xmlns', prefix, OOXML_NAMESPACE.xmlns), value });
const property = (localName, value) => ({ name: ooxmlName('', localName, ''), value: String(value) });

export function applyPptxAddInkEdit(entries, command) {
  const { slideId, bounds, points, color, width, previewBase64 } = command;
  if (!Array.isArray(points) || points.length < 2 || points.length > 8192 || points.some(point =>
    !point || !Number.isFinite(point.x) || !Number.isFinite(point.y) || point.x < 0 || point.x > 1 || point.y < 0 || point.y > 1)) {
    throw new TypeError('PPTX ink requires 2 to 8192 normalized pen points');
  }
  if (typeof color !== 'string' || !/^#[0-9a-f]{6}$/iu.test(color) || !Number.isFinite(width) || width < .1 || width > 100) {
    throw new TypeError('PPTX ink requires an RGB brush and a positive width in points');
  }
  const original = new Map(entries);
  const id = applyPptxAddImageEdit(entries, { slideId, name: 'Ink', alt: 'Ink stroke', bounds,
    mimeType: 'image/png', dataBase64: previewBase64 });
  const context = slideEditContext(entries, slideId);
  const { profile } = context.inspection;
  const p = profile.presentationml, a = profile.drawingml, r = profile.relationshipAttributes;
  const mc = OOXML_NAMESPACE.markupCompatibility, p14 = OOXML_NAMESPACE.powerpoint2010;
  const modern = (localName, attrs = [], children = []) => ooxmlElement(ooxmlName('p14', localName, p14), attrs, children);
  const fallback = requiredShape(context.slideRoot, id);
  const xfrm = firstChild(firstChild(fallback, 'spPr'), 'xfrm');
  const parent = findParent(context.slideRoot, fallback);
  if (!parent || !xfrm) throw new Error('PPTX ink fallback geometry is unavailable');

  const source = allocatePart(entries, posix.join(posix.dirname(context.inspection.parts.presentation), 'ink'), 'ink', '.xml');
  writeArchiveText(entries, source, inkPart(points, color, width, bounds));
  updateOoxmlContentTypes(entries, { overrides: { [source]: contentType } });
  const relationshipId = allocateRelationshipId(context.slide.relationships);
  updateOoxmlRelationships(entries, context.slide.partPath, { upsert: [{ id: relationshipId, targetMode: 'Internal',
    type: profile.documentRelationships + '/customXml', target: relativeTarget(context.slide.partPath, source) }] });

  const native = ooxmlElement(ooxmlName('p', 'contentPart', p), [
    { name: ooxmlName('p14', 'bwMode', p14), value: 'auto' }, { name: ooxmlName('r', 'id', r), value: relationshipId },
  ], [modern('nvContentPartPr', [], [modern('cNvPr', [property('id', id), property('name', 'Ink'), property('descr', 'Ink stroke')]),
    modern('cNvContentPartPr'), modern('nvPr')]), modern('xfrm', [], xfrm.children.map(cloneOoxmlNode))]);
  const office = ooxmlElement(ooxmlName('mc', 'AlternateContent', mc),
    Object.entries({ mc, p, a, r, p14 }).map(([prefix, uri]) => namespaceAttribute(prefix, uri)), [
      ooxmlElement(ooxmlName('mc', 'Choice', mc), [property('Requires', 'p14')], [native]),
      ooxmlElement(ooxmlName('mc', 'Fallback', mc), [], [fallback]),
    ]);
  parent.children.splice(parent.children.indexOf(fallback), 1, office);
  writeArchiveText(entries, context.slide.partPath, serializeOoxmlXml(context.slideDocument));
  return [...entries].filter(([part, bytes]) => original.get(part) !== bytes).map(([part]) => part);
}

function inkPart(points, color, width, bounds) {
  const w = Math.max(1, bounds.width / 360), h = Math.max(1, bounds.height / 360);
  const trace = points.map(point => `${Math.round(point.x * w)} ${Math.round(point.y * h)}`).join(',');
  const size = (width * 2.54 / 72).toFixed(6);
  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><ink xmlns="${INKML_NAMESPACE}">`
    + '<definitions><context xml:id="penContext"><inkSource><traceFormat>'
    + `<channel name="X" type="integer" units="cm" max="${Math.ceil(w)}"/>`
    + `<channel name="Y" type="integer" units="cm" max="${Math.ceil(h)}"/>`
    + '</traceFormat><channelProperties><channelProperty channel="X" name="resolution" value="1000" units="1/cm"/>'
    + '<channelProperty channel="Y" name="resolution" value="1000" units="1/cm"/></channelProperties></inkSource></context>'
    + `<brush xml:id="penBrush"><brushProperty name="color" value="${color.toUpperCase()}"/>`
    + `<brushProperty name="width" value="${size}" units="cm"/><brushProperty name="height" value="${size}" units="cm"/>`
    + '</brush></definitions>'
    + `<trace xml:id="penTrace" contextRef="#penContext" brushRef="#penBrush">${trace}</trace></ink>`;
}

export function applyPptxEraseInkEdit(entries, command) {
  const context = slideEditContext(entries, command.slideId);
  const { profile } = context.inspection;
  const target = requiredShape(context.slideRoot, command.shapeId);
  if (target.name.localName !== 'contentPart') throw new TypeError('PPTX eraser target is not ink');
  const relationship = context.slide.relationships.find(item => relationshipReferences(target).includes(item.id));
  if (!relationship || relationship.targetMode !== 'Internal'
    || ooxmlContentTypeForPart(context.inspection.packageModel.contentTypes, relationship.resolvedTarget) !== contentType) {
    throw new TypeError('PPTX eraser target has no InkML part');
  }
  let removal = target;
  const parent = findParent(context.slideRoot, target);
  const alternate = findParent(context.slideRoot, parent);
  if (parent?.name.namespaceUri === OOXML_NAMESPACE.markupCompatibility && parent.name.localName === 'Choice'
    && alternate?.name.localName === 'AlternateContent') removal = alternate;
  const owner = findParent(context.slideRoot, removal);
  if (!owner) throw new Error(`PPTX ink parent not found for ${shapeIdentity(target)}`);
  const references = new Set(relationshipReferences(removal));
  removeNode(owner, removal);
  const used = new Set(relationshipReferences(context.slideRoot));
  const removed = context.slide.relationships.filter(item => references.has(item.id) && !used.has(item.id)
    && [profile.documentRelationships + '/image', profile.documentRelationships + '/customXml'].includes(item.type));
  if (removed.length) updateOoxmlRelationships(entries, context.slide.partPath, { removeIds: removed.map(item => item.id) });
  for (const item of removed) {
    if (item.targetMode === 'Internal' && isExclusivelyReferencedBy(context.inspection.packageModel, item.resolvedTarget, context.slide.partPath)) {
      deletePart(entries, item.resolvedTarget);
      updateOoxmlContentTypes(entries, { overrides: { [item.resolvedTarget]: null }, cleanupOrphans: true, cleanupUnusedDefaults: true });
    }
  }
  writeArchiveText(entries, context.slide.partPath, serializeOoxmlXml(context.slideDocument));
}
