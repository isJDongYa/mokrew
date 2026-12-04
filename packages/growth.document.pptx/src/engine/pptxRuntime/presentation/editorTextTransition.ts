// @ts-nocheck
// Ported from Echo Ink Studio echoink.growth.document.pptx/src/pptxRuntime/presentation/editorTextTransition.mjs
import * as path from 'node:path';
import { readArchiveText, writeArchiveText } from '@mokrew/document/opc/opc/package';
import { OOXML_NAMESPACE, SUPPORTED_PPTX_NAMESPACES } from '@mokrew/document/opc/ooxml/namespaces';
import { processMarkupCompatibility } from '@mokrew/document/opc/ooxml/mce';
import { updateOoxmlContentTypes } from '@mokrew/document/opc/ooxml/contentTypes';
import { ooxmlContentTypeForPart } from '@mokrew/document/opc/ooxml/packageModel';
import { updateOoxmlRelationships } from '@mokrew/document/opc/ooxml/relationships';
import {
  cloneOoxmlNode,
  ooxmlElement,
  ooxmlName,
  parseOoxmlXml,
  serializeOoxmlXml,
  setOoxmlAttribute,
} from '@mokrew/document/opc/ooxml/xmlAst';
import { inspectPptxPackage, pptxRelationshipsFor } from './package.js';
import { groupTopLevelPptxShapes, ungroupTopLevelPptxShape } from './shapeGrouping.js';
import { createPptxTableGraphicFrame } from './tableCreation.js';
import { createPptxChart } from './chartCreation.js';
import { arrangeTopLevelPptxShapes } from './shapeArrangement.js';
import { validatePptxTransitionEffect } from './transitionValidation.js';
import { writePptxDecorativeObject } from './decorativeObjects.js';
import { SLIDE_CONTENT_TYPE, NOTES_CONTENT_TYPE, COMMENTS_CONTENT_TYPE, COMMENT_AUTHORS_CONTENT_TYPE, LEGACY_COMMENT_PRESENCE_EXTENSION_URI, CHART_CONTENT_TYPE, IMAGE_FORMATS, VIDEO_FORMATS, AUDIO_FORMATS, SLIDE_SIZE_TYPES, CATEGORY_VALUE_CHARTS, INSERTABLE_PRESET_SHAPES, INSERTABLE_CONNECTOR_PRESETS, BASIC_ENTRANCE_ANIMATIONS, ANIMATION_TRIGGER_NODE_TYPES, SAFE_PPTX_TEXT_ACTIONS, PPTX_RELATIVE_SHAPE_ACTIONS, SECTION_EXTENSION_URI, MEDIA_EXTENSION_URI, MEDIA_RELATIONSHIP_TYPE } from './editorConstants.js';
import { slideEditContext, requiredSlide, requiredShape, drawingLockContext, setShapeLocks, directShapeIdentity, shapeLockEnabled, assertShapeUnlocked, explicitShapeTransform, assertShapeTransformUnlocked, selectedTopLevelShapes, assertShapeArrangementUnlocked, projectedArrangementBounds, allShapeNodes, shapeIdentity, placeholderType, ensureTextBody, createTextBody, replaceTextBodyParagraphs, paragraphElement, textCharacterPropertiesElement, tabStopListElement, highlightElement, runHyperlinkElement, textSpacingElement, bulletElement, textElement, ensureTransform, transformElement, ensureShapeProperties, setSolidFill, solidFillElement, setLine, removeFillChildren, replaceOrderedChildren, replaceString, distributeText, setElementText, validateParagraphs, validateBounds, allocateSlideId, allocateShapeId, allocateRelationshipId, allocateSiblingPart, allocatePart, relationshipPart, relativeTarget, deletePart, insertionPosition, existingPosition, insertElementAt, insertBeforeNamedChildren, ensureChild, findParent, removeNode, root, elementChildren, elementChildrenInNamespace, firstChildInNamespace, firstChild, allDescendants, descendants, firstDescendant, attribute, elementText, paragraphAlignment, validateColor, validatedId, nonemptyString, string, safeInteger, positiveSafeInteger, nonnegativeInteger, finite, textCoordinate32, positiveFinite, nonnegativeFinite, percentageNumber, requiredBoolean, xmlToken } from './editorXmlSupport.js';
import { duplicateSlide, insertSectionMembership, cloneOwnedSlideParts, moveSlide, deleteSlide, isExclusivelyReferencedBy, ownedShapeRelationship, relationshipReferences, relationshipAttributeValue, removeDescendantsWhere, imageBytes, videoBytes, audioBytes, startsWithBytes, containsByteSequence, addSlide, setSlideHidden, setSlideLayout } from './editorSlideLifecycle.js';
import { removeUnusedPptxResourceRelationship } from './editorShapesMedia.js';
import { referencedPptxRelationshipIds } from './editorXmlSupport.js';
import { replaceTextBodyCharacters } from './editorXmlSupport.js';
import { setPaintElement, setShapePaint } from './editorXmlSupport.js';
import { pptxNaturalPictureSize } from './pictureResources.js';
import { normalizeSlideBackground } from './slideBackground.js';
export function applyPptxShapeTextEdit(entries, command, options = {}) {
  const context = slideEditContext(entries, command.slideId);
  const shape = requiredShape(context.slideRoot, command.shapeId);
  if (options.validateLocks !== false) assertShapeUnlocked(shape, 'noTextEdit', 'text editing');
  const textBody = ensureTextBody(shape, context.inspection.profile);
  const previousRelationshipIds = referencedPptxRelationshipIds(textBody);
  const relationshipPlan = preparePptxTextRelationships(context, validateParagraphs(command.paragraphs));
  replaceTextBodyParagraphs(textBody, relationshipPlan.paragraphs, context.inspection.profile);
  writeArchiveText(entries, context.slide.partPath, serializeOoxmlXml(context.slideDocument));
  reconcilePptxTextRelationships(context, previousRelationshipIds, relationshipPlan.upsert);
}

export function applyPptxShapeTextCharacters(entries, command) {
  const context = slideEditContext(entries, command.slideId);
  const shape = requiredShape(context.slideRoot, command.shapeId);
  const body = firstChild(shape, 'txBody');
  if (!body) throw new Error('PPTX shape has no text body: ' + command.shapeId);
  replaceTextBodyCharacters(body, command.paragraphs);
  writeArchiveText(entries, context.slide.partPath, serializeOoxmlXml(context.slideDocument));
}

export function applyPptxShapeActionEdit(entries, command) {
  const context = slideEditContext(entries, command.slideId);
  const shape = requiredShape(context.slideRoot, command.shapeId);
  const identity = directShapeIdentity(shape);
  if (!identity) throw new Error(`PPTX shape has no non-visual identity: ${command.shapeId}`);
  const event = command.event === 'hover' ? 'hlinkHover' : 'hlinkClick';
  const previous = firstChild(identity, event);
  const previousRelationshipIds = previous ? referencedPptxRelationshipIds(previous) : new Set();
  if (previous) removeNode(identity, previous);
  const upsert = [];
  if (command.action !== null) {
    const action = command.action;
    if (!action || typeof action !== 'object' || Array.isArray(action)) throw new TypeError('PPTX shape action must be an object or null');
    const attributes = [
      { name: ooxmlName('xmlns', 'a', OOXML_NAMESPACE.xmlns), value: context.inspection.profile.drawingml },
      { name: ooxmlName('xmlns', 'r', OOXML_NAMESPACE.xmlns), value: context.inspection.profile.relationshipAttributes },
    ];
    if (action.kind === 'external') {
      const target = nonemptyString(action.target, 'shape action target');
      validateSafePptxHyperlinkTarget(target);
      const relationshipType = `${context.inspection.profile.documentRelationships}/hyperlink`;
      let relationship = context.slide.relationships.find((candidate) => candidate.type === relationshipType
        && candidate.targetMode === 'External' && candidate.target === target);
      if (!relationship) {
        relationship = { id: allocateRelationshipId(context.slide.relationships), type: relationshipType, target, targetMode: 'External' };
        upsert.push(relationship);
      }
      attributes.push({ name: ooxmlName('r', 'id', context.inspection.profile.relationshipAttributes), value: relationship.id });
    }
    else if (action.kind === 'slide') {
      const targetSlide = requiredSlide(context.inspection, action.targetSlideId);
      const relationshipType = `${context.inspection.profile.documentRelationships}/slide`;
      let relationship = context.slide.relationships.find((candidate) => candidate.type === relationshipType
        && candidate.targetMode === 'Internal' && candidate.resolvedTarget === targetSlide.partPath);
      if (!relationship) {
        relationship = {
          id: allocateRelationshipId(context.slide.relationships), type: relationshipType,
          target: relativeTarget(context.slide.partPath, targetSlide.partPath), targetMode: 'Internal',
        };
        upsert.push(relationship);
      }
      attributes.push({ name: ooxmlName('r', 'id', context.inspection.profile.relationshipAttributes), value: relationship.id });
      attributes.push({ name: ooxmlName('', 'action', ''), value: 'ppaction://hlinksldjump' });
    }
    else if (action.kind === 'relative') {
      const jump = PPTX_RELATIVE_SHAPE_ACTIONS[action.jump];
      if (!jump) throw new TypeError(`Unsupported PPTX relative shape action: ${action.jump}`);
      attributes.push({ name: ooxmlName('', 'action', ''), value: `ppaction://hlinkshowjump?jump=${jump}` });
    }
    else throw new TypeError(`Unsupported PPTX shape action kind: ${action.kind}`);
    if (action.tooltip !== undefined) {
      const tooltip = string(action.tooltip, 'shape action tooltip');
      if (tooltip.length > 255) throw new RangeError('PPTX shape action tooltip cannot exceed 255 characters');
      attributes.push({ name: ooxmlName('', 'tooltip', ''), value: tooltip });
    }
    const link = ooxmlElement(ooxmlName('a', event, context.inspection.profile.drawingml), attributes);
    insertBeforeNamedChildren(identity, link, event === 'hlinkClick' ? ['hlinkHover', 'extLst'] : ['extLst']);
  }
  writeArchiveText(entries, context.slide.partPath, serializeOoxmlXml(context.slideDocument));
  reconcilePptxTextRelationships(context, previousRelationshipIds, upsert, ['slide']);
}

export function preparePptxTextRelationships(context, paragraphs) {
  const hyperlinkRelationshipType = `${context.inspection.profile.documentRelationships}/hyperlink`;
  const imageRelationshipType = `${context.inspection.profile.documentRelationships}/image`;
  const relationships = [...context.slide.relationships];
  const upsert = [];
  const importedPictures = new Map();
  const preparedParagraphs = paragraphs.map((paragraph) => ({
    ...paragraph,
    ...(paragraph.bullet?.kind === 'picture' ? {
      bullet: preparePptxPictureBullet(context, paragraph.bullet, {
        imageRelationshipType, importedPictures, relationships, upsert,
      }),
    } : {}),
    runs: paragraph.runs.map((source) => {
      let run = source;
      if (source.textPaint?.kind === 'image') {
        const { relationshipId } = preparePptxPictureBullet(context, source.textPaint, { imageRelationshipType, importedPictures, relationships, upsert });
        const { mimeType, dataBase64, ...retainedPaint } = source.textPaint;
        run = { ...source, textPaint: { ...retainedPaint, relationshipId } };
      }
      if (run.hyperlink === undefined || run.hyperlink === null) return run;
      if (!run.hyperlink || typeof run.hyperlink !== 'object' || Array.isArray(run.hyperlink)
        || !['external', 'internal'].includes(run.hyperlink.kind)) {
        throw new TypeError('PPTX text hyperlink must be an external or internal hyperlink object');
      }
      const target = nonemptyString(run.hyperlink.target, 'hyperlink target');
      let relationship;
      if (run.hyperlink.relationshipId !== undefined) {
        const relationshipId = nonemptyString(run.hyperlink.relationshipId, 'hyperlink relationshipId');
        relationship = relationships.find(({ id }) => id === relationshipId);
        const matches = run.hyperlink.kind === 'external'
          ? relationship?.type === hyperlinkRelationshipType && relationship.targetMode === 'External' && relationship.target === target
          : relationship?.type === `${context.inspection.profile.documentRelationships}/slide`
            && relationship.targetMode === 'Internal' && relationship.resolvedTarget === target;
        if (!matches) {
          throw new Error(`PPTX text hyperlink relationship is stale or mismatched: ${relationshipId}`);
        }
      } else if (run.hyperlink.kind === 'external') {
        validateSafePptxHyperlinkTarget(target);
        relationship = relationships.find((candidate) => candidate.type === hyperlinkRelationshipType
          && candidate.targetMode === 'External' && candidate.target === target);
        if (!relationship) {
          relationship = { id: allocateRelationshipId(relationships), type: hyperlinkRelationshipType, target, targetMode: 'External' };
          relationships.push(relationship);
          upsert.push(relationship);
        }
      } else throw new TypeError('PPTX internal text hyperlink requires an existing relationshipId');
      return { ...run, hyperlink: { kind: run.hyperlink.kind, target, relationshipId: relationship.id } };
    }),
  }));
  return { paragraphs: preparedParagraphs, upsert };
}

function preparePptxPictureBullet(context, bullet, plan) {
  const hasRelationship = bullet.relationshipId !== undefined;
  const hasImageData = bullet.mimeType !== undefined || bullet.dataBase64 !== undefined;
  if (hasRelationship && hasImageData) {
    throw new TypeError('PPTX picture bullet must use either relationshipId or image data, not both');
  }
  if (hasRelationship) {
    const relationshipId = nonemptyString(bullet.relationshipId, 'picture bullet relationshipId');
    const relationship = plan.relationships.find(({ id }) => id === relationshipId);
    if (relationship?.type !== plan.imageRelationshipType || relationship.targetMode !== 'Internal'
      || !relationship.resolvedTarget || !context.entries.has(relationship.resolvedTarget)) {
      throw new Error(`PPTX picture bullet image relationship is stale or mismatched: ${relationshipId}`);
    }
    return { kind: 'picture', relationshipId };
  }
  if (!hasImageData) throw new TypeError('PPTX picture bullet requires relationshipId or image data');
  const mimeType = bullet.mimeType;
  const dataBase64 = bullet.dataBase64;
  const cacheKey = `${mimeType}\u0000${dataBase64}`;
  const imported = plan.importedPictures.get(cacheKey);
  if (imported) return imported;
  const bytes = imageBytes({ mimeType, dataBase64 });
  const extension = IMAGE_FORMATS[mimeType];
  const mediaDirectory = path.posix.join(path.posix.dirname(context.inspection.parts.presentation), 'media');
  const mediaPart = allocatePart(context.entries, mediaDirectory, 'image', `.${extension}`);
  context.entries.set(mediaPart, bytes);
  updateOoxmlContentTypes(context.entries, { defaults: { [extension]: mimeType } });
  const relationship = {
    id: allocateRelationshipId(plan.relationships),
    type: plan.imageRelationshipType,
    target: relativeTarget(context.slide.partPath, mediaPart),
    targetMode: 'Internal',
    resolvedTarget: mediaPart,
  };
  plan.relationships.push(relationship);
  plan.upsert.push(relationship);
  const prepared = { kind: 'picture', relationshipId: relationship.id };
  plan.importedPictures.set(cacheKey, prepared);
  return prepared;
}

export function reconcilePptxTextRelationships(context, previousRelationshipIds, newRelationships, additionalTypes = []) {
  const managedRelationshipTypes = new Set([
    `${context.inspection.profile.documentRelationships}/hyperlink`,
    `${context.inspection.profile.documentRelationships}/image`,
    ...additionalTypes.map(name => `${context.inspection.profile.documentRelationships}/${name}`),
  ]);
  const referencedIds = referencedPptxRelationshipIds(context.slideRoot);
  const removeIds = context.slide.relationships
    .filter(({ id, type }) => previousRelationshipIds.has(id) && managedRelationshipTypes.has(type) && !referencedIds.has(id))
    .map(({ id }) => id);
  const upsert = newRelationships
    .filter(({ id }) => referencedIds.has(id))
    .map(({ id, type, target, targetMode }) => ({ id, type, target, targetMode }));
  updateOoxmlRelationships(context.entries, context.slide.partPath, { upsert, removeIds });
  const removedImageParts = context.slide.relationships
    .filter(({ id, type, targetMode }) => removeIds.includes(id)
      && type === `${context.inspection.profile.documentRelationships}/image`
      && targetMode === 'Internal')
    .map(({ resolvedTarget }) => resolvedTarget)
    .filter(Boolean)
    .filter((partPath) => !pptxPartReferencedAfterRelationshipRemoval(
      context.inspection.packageModel, partPath, context.slide.partPath, new Set(removeIds),
    ));
  for (const partPath of new Set(removedImageParts)) deletePart(context.entries, partPath);
  if (removedImageParts.length > 0) {
    updateOoxmlContentTypes(context.entries, {
      overrides: Object.fromEntries(removedImageParts.map((partPath) => [partPath, null])),
      cleanupOrphans: true,
      cleanupUnusedDefaults: true,
    });
  }
}

function pptxPartReferencedAfterRelationshipRemoval(packageModel, targetPart, ownerPart, removeIds) {
  return packageModel.relationshipSets.some(({ sourcePart, relationships }) => relationships.some((relationship) =>
    relationship.targetMode === 'Internal'
    && relationship.resolvedTarget === targetPart
    && !(sourcePart === ownerPart && removeIds.has(relationship.id))));
}

export function validateSafePptxHyperlinkTarget(target) {
  if (target.length > 2_048 || /[\u0000-\u001F\u007F]/u.test(target)) throw new TypeError('PPTX hyperlink target is invalid');
  let parsed;
  try { parsed = new URL(target); } catch { throw new TypeError('PPTX hyperlink target must be an absolute HTTP, HTTPS, or mailto URI'); }
  if (!['http:', 'https:', 'mailto:'].includes(parsed.protocol)) throw new TypeError('PPTX hyperlink target scheme is not safe');
  if (['http:', 'https:'].includes(parsed.protocol) && !parsed.hostname) throw new TypeError('PPTX hyperlink HTTP target must include a host');
}

export function applyPptxShapeTransformEdit(entries, command, options = {}) {
  const context = slideEditContext(entries, command.slideId);
  const shape = requiredShape(context.slideRoot, command.shapeId);
  const bounds = validateBounds(command.bounds);
  if (options.validateLocks !== false) assertShapeTransformUnlocked(shape, bounds, command.rotation);
  const transform = ensureTransform(shape, context.inspection.profile);
  const offset = ensureChild(transform, 'off', transform.name.prefix, transform.name.namespaceUri);
  const extent = ensureChild(transform, 'ext', transform.name.prefix, transform.name.namespaceUri);
  setOoxmlAttribute(offset, ooxmlName('', 'x', ''), String(bounds.x));
  setOoxmlAttribute(offset, ooxmlName('', 'y', ''), String(bounds.y));
  setOoxmlAttribute(extent, ooxmlName('', 'cx', ''), String(bounds.width));
  setOoxmlAttribute(extent, ooxmlName('', 'cy', ''), String(bounds.height));
  if (command.rotation !== undefined) {
    const rotation = finite(command.rotation, 'rotation');
    setOoxmlAttribute(transform, ooxmlName('', 'rot', ''), rotation === 0 ? undefined : String(Math.round(rotation * 60_000)));
  }
  if (command.flipHorizontal !== undefined) {
    setOoxmlAttribute(transform, ooxmlName('', 'flipH', ''), command.flipHorizontal ? '1' : undefined);
  }
  if (command.flipVertical !== undefined) {
    setOoxmlAttribute(transform, ooxmlName('', 'flipV', ''), command.flipVertical ? '1' : undefined);
  }
  writeArchiveText(entries, context.slide.partPath, serializeOoxmlXml(context.slideDocument));
}

export function applyPptxShapeStyleEdit(entries, command) {
  const context = slideEditContext(entries, command.slideId);
  const shape = requiredShape(context.slideRoot, command.shapeId);
  const shapeProperties = ensureShapeProperties(shape, context.inspection.profile);
  const previous = command.fill !== undefined && firstChildInNamespace(shapeProperties, 'blipFill', context.inspection.profile.drawingml);
  if (command.fill !== undefined) setShapePaint(shapeProperties, command.fill, context.inspection.profile);
  if (command.line !== undefined) setLine(shapeProperties, command.line, context.inspection.profile);
  writeArchiveText(entries, context.slide.partPath, serializeOoxmlXml(context.slideDocument));
  if (previous) reconcilePptxTextRelationships(context, referencedPptxRelationshipIds(previous), []);
}

export function applyPptxShapePictureFillEdit(entries, command) {
  const context = slideEditContext(entries, command.slideId);
  const shape = requiredShape(context.slideRoot, command.shapeId);
  if (shape.name.localName !== 'sp') throw new TypeError('PPTX picture fill requires a drawing shape');
  assertShapeUnlocked(shape, 'noSelect', 'picture fill');
  const { profile } = context.inspection;
  const properties = ensureShapeProperties(shape, profile);
  const previous = firstChildInNamespace(properties, 'blipFill', profile.drawingml);
  setOoxmlAttribute(properties, ooxmlName('xmlns', 'a', OOXML_NAMESPACE.xmlns), profile.drawingml);
  setOoxmlAttribute(properties, ooxmlName('xmlns', 'r', OOXML_NAMESPACE.xmlns), profile.relationshipAttributes);
  const previousIds = previous ? referencedPptxRelationshipIds(previous) : new Set();
  const relationships = [];
  setPaintElement(properties, preparePicturePaint(context, previous, command.fill, relationships));
  writeArchiveText(entries, context.slide.partPath, serializeOoxmlXml(context.slideDocument));
  reconcilePptxTextRelationships(context, previousIds, relationships);
  return shapeIdentity(shape);
}

export function applyPptxShapeMetadataEdit(entries, command) {
  const context = slideEditContext(entries, command.slideId);
  const shape = requiredShape(context.slideRoot, command.shapeId);
  if (command.kind === 'presentation.setShapeHidden') {
    const identity = directShapeIdentity(shape);
    if (!identity) throw new Error(`PPTX shape has no non-visual identity: ${command.shapeId}`);
    setOoxmlAttribute(identity, ooxmlName('', 'hidden', ''), requiredBoolean(command.hidden, 'hidden') ? '1' : undefined);
  } else if (command.kind === 'presentation.setShapeLocks') {
    setShapeLocks(shape, command.locks, context.inspection.profile);
  } else if (command.kind === 'presentation.setShapeName') {
    const identity = directShapeIdentity(shape);
    if (!identity) throw new Error(`PPTX shape has no non-visual identity: ${command.shapeId}`);
    setOoxmlAttribute(identity, ooxmlName('', 'name', ''), nonemptyString(command.name, 'shape name'));
  } else if (command.kind === 'presentation.setShapeAltText') {
    const identity = directShapeIdentity(shape);
    if (!identity) throw new Error(`PPTX shape has no non-visual identity: ${command.shapeId}`);
    for (const [field, name] of [['title', 'title'], ['description', 'descr']]) {
      if (!(field in command)) continue;
      const value = command[field];
      setOoxmlAttribute(identity, ooxmlName('', name, ''), value === null ? undefined : string(value, field));
    }
  } else if (command.kind === 'presentation.setShapeDecorative') {
    const identity = directShapeIdentity(shape);
    if (!identity) throw new Error(`PPTX shape has no non-visual identity: ${command.shapeId}`);
    writePptxDecorativeObject(identity, context.inspection.profile.drawingml, requiredBoolean(command.decorative, 'decorative'));
  } else throw new Error(`Unsupported PPTX shape metadata command: ${command.kind}`);
  writeArchiveText(entries, context.slide.partPath, serializeOoxmlXml(context.slideDocument));
}

export function applyPptxShapesMetadataEdit(entries, command) {
  const context = slideEditContext(entries, command.slideId);
  if (!Array.isArray(command.shapeIds) || command.shapeIds.length === 0 || new Set(command.shapeIds).size !== command.shapeIds.length) {
    throw new TypeError('PPTX shapeIds must contain unique shape identities');
  }
  const shapes = command.shapeIds.map((shapeId) => requiredShape(context.slideRoot, shapeId));
  const hidden = requiredBoolean(command.hidden, 'hidden');
  for (const shape of shapes) {
    const identity = directShapeIdentity(shape);
    if (!identity) throw new Error(`PPTX shape has no non-visual identity: ${shapeIdentity(shape)}`);
    setOoxmlAttribute(identity, ooxmlName('', 'hidden', ''), hidden ? '1' : undefined);
  }
  writeArchiveText(entries, context.slide.partPath, serializeOoxmlXml(context.slideDocument));
}

export function applyPptxNotesTextEdit(entries, command) {
  const context = slideEditContext(entries, command.slideId);
  const paragraphs = validateParagraphs(command.paragraphs);
  const relation = context.slide.relationships.find(({ type }) => type === `${context.inspection.profile.documentRelationships}/notesSlide`)
    ?? createNotesSlide(entries, context, paragraphs);
  const document = parseOoxmlXml(readArchiveText(entries, relation.resolvedTarget), relation.resolvedTarget);
  const notesRoot = root(document);
  const shapeTree = firstDescendant(notesRoot, 'spTree');
  const notesShape = elementChildren(shapeTree).find((shape) => placeholderType(shape) === 'body')
    ?? elementChildren(shapeTree).find((shape) => firstDescendant(shape, 'txBody'));
  if (!notesShape) throw new Error(`PPTX notes slide has no text body: ${relation.resolvedTarget}`);
  const textBody = ensureTextBody(notesShape, context.inspection.profile);
  replaceTextBodyParagraphs(textBody, paragraphs, context.inspection.profile);
  writeArchiveText(entries, relation.resolvedTarget, serializeOoxmlXml(document));
}

function createNotesSlide(entries, context, paragraphs) {
  const { inspection, slide } = context;
  const profile = inspection.profile;
  const directory = path.posix.join(path.posix.dirname(inspection.parts.presentation), 'notesSlides');
  const partPath = allocatePart(entries, directory, 'notesSlide', '.xml');
  const relationshipId = allocateRelationshipId(slide.relationships);
  const p = profile.presentationml;
  const a = profile.drawingml;
  const xmlns = 'http://www.w3.org/2000/xmlns/';
  const document = {
    kind: 'document', declaration: { version: '1.0', encoding: 'UTF-8', standalone: 'yes' }, children: [
      ooxmlElement(ooxmlName('p', 'notes', p), [
        { name: ooxmlName('xmlns', 'p', xmlns), value: p },
        { name: ooxmlName('xmlns', 'a', xmlns), value: a },
        { name: ooxmlName('xmlns', 'r', xmlns), value: profile.relationshipAttributes },
      ], [
        ooxmlElement(ooxmlName('p', 'cSld', p), [], [
          ooxmlElement(ooxmlName('p', 'spTree', p), [], [
            ooxmlElement(ooxmlName('p', 'nvGrpSpPr', p), [], [
              ooxmlElement(ooxmlName('p', 'cNvPr', p), [{ name: ooxmlName('', 'id', ''), value: '1' }, { name: ooxmlName('', 'name', ''), value: '' }]),
              ooxmlElement(ooxmlName('p', 'cNvGrpSpPr', p)),
              ooxmlElement(ooxmlName('p', 'nvPr', p)),
            ]),
            ooxmlElement(ooxmlName('p', 'grpSpPr', p), [], [transformElement({ x: 0, y: 0, width: 1, height: 1 }, profile)]),
            ooxmlElement(ooxmlName('p', 'sp', p), [], [
              ooxmlElement(ooxmlName('p', 'nvSpPr', p), [], [
                ooxmlElement(ooxmlName('p', 'cNvPr', p), [{ name: ooxmlName('', 'id', ''), value: '2' }, { name: ooxmlName('', 'name', ''), value: 'Notes Placeholder' }]),
                ooxmlElement(ooxmlName('p', 'cNvSpPr', p), [{ name: ooxmlName('', 'txBox', ''), value: '1' }]),
                ooxmlElement(ooxmlName('p', 'nvPr', p), [], [ooxmlElement(ooxmlName('p', 'ph', p), [{ name: ooxmlName('', 'type', ''), value: 'body' }])]),
              ]),
              ooxmlElement(ooxmlName('p', 'spPr', p)),
              createTextBody(paragraphs, profile),
            ]),
          ]),
        ]),
        ooxmlElement(ooxmlName('p', 'clrMapOvr', p), [], [ooxmlElement(ooxmlName('a', 'masterClrMapping', a))]),
      ]),
    ],
  };
  writeArchiveText(entries, partPath, serializeOoxmlXml(document));
  updateOoxmlContentTypes(entries, { overrides: { [partPath]: NOTES_CONTENT_TYPE } });
  updateOoxmlRelationships(entries, slide.partPath, { upsert: [{
    id: relationshipId,
    type: `${profile.documentRelationships}/notesSlide`,
    target: relativeTarget(slide.partPath, partPath),
    targetMode: 'Internal',
  }] });
  const notesRelationships = [{
    id: 'rId1',
    type: `${profile.documentRelationships}/slide`,
    target: relativeTarget(partPath, slide.partPath),
    targetMode: 'Internal',
  }];
  const notesMaster = inspection.parts.notesMasters[0];
  if (notesMaster) notesRelationships.push({
    id: 'rId2',
    type: `${profile.documentRelationships}/notesMaster`,
    target: relativeTarget(partPath, notesMaster.partPath),
    targetMode: 'Internal',
  });
  updateOoxmlRelationships(entries, partPath, { upsert: notesRelationships });
  return Object.freeze({ resolvedTarget: partPath, targetMode: 'Internal' });
}

export function applyPptxReplaceTextEdit(entries, command) {
  const inspection = inspectPptxPackage(entries);
  const search = nonemptyString(command.search, 'search');
  const replacement = string(command.replacement, 'replacement');
  const selected = command.slideId === undefined
    ? inspection.parts.slides
    : [requiredSlide(inspection, command.slideId)];
  let replacements = 0;
  for (const slide of selected) {
    const document = parseOoxmlXml(readArchiveText(entries, slide.partPath), slide.partPath);
    const slideRoot = root(document);
    let changed = false;
    for (const shape of allShapeNodes(slideRoot)) {
      const textElements = descendants(shape, 't');
      const values = textElements.map(elementText);
      const original = values.join('');
      if (!original) continue;
      const result = replaceString(original, search, replacement, command);
      if (result.count === 0) continue;
      replacements += result.count;
      changed = true;
      distributeText(textElements, result.value, values);
      if (command.all === false) break;
    }
    if (changed) writeArchiveText(entries, slide.partPath, serializeOoxmlXml(document));
    if (replacements > 0 && command.all === false) break;
  }
  if (replacements === 0) throw new Error(`PPTX text was not found: ${search}`);
}

export function applyPptxSlideStructureEdit(entries, command) {
  if (command.kind === 'presentation.duplicateSlide') duplicateSlide(entries, command);
  else if (command.kind === 'presentation.moveSlide') moveSlide(entries, command);
  else if (command.kind === 'presentation.deleteSlide') deleteSlide(entries, command);
  else if (command.kind === 'presentation.addSlide') addSlide(entries, command);
  else if (command.kind === 'presentation.setSlideHidden') setSlideHidden(entries, command);
  else if (command.kind === 'presentation.setSlideLayout') setSlideLayout(entries, command);
  else throw new Error(`Unsupported PPTX slide structure command: ${command.kind}`);
}

export function applyPptxSlideBackgroundEdit(entries, command) {
  const context = slideEditContext(entries, command.slideId);
  const profile = context.inspection.profile;
  const commonSlide = firstChild(context.slideRoot, 'cSld');
  if (!commonSlide) throw new Error(`PPTX slide has no common slide data: ${context.slide.partPath}`);
  const existing = firstChild(commonSlide, 'bg');
  const previousIds = existing ? referencedPptxRelationshipIds(existing) : new Set();
  const imageEdit = command.kind === 'presentation.setSlideBackgroundImage';
  const oldPicture = firstChild(firstChild(existing, 'bgPr'), 'blipFill');
  const relationships = [];
  if (command.background === null) {
    if (!existing || (imageEdit && !oldPicture)) return;
    removeNode(commonSlide, existing);
  } else {
    const background = existing ?? ooxmlElement(ooxmlName('p', 'bg', profile.presentationml));
    if (!existing) insertBeforeNamedChildren(commonSlide, background, ['spTree', 'custDataLst', 'controls', 'extLst']);
    const reference = firstChild(background, 'bgRef');
    if (reference) removeNode(background, reference);
    let properties = firstChild(background, 'bgPr');
    if (!properties) {
      properties = ooxmlElement(ooxmlName('p', 'bgPr', profile.presentationml));
      background.children.unshift(properties);
    }
    const drawingNamespace = ooxmlName('xmlns', 'a', OOXML_NAMESPACE.xmlns);
    setOoxmlAttribute(properties, drawingNamespace, profile.drawingml);
    if (imageEdit) {
      setOoxmlAttribute(properties, ooxmlName('xmlns', 'r', OOXML_NAMESPACE.xmlns), profile.relationshipAttributes);
      setPaintElement(properties, preparePicturePaint(context, oldPicture, command.background, relationships));
    } else {
      setShapePaint(properties, normalizeSlideBackground(command.background), profile);
    }
  }
  writeArchiveText(entries, context.slide.partPath, serializeOoxmlXml(context.slideDocument));
  if (imageEdit || previousIds.size) reconcilePptxTextRelationships(context, previousIds, relationships);
}

function preparePicturePaint(context, previous, fill, relationships) {
  if (!fill || !['tile', 'stretch'].includes(fill.mode)) throw new TypeError('PPTX picture fill requires a tile or stretch mode');
  const profile = context.inspection.profile;
  const drawing = (name, fields = {}, children = []) => ooxmlElement(ooxmlName('a', name, profile.drawingml),
    Object.entries(fields).map(([key, value]) => ({ name: ooxmlName('', key, ''), value: String(value) })), children);
  let picture;
  if (fill.dataBase64 === undefined) {
    if (!previous || !firstChild(previous, 'blip')) throw new Error('PPTX object has no picture fill to update');
    picture = cloneOoxmlNode(previous);
  } else {
    const bytes = imageBytes(fill);
    if (!pptxNaturalPictureSize(bytes, fill.mimeType)) throw new TypeError('PPTX fill picture cannot be decoded');
    const extension = IMAGE_FORMATS[fill.mimeType];
    const part = allocatePart(context.entries, path.posix.join(path.posix.dirname(context.inspection.parts.presentation), 'media'), 'image', '.' + extension);
    context.entries.set(part, bytes);
    updateOoxmlContentTypes(context.entries, { defaults: { [extension]: fill.mimeType } });
    const id = allocateRelationshipId(context.slide.relationships);
    const type = profile.documentRelationships + '/image';
    relationships.push({ id, type, target: relativeTarget(context.slide.partPath, part), targetMode: 'Internal' });
    const blip = drawing('blip');
    setOoxmlAttribute(blip, ooxmlName('r', 'embed', profile.relationshipAttributes), id);
    picture = drawing('blipFill', {}, [blip, drawing('srcRect')]);
  }
  for (const mode of ['tile', 'stretch']) {
    const old = firstChild(picture, mode);
    if (old) removeNode(picture, old);
  }
  if (fill.mode === 'stretch') picture.children.push(drawing('stretch', {}, [drawing('fillRect')]));
  else {
    const scale = (value, axis) => {
      const scale = value === undefined ? 100 : positiveFinite(value, 'picture tile scale ' + axis);
      if (scale > 1000 || scale < 1) throw new RangeError('PPTX picture tile scales must be between 1 and 1000 percent');
      return Math.round(scale * 1000);
    };
    const alignment = fill.tile?.alignment ?? 'tl';
    if (!['tl', 't', 'tr', 'l', 'ctr', 'r', 'bl', 'b', 'br'].includes(alignment)) throw new TypeError('Invalid PPTX tile alignment');
    const flip = fill.tile?.flip ?? 'none';
    if (!['none', 'x', 'y', 'xy'].includes(flip)) throw new TypeError('Invalid PPTX tile flip mode');
    picture.children.push(drawing('tile', {
      sx: scale(fill.tile?.scaleX, 'x'), sy: scale(fill.tile?.scaleY, 'y'),
      tx: textCoordinate32(finite(fill.tile?.offsetX ?? 0, 'picture tile offset') / 12_700, 'picture tile x'),
      ty: textCoordinate32(finite(fill.tile?.offsetY ?? 0, 'picture tile offset') / 12_700, 'picture tile y'),
      algn: alignment, flip,
    }));
  }
  return picture;
}

export function applyPptxSlideTransitionEdit(entries, command) {
  const context = slideEditContext(entries, command.slideId);
  const profile = context.inspection.profile;
  const existingTransitions = pptxSlideTransitionNodes(context.slideRoot, profile.presentationml);
  const previousSoundIds = new Set(existingTransitions.map(({ node }) =>
    relationshipAttributeValue(firstDescendant(firstChild(node, 'sndAc'), 'snd'), 'embed')));
  if (command.transition === null) {
    for (const { parent, node } of existingTransitions) removeNode(parent, node);
    writeArchiveText(entries, context.slide.partPath, serializeOoxmlXml(context.slideDocument));
    for (const id of previousSoundIds) removeUnusedPptxResourceRelationship(context, id);
    return;
  }
  const transition = command.transition;
  if (!transition || typeof transition !== 'object' || Array.isArray(transition)) throw new TypeError('PPTX transition must be an object or null');
  const compatibleRoot = existingTransitions.length
    ? root(processMarkupCompatibility(context.slideDocument, SUPPORTED_PPTX_NAMESPACES)) : undefined;
  const active = firstChildInNamespace(compatibleRoot, 'transition', profile.presentationml);
  const activeEffect = pptxTransitionEffect(active);
  const activeSound = firstChildInNamespace(active, 'sndAc', profile.presentationml);
  const activeStart = firstChild(activeSound, 'stSnd');
  const activeLoop = ['1', 'true'].includes(attribute(activeStart, 'loop'));
  const sameSound = relationshipAttributeValue(firstChild(activeStart, 'snd'), 'embed') === transition.sound?.relationshipId
    && Boolean(transition.stopSound) === Boolean(firstChild(activeSound, 'endSnd'))
    && Boolean(transition.sound?.loop) === activeLoop;
  const retainsEffect = Boolean(active && (activeEffect?.name.localName ?? 'none') === transition.type);
  const preservesExtension = retainsEffect && activeEffect && activeEffect.name.namespaceUri !== profile.presentationml;
  const type = preservesExtension ? transition.type : validatePptxTransitionEffect(transition);
  const speed = transition.speed ?? 'fast';
  if (!['slow', 'med', 'fast'].includes(speed)) throw new TypeError(`PPTX transition speed is invalid: ${speed}`);
  const attributes = [{ name: ooxmlName('', 'spd', ''), value: speed }];
  if (transition.advanceOnClick !== undefined) attributes.push({ name: ooxmlName('', 'advClick', ''), value: requiredBoolean(transition.advanceOnClick, 'transition.advanceOnClick') ? '1' : '0' });
  if (transition.advanceAfterMs !== undefined) attributes.push({ name: ooxmlName('', 'advTm', ''), value: String(nonnegativeInteger(transition.advanceAfterMs, 'transition.advanceAfterMs')) });
  const duration = transition.durationMs === undefined ? undefined : String(nonnegativeInteger(transition.durationMs, 'transition.durationMs'));
  const effectAttributes = [];
  if (transition.direction !== undefined) effectAttributes.push({ name: ooxmlName('', 'dir', ''), value: xmlToken(transition.direction, 'transition.direction') });
  if (transition.orientation !== undefined) effectAttributes.push({ name: ooxmlName('', 'orient', ''), value: xmlToken(transition.orientation, 'transition.orientation') });
  if (transition.throughBlack !== undefined) effectAttributes.push({ name: ooxmlName('', 'thruBlk', ''), value: requiredBoolean(transition.throughBlack, 'transition.throughBlack') ? '1' : '0' });
  if (transition.spokes !== undefined) effectAttributes.push({ name: ooxmlName('', 'spokes', ''), value: String(transition.spokes) });
  const sound = pptxTransitionSoundAction(context, transition);
  const effect = type === 'none' || preservesExtension ? undefined : ooxmlElement(ooxmlName('p', type, profile.presentationml), effectAttributes);
  if (existingTransitions.length) {
    for (const { node, fallback } of existingTransitions) {
      node.attributes = node.attributes.filter(({ name }) =>
        !(name.namespaceUri === '' && ['spd', 'advClick', 'advTm'].includes(name.localName))
          && !(name.namespaceUri === OOXML_NAMESPACE.powerpoint2010 && name.localName === 'dur'));
      node.attributes.push(...attributes);
      if (!fallback && duration !== undefined) writePptxTransitionDuration(node, duration);
      const before = pptxTransitionEffect(node);
      if (!retainsEffect) {
        if (before) removeNode(node, before);
        if (effect) node.children.unshift(cloneOoxmlNode(effect));
      } else if (!preservesExtension && before?.name.localName === type) {
        for (const property of ['dir', 'orient', 'thruBlk', 'spokes']) {
          const attribute = effectAttributes.find(({ name }) => name.localName === property);
          setOoxmlAttribute(before, ooxmlName('', property, ''), attribute?.value);
        }
      }
      if (!sameSound) {
        const existingSound = firstChildInNamespace(node, 'sndAc', profile.presentationml);
        if (existingSound) removeNode(node, existingSound);
        if (sound.length) insertBeforeNamedChildren(node, cloneOoxmlNode(sound[0]), ['extLst']);
      }
    }
  } else {
    const node = ooxmlElement(ooxmlName('p', 'transition', profile.presentationml), attributes, [
      ...(effect ? [effect] : []), ...sound,
    ]);
    if (duration !== undefined) writePptxTransitionDuration(node, duration);
    insertBeforeNamedChildren(context.slideRoot, node, ['timing', 'extLst']);
  }
  writeArchiveText(entries, context.slide.partPath, serializeOoxmlXml(context.slideDocument));
  for (const id of previousSoundIds) removeUnusedPptxResourceRelationship(context, id);
}

function pptxSlideTransitionNodes(parent, namespace, fallback = false) {
  const output = [];
  for (const child of elementChildren(parent)) {
    if (child.name.namespaceUri === namespace && child.name.localName === 'transition') {
      output.push({ node: child, parent, fallback });
    } else if (child.name.namespaceUri === OOXML_NAMESPACE.markupCompatibility && child.name.localName === 'AlternateContent') {
      for (const branch of elementChildren(child)) {
        if (branch.name.namespaceUri !== OOXML_NAMESPACE.markupCompatibility || !['Choice', 'Fallback'].includes(branch.name.localName)) continue;
        output.push(...pptxSlideTransitionNodes(branch, namespace, fallback || branch.name.localName === 'Fallback'));
      }
    }
  }
  return output;
}

function pptxTransitionEffect(node) {
  return elementChildren(node).find(({ name }) => !['sndAc', 'extLst'].includes(name.localName));
}

function writePptxTransitionDuration(node, duration) {
  const namespace = OOXML_NAMESPACE.powerpoint2010;
  const declarations = node.attributes.filter(({ name }) => name.namespaceUri === OOXML_NAMESPACE.xmlns);
  const existing = declarations.find(({ name, value }) => name.prefix === 'xmlns' && value === namespace);
  let prefix = existing?.name.localName ?? 'p14dur';
  while (!existing && declarations.some(({ name }) => name.localName === prefix)) prefix += 'x';
  setOoxmlAttribute(node, ooxmlName('xmlns', prefix, OOXML_NAMESPACE.xmlns), namespace);
  const compatibility = OOXML_NAMESPACE.markupCompatibility;
  setOoxmlAttribute(node, ooxmlName('xmlns', 'mc', OOXML_NAMESPACE.xmlns), compatibility);
  const existingIgnorable = node.attributes.find(({ name }) => name.namespaceUri === compatibility && name.localName === 'Ignorable');
  const prefixes = new Set(existingIgnorable?.value.split(/\s+/u).filter(Boolean));
  prefixes.add(prefix);
  setOoxmlAttribute(node, existingIgnorable?.name ?? ooxmlName('mc', 'Ignorable', compatibility), [...prefixes].join(' '));
  setOoxmlAttribute(node, ooxmlName(prefix, 'dur', namespace), duration);
}

export function applyPptxApplySlideTransitionEdit(entries, command) {
  const inspection = inspectPptxPackage(entries);
  const sourceSlideId = validatedId(command.sourceSlideId, 'sourceSlideId');
  const sourceSlide = requiredSlide(inspection, sourceSlideId);
  if (!Array.isArray(command.targetSlideIds) || command.targetSlideIds.length === 0) {
    throw new TypeError('PPTX transition targetSlideIds must be a non-empty array');
  }
  const targetSlideIds = command.targetSlideIds.map((slideId, index) =>
    validatedId(slideId, `targetSlideIds[${index}]`));
  if (new Set(targetSlideIds).size !== targetSlideIds.length) {
    throw new TypeError('PPTX transition targetSlideIds must be unique');
  }
  if (targetSlideIds.includes(sourceSlideId)) {
    throw new TypeError('PPTX transition target slides must not include the source slide');
  }
  for (const targetSlideId of targetSlideIds) requiredSlide(inspection, targetSlideId);

  const sourceDocument = parseOoxmlXml(readArchiveText(entries, sourceSlide.partPath), sourceSlide.partPath);
  const sourceRoot = root(sourceDocument);
  const sourceTransition = firstChild(sourceRoot, 'transition');
  const sourceSound = firstDescendant(firstChild(sourceTransition, 'sndAc'), 'snd');
  const sourceSoundRelationshipId = relationshipAttributeValue(sourceSound, 'embed');
  const sourceSoundRelationship = sourceSoundRelationshipId
    ? sourceSlide.relationships.find(({ id }) => id === sourceSoundRelationshipId)
    : undefined;
  if (sourceSoundRelationshipId && (!sourceSoundRelationship
    || sourceSoundRelationship.targetMode !== 'Internal'
    || sourceSoundRelationship.type !== `${inspection.profile.documentRelationships}/audio`)) {
    throw new Error(`PPTX source transition sound relationship is missing or invalid: ${sourceSoundRelationshipId}`);
  }

  for (const targetSlideId of targetSlideIds) {
    const context = slideEditContext(entries, targetSlideId);
    const existing = firstChild(context.slideRoot, 'transition');
    const previousRelationshipId = relationshipAttributeValue(
      firstDescendant(firstChild(existing, 'sndAc'), 'snd'),
      'embed',
    );
    if (!sourceTransition) {
      if (existing) removeNode(context.slideRoot, existing);
      writeArchiveText(entries, context.slide.partPath, serializeOoxmlXml(context.slideDocument));
      removeUnusedPptxResourceRelationship(context, previousRelationshipId);
      continue;
    }

    const replacement = cloneOoxmlNode(sourceTransition);
    copyPptxNamespaceDeclarations(sourceRoot, context.slideRoot);
    if (sourceSoundRelationship) {
      let targetRelationship = context.slide.relationships.find(({ type, targetMode, resolvedTarget }) =>
        type === sourceSoundRelationship.type
          && targetMode === 'Internal'
          && resolvedTarget === sourceSoundRelationship.resolvedTarget);
      if (!targetRelationship) {
        targetRelationship = {
          id: allocateRelationshipId(context.slide.relationships),
          type: sourceSoundRelationship.type,
          target: relativeTarget(context.slide.partPath, sourceSoundRelationship.resolvedTarget),
          targetMode: 'Internal',
        };
        updateOoxmlRelationships(entries, context.slide.partPath, { upsert: [targetRelationship] });
      }
      const targetSound = firstDescendant(firstChild(replacement, 'sndAc'), 'snd');
      if (!targetSound) throw new Error('PPTX source transition sound element is missing');
      setOoxmlAttribute(
        targetSound,
        ooxmlName('r', 'embed', context.inspection.profile.relationshipAttributes),
        targetRelationship.id,
      );
    }
    if (existing) context.slideRoot.children.splice(context.slideRoot.children.indexOf(existing), 1, replacement);
    else insertBeforeNamedChildren(context.slideRoot, replacement, ['timing', 'extLst']);
    writeArchiveText(entries, context.slide.partPath, serializeOoxmlXml(context.slideDocument));
    removeUnusedPptxResourceRelationship(context, previousRelationshipId);
  }
}

function copyPptxNamespaceDeclarations(sourceRoot, targetRoot) {
  for (const attribute of sourceRoot.attributes ?? []) {
    if (attribute.name.namespaceUri !== OOXML_NAMESPACE.xmlns) continue;
    setOoxmlAttribute(targetRoot, { ...attribute.name }, attribute.value);
  }
}

export function applyPptxTransitionSoundEdit(entries, command) {
  const context = slideEditContext(entries, command.slideId);
  const profile = context.inspection.profile;
  const transitions = pptxSlideTransitionNodes(context.slideRoot, profile.presentationml);
  const action = command.action;
  if (action !== null && (!action || typeof action !== 'object' || Array.isArray(action))) {
    throw new TypeError('PPTX transition sound action must be an object or null');
  }
  const oldSounds = transitions.map(({ node }) => firstChildInNamespace(node, 'sndAc', profile.presentationml));
  if (action === null && !oldSounds.some(Boolean)) return;
  let replacement;
  if (action?.kind === 'start') {
    if (action.mimeType !== 'audio/wav') throw new TypeError('PPTX transition sounds must be WAV files');
    const name = nonemptyString(action.name, 'transition sound name');
    const bytes = audioBytes(action);
    const loop = action.loop === undefined ? false : requiredBoolean(action.loop, 'transition sound loop');
    const directory = path.posix.join(path.posix.dirname(context.inspection.parts.presentation), 'media');
    const part = allocatePart(entries, directory, 'audio', '.wav');
    const id = allocateRelationshipId(context.slide.relationships);
    entries.set(part, bytes);
    updateOoxmlContentTypes(entries, { defaults: { wav: action.mimeType } });
    updateOoxmlRelationships(entries, context.slide.partPath, { upsert: [{
      id, type: `${profile.documentRelationships}/audio`, target: relativeTarget(context.slide.partPath, part), targetMode: 'Internal',
    }] });
    replacement = pptxStartTransitionSoundElement(profile, id, loop, name);
  } else if (action?.kind === 'stop') {
    replacement = pptxStopTransitionSoundElement(profile);
  } else if (action !== null) {
    throw new TypeError(`Unsupported PPTX transition sound action: ${action.kind}`);
  }
  if (transitions.length === 0) {
    const node = ooxmlElement(ooxmlName('p', 'transition', profile.presentationml));
    insertBeforeNamedChildren(context.slideRoot, node, ['timing', 'extLst']);
    transitions.push({ node });
  }
  for (const [index, { node }] of transitions.entries()) {
    const existing = oldSounds[index];
    if (existing) removeNode(node, existing);
    if (replacement) insertBeforeNamedChildren(node, cloneOoxmlNode(replacement), ['extLst']);
  }
  writeArchiveText(entries, context.slide.partPath, serializeOoxmlXml(context.slideDocument));
  const previousIds = new Set(oldSounds.map(sound => relationshipAttributeValue(firstDescendant(sound, 'snd'), 'embed')));
  for (const id of previousIds) removeUnusedPptxResourceRelationship(context, id);
}

function pptxTransitionSoundAction(context, transition) {
  if (transition.sound !== undefined && transition.stopSound === true) {
    throw new TypeError('PPTX transition cannot start and stop a sound in the same action');
  }
  const profile = context.inspection.profile;
  if (transition.sound !== undefined) {
    if (!transition.sound || typeof transition.sound !== 'object' || Array.isArray(transition.sound)) {
      throw new TypeError('PPTX transition sound must be an object');
    }
    const relationshipId = nonemptyString(transition.sound.relationshipId, 'transition.sound.relationshipId');
    const relationship = context.slide.relationships.find(({ id }) => id === relationshipId);
    if (!relationship || relationship.targetMode !== 'Internal'
      || relationship.type !== `${profile.documentRelationships}/audio`) {
      throw new TypeError(`PPTX transition sound relationship is missing or is not embedded audio: ${relationshipId}`);
    }
    const loop = transition.sound.loop === undefined
      ? false
      : requiredBoolean(transition.sound.loop, 'transition.sound.loop');
    return [pptxStartTransitionSoundElement(profile, relationshipId, loop, transition.sound.name)];
  }
  if (transition.stopSound === true) {
    return [pptxStopTransitionSoundElement(profile)];
  }
  if (transition.stopSound !== undefined) {
    requiredBoolean(transition.stopSound, 'transition.stopSound');
  }
  return [];
}

function pptxStartTransitionSoundElement(profile, relationshipId, loop, name) {
  return ooxmlElement(ooxmlName('p', 'sndAc', profile.presentationml), [], [
    ooxmlElement(ooxmlName('p', 'stSnd', profile.presentationml), [
      { name: ooxmlName('', 'loop', ''), value: loop ? '1' : '0' },
    ], [
      ooxmlElement(ooxmlName('p', 'snd', profile.presentationml), [
        { name: ooxmlName('xmlns', 'r', OOXML_NAMESPACE.xmlns), value: profile.relationshipAttributes },
        { name: ooxmlName('r', 'embed', profile.relationshipAttributes), value: relationshipId },
        ...(name ? [{ name: ooxmlName('', 'name', ''), value: name }] : []),
      ]),
    ]),
  ]);
}

function pptxStopTransitionSoundElement(profile) {
  return ooxmlElement(ooxmlName('p', 'sndAc', profile.presentationml), [], [
    ooxmlElement(ooxmlName('p', 'endSnd', profile.presentationml)),
  ]);
}
