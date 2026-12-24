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
import { itemAt, isList } from '@mokrew/contracts/field-values';
import type { SlideEditContext, boundSlideContext } from '../presentation/editorXmlSupport.js';
import type { EditParagraph, PresentationDrawing, PresentationEdit, PresentationNamespaces } from '../presentationTypes.js';
import type {
  OoxmlPackageModel, OoxmlQualifiedName, OoxmlRelationshipMutation, OoxmlXmlDocument, OoxmlXmlElement,
} from '@mokrew/document/opc/ooxml/index';
import * as path from 'node:path';
import { pptxNotesBody } from './notesBody.js';
import { localPptxFileAction } from '../ast/drawingAction.js';
import { pairedModelDrawing, synchronizeModelFrame } from './editorXmlSupport.js';
import { isStraightDrawingLinePreset } from '@mokrew/document/drawing/drawing-line';
import { readArchiveText, writeArchiveText } from '@mokrew/document/opc/opc/package';
import { OOXML_NAMESPACE, SUPPORTED_PPTX_NAMESPACES } from '@mokrew/document/opc/ooxml/namespaces';
import { processMarkupCompatibility } from '@mokrew/document/opc/ooxml/mce';
import { updateOoxmlContentTypes } from '@mokrew/document/opc/ooxml/contentTypes';
import '@mokrew/document/opc/ooxml/packageModel';
import { updateOoxmlRelationships } from '@mokrew/document/opc/ooxml/relationships';
import {
  cloneOoxmlNode,
  ooxmlElement,
  ooxmlName,
  parseOoxmlXml,
  serializeOoxmlXml,
  setOoxmlAttribute,
} from '@mokrew/document/opc/ooxml/xmlAst';
import { inspectPptxPackage } from './package.js';
import './shapeGrouping.js';
import './tableCreation.js';
import './chartCreation.js';
import './shapeArrangement.js';
import { validatePptxTransitionEffect } from './transitionValidation.js';
import { writePptxDecorativeObject } from './decorativeObjects.js';
import { NOTES_CONTENT_TYPE, IMAGE_FORMATS, PPTX_RELATIVE_SHAPE_ACTIONS } from './editorConstants.js';
import {
  slideEditContext, requiredSlide, requiredShape, setShapeLocks, directShapeIdentity,
  assertShapeUnlocked, assertShapeTransformUnlocked, allShapeNodes, shapeIdentity, ensureTextBody,
  createTextBody, replaceTextBodyParagraphs, ensureTransform, transformElement, ensureShapeProperties,
  setLine, removeFillChildren, replaceString, distributeText, validateParagraphs, validateBounds,
  allocateShapeId, allocateRelationshipId, allocatePart, relativeTarget, deletePart,
  insertBeforeNamedChildren, ensureChild, findParent, removeNode, root, elementChildren,
  firstChildInNamespace, firstChild, descendants, firstDescendant, attribute, elementText, validatedId,
  nonemptyString, string, nonnegativeInteger, finite, requiredBoolean, xmlToken,
} from './editorXmlSupport.js';
import {
  duplicateSlide, moveSlide, deleteSlide, relationshipAttributeValue, imageBytes, audioBytes, addSlide,
  setSlideHidden, setSlideLayout,
} from './editorSlideLifecycle.js';
import { removeUnusedPptxResourceRelationship } from './editorShapesMedia.js';
import { referencedPptxRelationshipIds } from './editorXmlSupport.js';
import { replaceTextBodyCharacters } from './editorXmlSupport.js';
import { setPaintElement, setShapePaint } from './editorXmlSupport.js';
import { normalizeSlideBackground } from './slideBackground.js';

type ShapeTextOptions = Readonly<{ validateLocks?: boolean }>;
type PictureBulletSource = { relationshipId?: string; mimeType?: string; dataBase64?: string };
type PictureRelationship = { id: string; type: string; target: string; targetMode: 'Internal' };
type PreparedPictureBullet = { kind: 'picture'; relationshipId: string };
type PictureBulletPlan = {
  imageRelationshipType: string;
  importedPictures: Map<string, PreparedPictureBullet>;
  relationships: (OoxmlRelationshipMutation & { resolvedTarget?: string })[];
  upsert: OoxmlRelationshipMutation[];
};
type SlideTransitionNode = { node: OoxmlXmlElement; parent: OoxmlXmlElement | undefined; fallback?: boolean };
type DrawingBounds = NonNullable<PresentationDrawing['bounds']>;

export function applyPptxShapeTextEdit(entries: Map<string, Uint8Array>, command: PresentationEdit, options: ShapeTextOptions = {}) {
  const context = slideEditContext(entries, command.slideId);
  const shape = requiredShape(context.slideRoot, command.shapeId);
  if (options.validateLocks !== false) assertShapeUnlocked(shape, 'noTextEdit', 'text editing');
  const textBody = ensureTextBody(shape, context.inspection.profile);
  const previousRelationshipIds = referencedPptxRelationshipIds(textBody);
  const relationshipPlan = preparePptxTextRelationships(context, validateParagraphs(command.paragraphs));
  replaceTextBodyParagraphs(textBody, relationshipPlan.paragraphs, context.inspection.profile);
  writeArchiveText(entries, context.slide.partPath, serializeOoxmlXml(context.slideDocument));
  reconcilePptxTextRelationships(context, previousRelationshipIds as Set<string>, relationshipPlan.upsert);
}

export function applyPptxShapeTextCharacters(entries: Map<string, Uint8Array>, command: PresentationEdit,
  bound: ReturnType<typeof boundSlideContext>) {
  const context = bound ?? slideEditContext(entries, command.slideId);
  const shape = requiredShape(context.slideRoot, command.shapeId);
  const body = firstChild(shape, 'txBody');
  if (!body) throw new Error('PPTX shape has no text body: ' + command.shapeId);
  replaceTextBodyCharacters(body, command.paragraphs);
  writeArchiveText(entries, context.slide.partPath, serializeOoxmlXml(context.slideDocument));
}

export function applyPptxShapeActionEdit(entries: Map<string, Uint8Array>, command: PresentationEdit) {
  const context = slideEditContext(entries, command.slideId);
  const shape = requiredShape(context.slideRoot, command.shapeId);
  const identity = directShapeIdentity(shape);
  if (!identity) throw new Error(`PPTX shape has no non-visual identity: ${command.shapeId}`);
  const event = command.event === 'hover' ? 'hlinkHover' : 'hlinkClick';
  const profile = context.inspection.profile;
  const previous = firstChildInNamespace(identity, event, profile.drawingml);
  const previousRelationshipIds = previous ? referencedPptxRelationshipIds(previous) : new Set<string>();
  const upsert: OoxmlRelationshipMutation[] = [];
  if (command.action === null) {
    if (previous) removeNode(identity, previous);
  } else {
    const action = command.action;
    if (!action || typeof action !== 'object' || isList(action)) throw new TypeError('PPTX shape action must be an object or null');
    let relationshipId: string | undefined;
    let actionSetting: string | undefined;
    const file = action.kind === 'native' && action.actionSetting?.kind === 'file';
    if (action.kind === 'external' || file) {
      const target = file ? localPptxFileAction(action.relationshipTarget) : nonemptyString(action.target, 'shape action target');
      if (file) actionSetting = 'ppaction://hlinkfile';
      else validateSafePptxHyperlinkTarget(target);
      const relationshipType = `${context.inspection.profile.documentRelationships}/hyperlink`;
      let relationship: OoxmlRelationshipMutation | undefined = context.slide.relationships.find((candidate) => candidate.type === relationshipType
        && candidate.targetMode === 'External' && candidate.target === target);
      if (!relationship) {
        relationship = { id: allocateRelationshipId(context.slide.relationships), type: relationshipType, target, targetMode: 'External' };
        upsert.push(relationship);
      }
      relationshipId = relationship.id;
    }
    else if (action.kind === 'slide') {
      const targetSlide = requiredSlide(context.inspection, action.targetSlideId);
      const relationshipType = `${context.inspection.profile.documentRelationships}/slide`;
      let relationship: OoxmlRelationshipMutation | undefined = context.slide.relationships.find((candidate) => candidate.type === relationshipType
        && candidate.targetMode === 'Internal' && candidate.resolvedTarget === targetSlide.partPath);
      if (!relationship) {
        relationship = {
          id: allocateRelationshipId(context.slide.relationships), type: relationshipType,
          target: relativeTarget(context.slide.partPath, targetSlide.partPath), targetMode: 'Internal',
        };
        upsert.push(relationship);
      }
      relationshipId = relationship.id;
      actionSetting = 'ppaction://hlinksldjump';
    }
    else if (action.kind === 'relative') {
      const jump = PPTX_RELATIVE_SHAPE_ACTIONS[action.jump as keyof typeof PPTX_RELATIVE_SHAPE_ACTIONS];
      if (!jump) throw new TypeError(`Unsupported PPTX relative shape action: ${action.jump}`);
      actionSetting = `ppaction://hlinkshowjump?jump=${jump}`;
    }
    else if (action.kind === 'native' && action.actionSetting?.kind === 'media' && event === 'hlinkClick') {
      actionSetting = 'ppaction://media';
    }
    else throw new TypeError(`Unsupported PPTX shape action kind: ${action.kind}`);
    let tooltip: string | undefined;
    if (action.tooltip !== undefined) {
      tooltip = string(action.tooltip, 'shape action tooltip');
      if (tooltip.length > 255) throw new RangeError('PPTX shape action tooltip cannot exceed 255 characters');
    }
    const link = previous ?? ooxmlElement(ooxmlName('a', event, profile.drawingml), [
      { name: ooxmlName('xmlns', 'a', OOXML_NAMESPACE.xmlns), value: profile.drawingml },
    ]);
    const idName = ooxmlName('r', 'id', profile.relationshipAttributes);
    if (relationshipId !== undefined && !link.attributes.some(({ name }) => name.localName === 'id' && name.namespaceUri === profile.relationshipAttributes)) {
      setOoxmlAttribute(link, ooxmlName('xmlns', 'r', OOXML_NAMESPACE.xmlns), profile.relationshipAttributes);
    }
    setOoxmlAttribute(link, idName, relationshipId);
    setOoxmlAttribute(link, ooxmlName('', 'action', ''), actionSetting);
    setOoxmlAttribute(link, ooxmlName('', 'tooltip', ''), tooltip);
    const sound = firstChildInNamespace(link, 'snd', profile.drawingml);
    if (sound && !action.sound) removeNode(link, sound);
    const soundSource = action.sound;
    if (soundSource?.resourceId && (!sound || !soundSource.relationshipId || !referencedPptxRelationshipIds(sound).has(soundSource.relationshipId))) {
      const cue = context.slide.relationships.find((item) => item.type === profile.documentRelationships + '/audio'
        && item.id === soundSource.relationshipId && item.targetMode === 'Internal' && item.resolvedTarget === soundSource.resourceId);
      if (!cue) throw new TypeError('Missing PPTX action sound');
      const node = sound ?? ooxmlElement(ooxmlName('a','snd',profile.drawingml));
      setOoxmlAttribute(node,ooxmlName('xmlns','a',OOXML_NAMESPACE.xmlns),profile.drawingml);
      setOoxmlAttribute(node,ooxmlName('xmlns','r',OOXML_NAMESPACE.xmlns),profile.relationshipAttributes);
      setOoxmlAttribute(node,ooxmlName('r','embed',profile.relationshipAttributes),cue.id);
      setOoxmlAttribute(node,ooxmlName('','name',''),soundSource.name);
      setOoxmlAttribute(node,ooxmlName('','builtIn',''),soundSource.builtIn ? '1' : undefined);
      if (!sound) insertBeforeNamedChildren(link,node,['extLst']);
    }
    if (!previous) insertBeforeNamedChildren(identity, link, event === 'hlinkClick' ? ['hlinkHover', 'extLst'] : ['extLst']);
  }
  writeArchiveText(entries, context.slide.partPath, serializeOoxmlXml(context.slideDocument));
  reconcilePptxTextRelationships(context, previousRelationshipIds as Set<string>, upsert, ['slide']);
}

export function preparePptxTextRelationships(context: SlideEditContext, paragraphs: readonly EditParagraph[]) {
  const hyperlinkRelationshipType = `${context.inspection.profile.documentRelationships}/hyperlink`;
  const imageRelationshipType = `${context.inspection.profile.documentRelationships}/image`;
  const relationships: (OoxmlRelationshipMutation & { resolvedTarget?: string })[] = [...context.slide.relationships];
  const upsert: OoxmlRelationshipMutation[] = [];
  const importedPictures = new Map<string, PreparedPictureBullet>();
  const preparedParagraphs = paragraphs.map((paragraph) => ({
    ...paragraph,
    ...(paragraph.bullet?.kind === 'picture' ? {
      bullet: preparePptxPictureBullet(context, paragraph.bullet, {
        imageRelationshipType, importedPictures, relationships, upsert,
      }),
    } : {}),
    runs: paragraph.runs.map((source: EditParagraph['runs'][number]) => {
      let run = source;
      if (source.textPaint?.kind === 'image') {
        const { relationshipId } = preparePptxPictureBullet(context, source.textPaint, { imageRelationshipType, importedPictures, relationships, upsert });
        const { mimeType, dataBase64, ...retainedPaint } = source.textPaint;
        run = { ...source, textPaint: { ...retainedPaint, relationshipId } };
      }
      if (run.hyperlink === undefined || run.hyperlink === null) return run;
      if (!run.hyperlink || typeof run.hyperlink !== 'object' || isList(run.hyperlink)
        || !['external', 'internal'].includes(run.hyperlink.kind)) {
        throw new TypeError('PPTX text hyperlink must be an external or internal hyperlink object');
      }
      const target = nonemptyString(run.hyperlink.target, 'hyperlink target');
      let relationship: (OoxmlRelationshipMutation & { resolvedTarget?: string }) | undefined;
      if (run.hyperlink.relationshipId !== undefined) {
        const relationshipId = nonemptyString(run.hyperlink.relationshipId, 'hyperlink relationshipId');
        relationship = relationships.find(({ id }) => id === relationshipId);
        const matches = run.hyperlink.kind === 'external'
          ? relationship?.type === hyperlinkRelationshipType && relationship.targetMode === 'External' && relationship.target === target
          : relationship?.type === `${context.inspection.profile.documentRelationships}/slide`
            && relationship.targetMode === 'Internal' && relationship.resolvedTarget === target;
        if (!relationship || !matches) {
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

function isImageType(value: string): value is keyof typeof IMAGE_FORMATS {
  return Object.hasOwn(IMAGE_FORMATS, value);
}

function preparePptxPictureBullet(context: SlideEditContext, bullet: PictureBulletSource, plan: PictureBulletPlan): PreparedPictureBullet {
  const hasRelationship = bullet.relationshipId !== undefined;
  const hasImageData = bullet.mimeType !== undefined || bullet.dataBase64 !== undefined;
  if (hasRelationship && hasImageData) {
    throw new TypeError('PPTX picture bullet must use either relationshipId or image data, not both');
  }
  if (hasRelationship) {
    const relationshipId = nonemptyString(bullet.relationshipId, 'picture bullet relationshipId');
    const relationship = plan.relationships.find(({ id }: { id: string }) => id === relationshipId);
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
  if (!mimeType || !isImageType(mimeType)) throw new TypeError(`PPTX image MIME type is unsupported: ${mimeType}`);
  const extension = IMAGE_FORMATS[mimeType];
  const mediaDirectory = path.posix.join(path.posix.dirname(context.inspection.parts.presentation), 'media');
  const mediaPart = allocatePart(context.entries, mediaDirectory, 'image', `.${extension}`);
  context.entries.set(mediaPart, bytes);
  updateOoxmlContentTypes(context.entries, { defaults: { [extension]: mimeType } });
  const relationship: OoxmlRelationshipMutation & { resolvedTarget: string } = {
    id: allocateRelationshipId(plan.relationships),
    type: plan.imageRelationshipType,
    target: relativeTarget(context.slide.partPath, mediaPart),
    targetMode: 'Internal',
    resolvedTarget: mediaPart,
  };
  plan.relationships.push(relationship);
  plan.upsert.push(relationship);
  const prepared: PreparedPictureBullet = { kind: 'picture', relationshipId: relationship.id };
  plan.importedPictures.set(cacheKey, prepared);
  return prepared;
}

export function reconcilePptxTextRelationships(context: SlideEditContext, previousRelationshipIds: Set<string>,
  newRelationships: readonly (OoxmlRelationshipMutation & { resolvedTarget?: string })[], additionalTypes: readonly string[] = []) {
  const managedRelationshipTypes = new Set([
    `${context.inspection.profile.documentRelationships}/hyperlink`,
    `${context.inspection.profile.documentRelationships}/image`,
    ...additionalTypes.map(name => `${context.inspection.profile.documentRelationships}/${name}`),
  ]);
  const referencedIds = referencedPptxRelationshipIds(context.slideRoot);
  const removeIds = context.slide.relationships
    .filter(({ id, type }) => previousRelationshipIds.has(id) && managedRelationshipTypes.has(type) && !referencedIds.has(id))
    .map(({ id }: { id: string }) => id);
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
    .filter((partPath: string) => !pptxPartReferencedAfterRelationshipRemoval(
      context.inspection.packageModel, partPath, context.slide.partPath, new Set(removeIds),
    ));
  for (const partPath of new Set(removedImageParts)) deletePart(context.entries, partPath as string);
  if (removedImageParts.length > 0) {
    updateOoxmlContentTypes(context.entries, {
      overrides: Object.fromEntries(removedImageParts.map((partPath: string) => [partPath, null])),
      cleanupOrphans: true,
      cleanupUnusedDefaults: true,
    });
  }
}

function pptxPartReferencedAfterRelationshipRemoval(packageModel: OoxmlPackageModel, targetPart: string, ownerPart: string, removeIds: Set<string>) {
  return packageModel.relationshipSets.some(({ sourcePart, relationships }) => relationships.some((relationship) =>
    relationship.targetMode === 'Internal'
    && relationship.resolvedTarget === targetPart
    && !(sourcePart === ownerPart && removeIds.has(relationship.id))));
}

export function validateSafePptxHyperlinkTarget(target: string) {
  if (target.length > 2_048 || /[\u0000-\u001F\u007F]/u.test(target)) throw new TypeError('PPTX hyperlink target is invalid');
  let parsed: URL;
  try { parsed = new URL(target); } catch { throw new TypeError('PPTX hyperlink target must be an absolute HTTP, HTTPS, or mailto URI'); }
  if (!['http:', 'https:', 'mailto:'].includes(parsed.protocol)) throw new TypeError('PPTX hyperlink target scheme is not safe');
  if (['http:', 'https:'].includes(parsed.protocol) && !parsed.hostname) throw new TypeError('PPTX hyperlink HTTP target must include a host');
}

export function applyPptxShapeTransformEdit(entries: Map<string, Uint8Array>, command: PresentationEdit, options: ShapeTextOptions = {}) {
  const context = slideEditContext(entries, command.slideId);
  const shape = requiredShape(context.slideRoot, command.shapeId);
  const preset = attribute(firstChild(firstChild(shape, 'spPr'), 'prstGeom'), 'prst');
  const bounds = validateBounds(command.bounds, shape.name.localName === 'cxnSp' || isStraightDrawingLinePreset(preset));
  if (options.validateLocks !== false) assertShapeTransformUnlocked(shape, bounds, command.rotation);
  const transform = ensureTransform(shape, context.inspection.profile);
  writeTransform(transform, bounds, command, context.inspection.profile);
  const pair = shape.name.localName === 'pic' && pairedModelDrawing(context.slideRoot, shape);
  if (pair) synchronizeModelFrame(pair, transform);
  if (shape.name.localName === 'contentPart') {
    const fallback = contentFallback(context.slideRoot, shape);
    if (fallback) writeTransform(ensureTransform(fallback, context.inspection.profile), bounds, command, context.inspection.profile);
  }
  writeArchiveText(entries, context.slide.partPath, serializeOoxmlXml(context.slideDocument));
}

// Keep the static preview paired with its own p14:contentPart. A lone
// Fallback drawing can have a different numeric ID from its Choice.
function contentFallback(root: OoxmlXmlElement | undefined, shape: OoxmlXmlElement) {
  const mc = OOXML_NAMESPACE.markupCompatibility;
  const choice = findParent(root, shape);
  if (choice?.name.namespaceUri !== mc || choice.name.localName !== 'Choice') return;
  const carrier = findParent(root, choice);
  if (carrier?.name.namespaceUri !== mc || carrier.name.localName !== 'AlternateContent') return;
  const fallback = firstChildInNamespace(carrier, 'Fallback', mc);
  const drawings = elementChildren(fallback).filter(item => ['sp','pic'].includes(item.name.localName)
    && item.name.namespaceUri === shape.name.namespaceUri);
  if (drawings.length === 1 && elementChildren(choice).length === 1) return drawings[0];
  return drawings.find(item => shapeIdentity(item) === shapeIdentity(shape));
}

function writeTransform(transform: OoxmlXmlElement, bounds: DrawingBounds, command: PresentationEdit, profile: PresentationNamespaces) {
  const offset = ensureChild(transform, 'off', 'a', profile.drawingml);
  const extent = ensureChild(transform, 'ext', 'a', profile.drawingml);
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
}

export function applyPptxShapeStyleEdit(entries: Map<string, Uint8Array>, command: PresentationEdit) {
  const context = slideEditContext(entries, command.slideId);
  const shape = requiredShape(context.slideRoot, command.shapeId);
  const shapeProperties = ensureShapeProperties(shape, context.inspection.profile);
  setOoxmlAttribute(shapeProperties, ooxmlName('xmlns', 'a', OOXML_NAMESPACE.xmlns), context.inspection.profile.drawingml);
  const previous = (command.fill !== undefined || command.reset === 'fill')
    && firstChildInNamespace(shapeProperties, 'blipFill', context.inspection.profile.drawingml);
  if (command.reset === 'fill') removeFillChildren(shapeProperties);
  if (command.reset === 'line') setLine(shapeProperties,null,context.inspection.profile);
  if (command.reset === 'theme') {
    const style = firstChildInNamespace(shape,'style',context.inspection.profile.presentationml);
    if (style) removeNode(shape,style);
  }
  if (command.fill !== undefined) setShapePaint(shapeProperties, command.fill, context.inspection.profile);
  if (command.line !== undefined) setLine(shapeProperties, command.line, context.inspection.profile);
  writeArchiveText(entries, context.slide.partPath, serializeOoxmlXml(context.slideDocument));
  if (previous) reconcilePptxTextRelationships(context, referencedPptxRelationshipIds(previous) as Set<string>, []);
}

export function applyPptxShapeMetadataEdit(entries: Map<string, Uint8Array>, command: PresentationEdit) {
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
    for (const [field, name] of [['title', 'title'], ['description', 'descr']] as const) {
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

export function applyPptxShapesMetadataEdit(entries: Map<string, Uint8Array>, command: PresentationEdit) {
  const context = slideEditContext(entries, command.slideId);
  if (!isList(command.shapeIds) || command.shapeIds.length === 0 || new Set(command.shapeIds).size !== command.shapeIds.length) {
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

export function applyPptxNotesTextEdit(entries: Map<string, Uint8Array>, command: PresentationEdit) {
  const context = slideEditContext(entries, command.slideId);
  const paragraphs = validateParagraphs(command.paragraphs);
  const profile = context.inspection.profile;
  const relation = context.slide.relationships.find(({ type }: { type: string }) => type === `${profile.documentRelationships}/notesSlide`);
  if (!relation) return createNotesSlide(entries, context, paragraphs);
  const document = parseOoxmlXml(readArchiveText(entries, relation.resolvedTarget), relation.resolvedTarget);
  const notesRoot = root(document);
  const commonSlide = firstChildInNamespace(notesRoot, 'cSld', profile.presentationml);
  const tree = firstChildInNamespace(commonSlide, 'spTree', profile.presentationml);
  const target = pptxNotesBody(tree as Parameters<typeof pptxNotesBody>[0], profile.presentationml);
  if (target.issue) throw new Error('Cannot edit speaker notes: ' + target.issue + ' in ' + relation.resolvedTarget);
  if (target.textBody) {
    replaceTextBodyParagraphs(target.textBody as OoxmlXmlElement, paragraphs, profile, command.paragraphOrigins);
  } else if (target.shape) {
    insertBeforeNamedChildren(target.shape as OoxmlXmlElement, createTextBody(paragraphs, profile), ['extLst']);
  } else {
    if (!tree) throw new Error('PPTX notes have no shape tree');
    const shape = notesPlaceholder(profile, paragraphs, allocateShapeId(notesRoot), target.index);
    insertBeforeNamedChildren(tree, shape, ['extLst']);
  }
  writeArchiveText(entries, relation.resolvedTarget, serializeOoxmlXml(document));
}

function notesPlaceholder(profile: PresentationNamespaces, paragraphs: readonly EditParagraph[], id: string | number, index = 0) {
  const p = profile.presentationml;
  const attr = (key: string, value: string | number) => ({ name: ooxmlName('', key, ''), value: String(value) });
  const role = [attr('type', 'body')];
  if (index) role.push(attr('idx', index));
  return ooxmlElement(ooxmlName('p', 'sp', p), [{ name: ooxmlName('xmlns', 'p', OOXML_NAMESPACE.xmlns), value: p }], [
    ooxmlElement(ooxmlName('p', 'nvSpPr', p), [], [
      ooxmlElement(ooxmlName('p', 'cNvPr', p), [attr('id', id), attr('name', 'Notes Placeholder')]),
      ooxmlElement(ooxmlName('p', 'cNvSpPr', p), [attr('txBox', 1)]),
      ooxmlElement(ooxmlName('p', 'nvPr', p), [], [ooxmlElement(ooxmlName('p', 'ph', p), role)]),
    ]),
    ooxmlElement(ooxmlName('p', 'spPr', p)),
    createTextBody(paragraphs, profile),
  ]);
}

function createNotesSlide(entries: Map<string, Uint8Array>, context: SlideEditContext, paragraphs: readonly EditParagraph[]) {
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
            notesPlaceholder(profile, paragraphs, 2),
          ]),
        ]),
        ooxmlElement(ooxmlName('p', 'clrMapOvr', p), [], [ooxmlElement(ooxmlName('a', 'masterClrMapping', a))]),
      ]),
    ],
  };
  writeArchiveText(entries, partPath, serializeOoxmlXml(document as OoxmlXmlDocument));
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
  updateOoxmlRelationships(entries, partPath, { upsert: notesRelationships as OoxmlRelationshipMutation[] });
}

export function applyPptxReplaceTextEdit(entries: Map<string, Uint8Array>, command: PresentationEdit) {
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

export function applyPptxSlideStructureEdit(entries: Map<string, Uint8Array>, command: PresentationEdit, bound?: ReturnType<typeof boundSlideContext>) {
  if (command.kind === 'presentation.duplicateSlide') duplicateSlide(entries, command);
  else if (command.kind === 'presentation.moveSlide') moveSlide(entries, command);
  else if (command.kind === 'presentation.deleteSlide') deleteSlide(entries, command);
  else if (command.kind === 'presentation.addSlide') addSlide(entries, command);
  else if (command.kind === 'presentation.setSlideHidden' || command.kind === 'presentation.setSlideMasterShapes') setSlideHidden(entries, command, bound);
  else if (command.kind === 'presentation.setSlideLayout') setSlideLayout(entries, command);
  else throw new Error(`Unsupported PPTX slide structure command: ${command.kind}`);
}

export function applyPptxSlideBackgroundEdit(entries: Map<string, Uint8Array>, command: PresentationEdit,
  prepareImage: ((context: SlideEditContext, previous: OoxmlXmlElement | undefined, relationships: PictureRelationship[]) => OoxmlXmlElement) | undefined,
  designContext: SlideEditContext | undefined = undefined) {
  const context = designContext ?? slideEditContext(entries, command.slideId);
  const profile = context.inspection.profile;
  const commonSlide = firstChild(context.slideRoot, 'cSld');
  if (!commonSlide) throw new Error(`PPTX slide has no common slide data: ${context.slide.partPath}`);
  const existing = firstChild(commonSlide, 'bg');
  const previousIds = existing ? referencedPptxRelationshipIds(existing) : new Set<string>();
  const imageEdit = typeof prepareImage === 'function';
  const oldPicture = firstChild(firstChild(existing, 'bgPr'), 'blipFill');
  const relationships: PictureRelationship[] = [];
  if (command.background === null) {
    if (!existing) return;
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
      setPaintElement(properties, prepareImage(context, oldPicture, relationships));
    } else {
      setShapePaint(properties, normalizeSlideBackground(command.background), profile);
    }
  }
  writeArchiveText(entries, context.slide.partPath, serializeOoxmlXml(context.slideDocument));
  if (imageEdit || previousIds.size) reconcilePptxTextRelationships(context, previousIds as Set<string>, relationships);
}

export function applyPptxSlideTransitionEdit(entries: Map<string, Uint8Array>, command: PresentationEdit) {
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
  if (!transition || typeof transition !== 'object' || isList(transition)) throw new TypeError('PPTX transition must be an object or null');
  const compatibleRoot = existingTransitions.length
    ? root(processMarkupCompatibility(context.slideDocument, SUPPORTED_PPTX_NAMESPACES)) : undefined;
  const active = firstChildInNamespace(compatibleRoot, 'transition', profile.presentationml);
  const activeEffect = pptxTransitionEffect(active);
  const activeSound = firstChildInNamespace(active, 'sndAc', profile.presentationml);
  const activeStart = firstChild(activeSound, 'stSnd');
  const activeLoop = ['1', 'true'].includes(attribute(activeStart, 'loop') ?? '');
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
  const effectAttributes: { name: OoxmlQualifiedName; value: string }[] = [];
  if (transition.direction !== undefined) effectAttributes.push({ name: ooxmlName('', 'dir', ''), value: xmlToken(transition.direction, 'transition.direction') });
  if (transition.orientation !== undefined) effectAttributes.push({ name: ooxmlName('', 'orient', ''), value: xmlToken(transition.orientation, 'transition.orientation') });
  if (transition.throughBlack !== undefined) effectAttributes.push({ name: ooxmlName('', 'thruBlk', ''), value: requiredBoolean(transition.throughBlack, 'transition.throughBlack') ? '1' : '0' });
  if (transition.spokes !== undefined) effectAttributes.push({ name: ooxmlName('', 'spokes', ''), value: String(transition.spokes) });
  const sound = pptxTransitionSoundAction(context, transition);
  if (!type) throw new TypeError('Missing PPTX transition type');
  const effect = type === 'none' || preservesExtension ? undefined : ooxmlElement(ooxmlName('p', type, profile.presentationml), effectAttributes);
  if (existingTransitions.length) {
    for (const { node, fallback } of existingTransitions) {
      node.attributes = node.attributes.filter(({ name }: { name: OoxmlQualifiedName }) =>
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
        if (sound.length) insertBeforeNamedChildren(node, cloneOoxmlNode(itemAt(sound, 0)), ['extLst']);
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

function pptxSlideTransitionNodes(parent: OoxmlXmlElement | undefined, namespace: string, fallback = false): SlideTransitionNode[] {
  const output: SlideTransitionNode[] = [];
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

function pptxTransitionEffect(node: OoxmlXmlElement | undefined) {
  return elementChildren(node).find(({ name }) => !['sndAc', 'extLst'].includes(name.localName));
}

function writePptxTransitionDuration(node: OoxmlXmlElement, duration: string) {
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

export function applyPptxApplySlideTransitionEdit(entries: Map<string, Uint8Array>, command: PresentationEdit) {
  const inspection = inspectPptxPackage(entries);
  const sourceSlideId = validatedId(command.sourceSlideId, 'sourceSlideId');
  const sourceSlide = requiredSlide(inspection, sourceSlideId);
  if (!isList(command.targetSlideIds) || command.targetSlideIds.length === 0) {
    throw new TypeError('PPTX transition targetSlideIds must be a non-empty array');
  }
  const targetSlideIds = command.targetSlideIds.map((slideId: string, index: number) =>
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
    ? sourceSlide.relationships.find(({ id }: { id: string }) => id === sourceSoundRelationshipId)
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
      let targetRelationship: OoxmlRelationshipMutation | undefined = context.slide.relationships.find(({ type, targetMode, resolvedTarget }) =>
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

function copyPptxNamespaceDeclarations(sourceRoot: OoxmlXmlElement, targetRoot: OoxmlXmlElement) {
  for (const attribute of sourceRoot.attributes ?? []) {
    if (attribute.name.namespaceUri !== OOXML_NAMESPACE.xmlns) continue;
    setOoxmlAttribute(targetRoot, { ...attribute.name }, attribute.value);
  }
}

export function applyPptxTransitionSoundEdit(entries: Map<string, Uint8Array>, command: PresentationEdit) {
  const context = slideEditContext(entries, command.slideId);
  const profile = context.inspection.profile;
  const transitions = pptxSlideTransitionNodes(context.slideRoot, profile.presentationml);
  const action = command.action;
  if (action !== null && (!action || typeof action !== 'object' || isList(action))) {
    throw new TypeError('PPTX transition sound action must be an object or null');
  }
  const oldSounds = transitions.map(({ node }) => firstChildInNamespace(node, 'sndAc', profile.presentationml));
  if (action === null && !oldSounds.some(Boolean)) return;
  let replacement: OoxmlXmlElement | undefined;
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
    transitions.push({ node, parent: context.slideRoot });
  }
  for (const [index, { node }] of transitions.entries()) {
    const existing = oldSounds[index];
    if (existing) removeNode(node, existing);
    if (replacement) insertBeforeNamedChildren(node, cloneOoxmlNode(replacement), ['extLst']);
  }
  writeArchiveText(entries, context.slide.partPath, serializeOoxmlXml(context.slideDocument));
  const previousIds = new Set(oldSounds.map((sound) => relationshipAttributeValue(firstDescendant(sound, 'snd'), 'embed')));
  for (const id of previousIds) removeUnusedPptxResourceRelationship(context, id);
}

function pptxTransitionSoundAction(context: SlideEditContext, transition: NonNullable<PresentationEdit['transition']>) {
  if (transition.sound !== undefined && transition.stopSound === true) {
    throw new TypeError('PPTX transition cannot start and stop a sound in the same action');
  }
  const profile = context.inspection.profile;
  if (transition.sound !== undefined) {
    if (!transition.sound || typeof transition.sound !== 'object' || isList(transition.sound)) {
      throw new TypeError('PPTX transition sound must be an object');
    }
    const relationshipId = nonemptyString(transition.sound.relationshipId, 'transition.sound.relationshipId');
    const relationship = context.slide.relationships.find(({ id }: { id: string }) => id === relationshipId);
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

export function pptxStartTransitionSoundElement(profile: Pick<PresentationNamespaces, 'presentationml' | 'relationshipAttributes'>, relationshipId: string, loop: boolean, name: string | undefined) {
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

export function pptxStopTransitionSoundElement(profile: Pick<PresentationNamespaces, 'presentationml'>) {
  return ooxmlElement(ooxmlName('p', 'sndAc', profile.presentationml), [], [
    ooxmlElement(ooxmlName('p', 'endSnd', profile.presentationml)),
  ]);
}
