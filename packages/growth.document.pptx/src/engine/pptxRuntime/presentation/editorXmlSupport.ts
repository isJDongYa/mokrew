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
import type { OoxmlQualifiedName } from '@mokrew/document/opc/ooxml/index';
import { itemAt, isList } from '@mokrew/contracts/field-values';
import type { EditParagraph, TextStyle, TextSettings } from '../presentationTypes.js';
import type { PresentationEdit, PresentationNamespaces, PresentationSlide } from '../presentationTypes.js';
import type { OoxmlArchiveEntries, OoxmlXmlDocument, OoxmlXmlElement, OoxmlXmlNode } from '@mokrew/document/opc/ooxml/index';
import { pairedModelBranch } from '../ast/slideAlternatives.js';
import { DRAWING_LOCK_DEFINITIONS } from '../ast/drawingLocks.js';
import { pptxTextEffectList } from './textAppearance.js';
import { hasPptxCompatibilityMarkup } from '../parser/markup.js';
import * as path from 'node:path';
import { readArchiveText } from '@mokrew/document/opc/opc/package';
import { OOXML_NAMESPACE, SUPPORTED_PPTX_NAMESPACES } from '@mokrew/document/opc/ooxml/namespaces';
import { processMarkupCompatibility } from '@mokrew/document/opc/ooxml/mce';
import '@mokrew/document/opc/ooxml/contentTypes';
import '@mokrew/document/opc/ooxml/packageModel';
import '@mokrew/document/opc/ooxml/relationships';
import { ooxmlElement, ooxmlName, parseOoxmlXml, setOoxmlAttribute } from '@mokrew/document/opc/ooxml/xmlAst';
import { inspectPptxPackage } from './package.js';
import { allocatePptxNativeId, PPTX_MAX_SHAPE_ID, PPTX_MAX_SLIDE_ID } from '../ast/nodeIdentity.js';
import { readPptxRetiredIds } from './identityMarkup.js';
import { pptxAspectRatioMatches } from './aspectRatio.js';
import './shapeGrouping.js';
import './chartCreation.js';
import './shapeArrangement.js';
import './transitionValidation.js';
import { SAFE_PPTX_TEXT_ACTIONS } from './editorConstants.js';
// Only the final compiler supplies this map. Its full package validator checks
// each recorded slide ID, relationship ID and resolved path before the archive
// can be emitted. Other callers still resolve their targets by inspecting OPC.
export function boundSlideContext(entries: OoxmlArchiveEntries, slide: Pick<PresentationSlide, 'id'> & Partial<Pick<PresentationSlide, 'partPath' | 'relationshipId'>>, bindings: Map<string, {partPath: string; relationshipId: string}> | undefined, textShapeId?: string, nextText?: OoxmlXmlElement) {
  if (!bindings) return;
  if (!slide.id || !slide.partPath || !slide.relationshipId) throw new Error('Missing PPTX slide binding: ' + slide.id);
  const earlier = bindings.get(slide.id);
  if (earlier && (earlier.partPath !== slide.partPath || earlier.relationshipId !== slide.relationshipId)) {
    throw new Error('Conflicting PPTX slide targets: ' + slide.id);
  }
  bindings.set(slide.id, { partPath: slide.partPath, relationshipId: slide.relationshipId });
  if (!/^ppt\/slides\/slide[1-9]\d*\.xml$/u.test(slide.partPath)) return;
  const slideDocument = parseOoxmlXml(readArchiveText(entries, slide.partPath), slide.partPath);
  const slideRoot = root(slideDocument);
  if (slideRoot.name.namespaceUri !== OOXML_NAMESPACE.presentationml || slideRoot.name.localName !== 'sld'
      || hasPptxCompatibilityMarkup(slideDocument)) return;
  if (textShapeId !== undefined && (referencedPptxRelationshipIds(requiredShape(slideRoot, textShapeId)).size
      || nextText && referencedPptxRelationshipIds(nextText).size)) return;
  return { entries, slide: { ...slide, partPath: slide.partPath, relationshipId: slide.relationshipId }, slideDocument, slideRoot };
}

export type SlideEditContext = ReturnType<typeof slideEditContext<Map<string, Uint8Array>>>;

function slideEditContext<Entries extends OoxmlArchiveEntries>(entries: Entries, slideId: string | undefined) {
  const inspection = inspectPptxPackage(entries);
  const slide = requiredSlide(inspection, slideId);
  const slideDocument = parseOoxmlXml(readArchiveText(entries, slide.partPath), slide.partPath);
  return { entries, inspection, slide, slideDocument, slideRoot: root(slideDocument) };
}

function requiredSlide(inspection: ReturnType<typeof inspectPptxPackage>, slideId: string | undefined) {
  const id = validatedId(slideId, 'slideId');
  const slide = inspection.parts.slides.find(({ id: candidate }: { id: string }) => candidate === id);
  if (!slide) throw new Error(`PPTX slide was not found: ${id}`);
  return slide;
}

function requiredShape(slideRoot: OoxmlXmlElement, shapeId: string | undefined) {
  const id = validatedId(shapeId, 'shapeId');
  const matches: OoxmlXmlElement[] = [];
  processMarkupCompatibility({ kind: 'document', children: [slideRoot] }, SUPPORTED_PPTX_NAMESPACES, {
    ignorePreservation: true,
    onElement(source: OoxmlXmlElement, projected: OoxmlXmlElement) {
      if (projected.name.namespaceUri !== slideRoot.name.namespaceUri) return;
      const properties = directShapeIdentity(projected);
      if (properties && attribute(properties, 'id') === id) matches.push(source);
    },
  });
  if (matches.length !== 1) throw new Error(`PPTX shape was not found or duplicated: ${id}`);
  return itemAt(matches, 0);
}

function drawingLockContext(shape: OoxmlXmlElement) {
  const definition = DRAWING_LOCK_DEFINITIONS[shape?.name?.localName as keyof typeof DRAWING_LOCK_DEFINITIONS];
  if (!definition) return {};
  const container = firstChild(firstChild(shape, definition.path[0]), definition.path[1]);
  return { definition, container, locks: firstChild(container, definition.element) };
}

function setShapeLocks(shape: OoxmlXmlElement | undefined, value: PresentationEdit['locks'], profile: Pick<PresentationNamespaces, 'drawingml' | 'presentationml' | 'relationshipAttributes'>) {
  if (!value || typeof value !== 'object' || isList(value)) throw new TypeError('PPTX locks must be an object');
  if (!shape) throw new Error('PPTX shape is missing');
  const { definition, container, locks: authored } = drawingLockContext(shape);
  if (!definition || !container) throw new Error(`PPTX shape type does not expose DrawingML locks: ${shape?.name?.localName ?? 'unknown'}`);
  const names = Object.keys(value);
  if (names.length === 0) throw new TypeError('PPTX locks must contain at least one property');
  const updates = names.filter(name => {
    requiredBoolean(value[name], `locks.${name}`);
    // The projected model can carry compatibility attributes that the editor cannot author.
    if (attribute(authored, name) !== undefined && shapeLockEnabled(shape, name) === value[name]) return false;
    if (!definition.attributes.includes(name)) throw new TypeError(`PPTX ${shape.name.localName} lock is unsupported: ${name}`);
    return true;
  });
  if (!updates.length) return;
  let locks = authored;
  if (!locks) {
    locks = ooxmlElement(ooxmlName('a', definition.element, profile.drawingml));
    const extension = firstChild(container, 'extLst');
    container.children.splice(extension ? container.children.indexOf(extension) : container.children.length, 0, locks);
  }
  for (const name of updates) {
    const pictureAspect = shape.name.localName === 'pic' && name === 'noChangeAspect';
    setOoxmlAttribute(locks, ooxmlName('', name, ''), value[name] ? '1' : pictureAspect ? '0' : undefined);
  }
  if (locks.attributes.length === 0 && elementChildren(locks).length === 0) removeNode(container, locks);
}

function directShapeIdentity(shape: OoxmlXmlElement | undefined) {
  const definition = DRAWING_LOCK_DEFINITIONS[shape?.name?.localName as keyof typeof DRAWING_LOCK_DEFINITIONS];
  if (shape?.name?.localName === 'contentPart') return firstChild(firstChild(shape, 'nvContentPartPr'), 'cNvPr');
  return definition ? firstChild(firstChild(shape, definition.path[0]), 'cNvPr') : undefined;
}

function shapeLockEnabled(shape: OoxmlXmlElement, name: string) {
  const { locks } = drawingLockContext(shape);
  return ['1', 'true', 'on'].includes(String(attribute(locks, name) ?? '').toLowerCase());
}

function assertShapeUnlocked(shape: OoxmlXmlElement, lockName: string, operation: string) {
  if (shapeLockEnabled(shape, lockName)) {
    throw new Error(`PPTX ${operation} is locked for shape ${shapeIdentity(shape)} (${lockName})`);
  }
}

// A single native model and its fallback are two representations of one
// drawing. Keep the compatibility envelope intact when copying or removing it.
export function pairedModelDrawing(root: OoxmlXmlElement | undefined, picture: OoxmlXmlElement) {
  const namespace = OOXML_NAMESPACE.markupCompatibility;
  const fallback = findParent(root, picture);
  if (fallback?.name.namespaceUri !== namespace || fallback.name.localName !== 'Fallback') return;
  const wrapper = findParent(root, fallback);
  const pair = wrapper && pairedModelBranch(wrapper);
  return pair?.picture === picture ? pair : undefined;
}

export function synchronizeModelFrame(pair: NonNullable<ReturnType<typeof pairedModelDrawing>>, transform: OoxmlXmlElement | undefined) {
  const target = firstChild(pair.frame, 'xfrm');
  if (!target) throw new Error('PPTX model requires a frame transform');
  const inner = firstChild(firstChild(pair.model, 'spPr'), 'xfrm');
  for (const [name, keys] of [['off', ['x', 'y']], ['ext', ['cx','cy']]] as const) {
    const from = firstChild(transform, name), to = firstChild(target, name);
    if (!from || !to) throw new Error('PPTX model requires explicit bounds');
    for (const key of keys) {
      const property = ooxmlName('', key, '');
      const value = attribute(from, key);
      // Keep custom model-space crops. The default local viewport follows the frame.
      const viewport = inner && name === 'ext' && firstChild(inner, name);
      if (viewport && attribute(viewport, key) === attribute(to, key)) setOoxmlAttribute(viewport, property, value);
      setOoxmlAttribute(to, property, value);
    }
  }
  for (const field of ['rot', 'flipH', 'flipV']) setOoxmlAttribute(target, ooxmlName('', field, ''), attribute(transform, field));
}

function explicitShapeTransform(shape: OoxmlXmlElement) {
  const transform = firstDescendant(shape, 'xfrm');
  const offset = firstChild(transform, 'off');
  const extent = firstChild(transform, 'ext');
  if (!transform || !offset || !extent) throw new Error(`PPTX shape requires an explicit transform: ${shapeIdentity(shape)}`);
  return {
    x: Number(attribute(offset, 'x')), y: Number(attribute(offset, 'y')),
    width: Number(attribute(extent, 'cx')), height: Number(attribute(extent, 'cy')),
    rotation: Number(attribute(transform, 'rot') ?? 0) / 60_000,
  };
}

function assertShapeTransformUnlocked(shape: OoxmlXmlElement, bounds: NonNullable<PresentationEdit['bounds']>, requestedRotation: PresentationEdit['rotation']) {
  const source = explicitShapeTransform(shape);
  const moved = bounds.x !== source.x || bounds.y !== source.y;
  const resized = bounds.width !== source.width || bounds.height !== source.height;
  if (moved) assertShapeUnlocked(shape, 'noMove', 'move');
  if (resized) {
    assertShapeUnlocked(shape, 'noResize', 'resize');
    if (shapeLockEnabled(shape, 'noChangeAspect')
      && !pptxAspectRatioMatches(source, bounds)) {
      throw new Error(`PPTX aspect-ratio change is locked for shape ${shapeIdentity(shape)} (noChangeAspect)`);
    }
  }
  if (requestedRotation !== undefined && Number(requestedRotation) !== source.rotation) {
    assertShapeUnlocked(shape, 'noRot', 'rotation');
  }
}

function selectedTopLevelShapes(shapes: readonly OoxmlXmlElement[], values: readonly string[] | undefined) {
  if (!isList(values)) throw new TypeError('PPTX shapeIds must be an array');
  return values.map((value) => {
    const id = validatedId(value, 'shapeId');
    const shape = shapes.find((candidate) => shapeIdentity(candidate) === id);
    if (!shape) throw new Error(`PPTX top-level shape was not found: ${id}`);
    return shape;
  });
}

function assertShapeArrangementUnlocked(shapes: readonly OoxmlXmlElement[], command: PresentationEdit) {
  const selected = selectedTopLevelShapes(shapes, command.shapeIds);
  if (command.kind === 'presentation.scaleShapes') {
    const sources = selected.map((shape) => ({ shape, bounds: explicitShapeTransform(shape) }));
    const left = Math.min(...sources.map(({ bounds }) => bounds.x));
    const top = Math.min(...sources.map(({ bounds }) => bounds.y));
    const right = Math.max(...sources.map(({ bounds }) => bounds.x + bounds.width));
    const bottom = Math.max(...sources.map(({ bounds }) => bounds.y + bounds.height));
    const source = { x: left, y: top, width: right - left, height: bottom - top };
    const target = validateBounds(command.bounds);
    const coordinate = (value: number, start: number, size: number, nextStart: number, nextSize: number) => (
      nextStart + Math.round((value - start) * nextSize / size)
    );
    for (const { shape, bounds } of sources) {
      const nextLeft = coordinate(bounds.x, source.x, source.width, target.x, target.width);
      const nextTop = coordinate(bounds.y, source.y, source.height, target.y, target.height);
      const nextRight = coordinate(bounds.x + bounds.width, source.x, source.width, target.x, target.width);
      const nextBottom = coordinate(bounds.y + bounds.height, source.y, source.height, target.y, target.height);
      const next = { x: nextLeft, y: nextTop, width: Math.max(1, nextRight - nextLeft), height: Math.max(1, nextBottom - nextTop) };
      if (next.x !== bounds.x || next.y !== bounds.y) assertShapeUnlocked(shape, 'noMove', 'move');
      if (next.width !== bounds.width || next.height !== bounds.height) assertShapeUnlocked(shape, 'noResize', 'resize');
      if (shapeLockEnabled(shape, 'noChangeAspect')
        && next.width * bounds.height !== next.height * bounds.width) {
        throw new Error(`PPTX aspect-ratio change is locked for shape ${shapeIdentity(shape)} (noChangeAspect)`);
      }
    }
    return;
  }
  const sources = selected.map((shape) => ({ shape, bounds: explicitShapeTransform(shape) }));
  const projected = projectedArrangementBounds(sources, command);
  for (const { shape, bounds } of sources) {
    const next = projected.get(shape);
    if (next && (next.x !== bounds.x || next.y !== bounds.y)) assertShapeUnlocked(shape, 'noMove', 'move');
    if (command.kind === 'presentation.rotateShapes') assertShapeUnlocked(shape, 'noRot', 'rotation');
  }
}

type ArrangementSource = { shape: OoxmlXmlElement; bounds: ReturnType<typeof explicitShapeTransform> };
function projectedArrangementBounds(sources: readonly ArrangementSource[], command: PresentationEdit) {
  const output = new Map(sources.map(({ shape, bounds }) => [shape, { ...bounds }]));
  if (command.kind === 'presentation.translateShapes') {
    for (const { shape, bounds } of sources) output.set(shape, {
      ...bounds, x: bounds.x + safeInteger(command.deltaX, 'translation deltaX'), y: bounds.y + safeInteger(command.deltaY, 'translation deltaY'),
    });
    return output;
  }
  const left = Math.min(...sources.map(({ bounds }) => bounds.x));
  const top = Math.min(...sources.map(({ bounds }) => bounds.y));
  const right = Math.max(...sources.map(({ bounds }) => bounds.x + bounds.width));
  const bottom = Math.max(...sources.map(({ bounds }) => bounds.y + bounds.height));
  if (command.kind === 'presentation.alignShapes') {
    for (const { shape, bounds } of sources) {
      const next = { ...bounds };
      if (command.alignment === 'left') next.x = left;
      if (command.alignment === 'center') next.x = Math.round((left + right - bounds.width) / 2);
      if (command.alignment === 'right') next.x = right - bounds.width;
      if (command.alignment === 'top') next.y = top;
      if (command.alignment === 'middle') next.y = Math.round((top + bottom - bounds.height) / 2);
      if (command.alignment === 'bottom') next.y = bottom - bounds.height;
      output.set(shape, next);
    }
    return output;
  }
  if (command.kind === 'presentation.distributeShapes') {
    const horizontal = command.direction === 'horizontal';
    const position = ({ bounds }: Pick<ArrangementSource, 'bounds'>) => horizontal ? bounds.x : bounds.y;
    const size = ({ bounds }: Pick<ArrangementSource, 'bounds'>) => horizontal ? bounds.width : bounds.height;
    const ordered = [...sources].sort((a, b) => position(a) - position(b));
    const first = ordered[0], last = ordered.at(-1);
    if (!first || !last) throw new Error('No PPTX shapes to distribute');
    const start = position(first);
    const end = position(last) + size(last);
    const gap = (end - start - ordered.reduce((sum, item) => sum + size(item), 0)) / (ordered.length - 1);
    let cursor = start;
    for (const [index, { shape, bounds }] of ordered.entries()) {
      const coordinate = index === ordered.length - 1 ? end - size({ bounds }) : Math.round(cursor);
      output.set(shape, { ...bounds, x: horizontal ? coordinate : bounds.x, y: horizontal ? bounds.y : coordinate });
      cursor += size({ bounds }) + gap;
    }
    return output;
  }
  if (command.kind === 'presentation.rotateShapes') {
    const centerX = (left + right) / 2;
    const centerY = (top + bottom) / 2;
    const radians = safeInteger(command.deltaDegrees, 'rotation delta') * Math.PI / 180;
    const cosine = Math.cos(radians), sine = Math.sin(radians);
    for (const { shape, bounds } of sources) {
      const relativeX = bounds.x + bounds.width / 2 - centerX;
      const relativeY = bounds.y + bounds.height / 2 - centerY;
      const nextCenterX = centerX + relativeX * cosine - relativeY * sine;
      const nextCenterY = centerY + relativeX * sine + relativeY * cosine;
      output.set(shape, {
        ...bounds,
        x: Math.round(nextCenterX - bounds.width / 2),
        y: Math.round(nextCenterY - bounds.height / 2),
      });
    }
    return output;
  }
  return output;
}

function allShapeNodes(rootNode: OoxmlXmlElement | undefined) {
  return allDescendants(rootNode).filter(({ name }) => ['sp', 'pic', 'graphicFrame', 'grpSp', 'cxnSp', 'contentPart'].includes(name.localName));
}

function shapeIdentity(shape: OoxmlXmlElement | undefined) {
  return attribute(firstDescendant(shape, 'cNvPr'), 'id') ?? '';
}

function placeholderType(shape: OoxmlXmlElement) {
  return attribute(firstDescendant(firstDescendant(shape, 'nvPr'), 'ph'), 'type') ?? '';
}

function ensureTextBody(shape: OoxmlXmlElement, profile: Pick<PresentationNamespaces, 'drawingml' | 'presentationml' | 'relationshipAttributes'>) {
  const existing = firstChild(shape, 'txBody');
  if (existing) return existing;
  const created = createTextBody([], profile);
  shape.children.push(created);
  return created;
}

function createTextBody(paragraphs: readonly EditParagraph[], profile: Pick<PresentationNamespaces, 'drawingml' | 'presentationml' | 'relationshipAttributes'>) {
  return ooxmlElement(ooxmlName('p', 'txBody', profile.presentationml), [
    { name: ooxmlName('xmlns', 'p', OOXML_NAMESPACE.xmlns), value: profile.presentationml },
    { name: ooxmlName('xmlns', 'a', OOXML_NAMESPACE.xmlns), value: profile.drawingml },
  ], [
    ooxmlElement(ooxmlName('a', 'bodyPr', profile.drawingml)),
    ooxmlElement(ooxmlName('a', 'lstStyle', profile.drawingml)),
    ...paragraphs.map((paragraph) => paragraphElement(paragraph, profile)),
  ]);
}

function replaceTextBodyParagraphs(textBody: OoxmlXmlElement, paragraphs: readonly EditParagraph[], profile: Pick<PresentationNamespaces, 'drawingml' | 'presentationml' | 'relationshipAttributes'>, paragraphOrigins?: PresentationEdit['paragraphOrigins']) {
  const authored = paragraphOrigins ? elementChildrenInNamespace(textBody, 'p', profile.drawingml) : [];
  textBody.children = textBody.children.filter((child) => child.kind !== 'element' || child.name.localName !== 'p');
  const extensionIndex = textBody.children.findIndex((child) => child.kind === 'element' && child.name.localName === 'extLst');
  const insertion = paragraphs.map((paragraph, index: number) => {
    const origin = paragraphOrigins?.[index];
    const preserved = origin == null ? undefined : authored[origin];
    if (preserved) {
      // The native paragraph is still the owner of its fields, hyperlinks and formatting.
      replaceTextBodyCharacters({ children: [preserved] }, [paragraph]);
      return preserved;
    }
    const node = paragraphElement(paragraph, profile);
    // Some producers declare the DrawingML namespace only on each authored paragraph.
    setOoxmlAttribute(node, ooxmlName('xmlns', 'a', OOXML_NAMESPACE.xmlns), profile.drawingml);
    return node;
  });
  if (extensionIndex < 0) textBody.children.push(...insertion);
  else textBody.children.splice(extensionIndex, 0, ...insertion);
}

function paragraphElement(paragraph: EditParagraph, profile: Pick<PresentationNamespaces, 'drawingml' | 'presentationml' | 'relationshipAttributes'>) {
  const properties: { name: OoxmlQualifiedName; value: string }[] = [];
  if (paragraph.alignment !== undefined) properties.push({ name: ooxmlName('', 'algn', ''), value: paragraphAlignment(paragraph.alignment) });
  if (paragraph.level !== undefined) properties.push({ name: ooxmlName('', 'lvl', ''), value: String(nonnegativeInteger(paragraph.level, 'paragraph level')) });
  for (const [field, attributeName] of [['marginLeft', 'marL'], ['marginRight', 'marR'], ['indent', 'indent'], ['defaultTabSize', 'defTabSz']] as const) {
    if (paragraph[field] !== undefined) properties.push({ name: ooxmlName('', attributeName, ''), value: String(Math.round(finite(paragraph[field], `paragraph ${field}`) * 12_700)) });
  }
  if (paragraph.rightToLeft !== undefined) properties.push({ name: ooxmlName('', 'rtl', ''), value: requiredBoolean(paragraph.rightToLeft, 'paragraph rightToLeft') ? '1' : '0' });
  if (paragraph.fontAlignment !== undefined) {
    const value = nonemptyString(paragraph.fontAlignment, 'paragraph fontAlignment');
    if (!['auto', 't', 'ctr', 'base', 'b'].includes(value)) throw new TypeError(`Unsupported PPTX paragraph font alignment: ${value}`);
    properties.push({ name: ooxmlName('', 'fontAlgn', ''), value });
  }
  for (const [field, attributeName] of [
    ['eastAsianLineBreak', 'eaLnBrk'],
    ['latinLineBreak', 'latinLnBrk'],
    ['hangingPunctuation', 'hangingPunct'],
  ] as const) {
    if (paragraph[field] !== undefined) properties.push({
      name: ooxmlName('', attributeName, ''),
      value: requiredBoolean(paragraph[field], `paragraph ${field}`) ? '1' : '0',
    });
  }
  const paragraphPropertyChildren = [
    textSpacingElement('lnSpc', paragraph.lineSpacing, profile),
    textSpacingElement('spcBef', paragraph.spaceBefore, profile),
    textSpacingElement('spcAft', paragraph.spaceAfter, profile),
    paragraph.bulletFontFollowsText?ooxmlElement(ooxmlName('a','buFontTx',profile.drawingml))
      :paragraph.bulletFont&&!paragraph.bulletFontInherited?ooxmlElement(ooxmlName('a','buFont',profile.drawingml),
        [{name:ooxmlName('','typeface',''),value:nonemptyString(paragraph.bulletFont,'bulletFont')}]):undefined,
    bulletElement(paragraph.bullet, profile),
    tabStopListElement(paragraph.tabStops, profile),
    textCharacterPropertiesElement('defRPr', explicitParagraphFonts(paragraph), profile),
  ].filter(node => node !== undefined);
  const children: OoxmlXmlElement[] = [];
  if (properties.length > 0 || paragraphPropertyChildren.length > 0) children.push(ooxmlElement(ooxmlName('a', 'pPr', profile.drawingml), properties, paragraphPropertyChildren));
  for (const run of paragraph.runs) {
    if (run.break === true) {
      if (run.text!=='\n'||run.hyperlink||run.field||run.math) throw new TypeError('PPTX soft break requires a single line break');
      const style=textCharacterPropertiesElement('rPr',run,profile);
      children.push(ooxmlElement(ooxmlName('a', 'br', profile.drawingml),[],style?[style]:[]));
      continue;
    }
    const runProperties = textCharacterPropertiesElement('rPr', run, profile, { hyperlink: true });
    children.push(ooxmlElement(ooxmlName('a', 'r', profile.drawingml), [], [
      ...(runProperties ? [runProperties] : []),
      textElement(run.text, profile),
    ]));
  }
  const end = textCharacterPropertiesElement('endParaRPr', paragraph.endParagraphRunProperties ?? {}, profile, { always: true });
  if (end) children.push(end);
  return ooxmlElement(ooxmlName('a', 'p', profile.drawingml), [], children);
}

function explicitParagraphFonts({ defaultRunProperties: style, defaultRunSources: origins }: EditParagraph) {
  if (!origins || !style?.fontRoles) return style;
  // A paragraph default is the effective cascade for the renderer. Rebuilding
  // it must not freeze a layout or text body typeface into a direct override.
  const direct = (key: string) => origins[key] === undefined || origins[key] === 'paragraph';
  const fontRoles = Object.fromEntries(Object.entries(style.fontRoles)
    .filter(([key]) => direct('fontRoles.' + key)));
  return { ...style, fontRoles, fontFamily: direct('fontFamily') ? style.fontFamily : undefined };
}

function textCharacterPropertiesElement(localName: string, value: TextStyle | undefined, profile: Pick<PresentationNamespaces, 'drawingml' | 'presentationml' | 'relationshipAttributes'>, { always = false, hyperlink = false } = {}) {
  if (value === undefined) return undefined;
  if (!value || typeof value !== 'object' || isList(value)) throw new TypeError(`PPTX ${localName} must be an object`);
  const attributes: { name: OoxmlQualifiedName; value: string }[] = [];
  if (value.bold !== undefined) attributes.push({ name: ooxmlName('', 'b', ''), value: requiredBoolean(value.bold, `${localName}.bold`) ? '1' : '0' });
  if (value.italic !== undefined) attributes.push({ name: ooxmlName('', 'i', ''), value: requiredBoolean(value.italic, `${localName}.italic`) ? '1' : '0' });
  if (value.underline !== undefined) attributes.push({ name: ooxmlName('', 'u', ''), value: ({ none: 'none', single: 'sng', double: 'dbl', heavy: 'heavy' })[value.underline as 'none'|'single'|'double'|'heavy'] ?? (() => { throw new TypeError(`Unsupported PPTX underline: ${value.underline}`); })() });
  if (value.strike !== undefined) attributes.push({ name: ooxmlName('', 'strike', ''), value: ['noStrike', 'sngStrike', 'dblStrike'].includes(value.strike) ? value.strike : (() => { throw new TypeError(`Unsupported PPTX strike: ${value.strike}`); })() });
  if (value.fontSize !== undefined) attributes.push({ name: ooxmlName('', 'sz', ''), value: String(Math.round(positiveFinite(value.fontSize, `${localName}.fontSize`) * 100)) });
  if (value.language !== undefined) attributes.push({ name: ooxmlName('', 'lang', ''), value: nonemptyString(value.language, `${localName}.language`) });
  if (value.alternativeLanguage !== undefined) attributes.push({ name: ooxmlName('', 'altLang', ''), value: nonemptyString(value.alternativeLanguage, `${localName}.alternativeLanguage`) });
  if (value.baseline !== undefined) attributes.push({ name: ooxmlName('', 'baseline', ''), value: String(Math.round(finite(value.baseline, `${localName}.baseline`) * 1000)) });
  if (value.capitalization !== undefined) {
    const capitalization = nonemptyString(value.capitalization, `${localName}.capitalization`);
    if (!['none', 'small', 'all'].includes(capitalization)) throw new TypeError(`Unsupported PPTX capitalization: ${capitalization}`);
    attributes.push({ name: ooxmlName('', 'cap', ''), value: capitalization });
  }
  if (value.spacing !== undefined) attributes.push({ name: ooxmlName('', 'spc', ''), value: String(Math.round(finite(value.spacing, `${localName}.spacing`) * 100)) });
  if (value.kerning !== undefined) attributes.push({ name: ooxmlName('', 'kern', ''), value: String(Math.round(nonnegativeFinite(value.kerning, `${localName}.kerning`) * 100)) });
  const children: OoxmlXmlElement[] = [];
  const outline = textOutlineElement(value.textOutline, profile);
  const paint = textPaintElement(value.textPaint, profile);
  if (outline) children.push(outline);
  if (paint) children.push(paint);
  else if (value.color !== undefined) children.push(solidFillElement(value.color, value.transparency, profile));
  const effects = pptxTextEffectList(value.textEffects, profile);
  if (effects) children.push(effects);
  if (value.highlight !== undefined && value.highlight !== null) children.push(highlightElement(value.highlight, profile));
  const roles = value.fontRoles;
  if (roles !== undefined && (!roles || typeof roles !== 'object' || isList(roles))) {
    throw new TypeError(`PPTX ${localName}.fontRoles must be an object`);
  }
  // Parsed fontFamily can be the fallback for an East Asian or complex
  // script run. Do not synthesize a Latin override when copying that run.
  const primary = roles?.latin ?? roles?.eastAsian ?? roles?.complexScript;
  const override = value.fontFamily !== undefined && value.fontFamily !== primary
    ? nonemptyString(value.fontFamily, `${localName}.fontFamily`) : undefined;
  for (const [role, tag] of [['latin','latin'], ['eastAsian','ea'], ['complexScript','cs'], ['symbol','sym']] as const) {
    const typeface = role === 'latin' && override !== undefined ? override : roles?.[role];
    if (typeface === undefined) continue;
    children.push(ooxmlElement(ooxmlName('a', tag, profile.drawingml), [
      { name: ooxmlName('', 'typeface', ''), value: string(typeface, `${localName}.fontRoles.${role}`) },
    ]));
  }
  const hyperlinkElement = hyperlink ? runHyperlinkElement(value, profile) : undefined;
  if (hyperlinkElement) children.push(hyperlinkElement);
  return always || attributes.length > 0 || children.length > 0
    ? ooxmlElement(ooxmlName('a', localName, profile.drawingml), attributes, children)
    : undefined;
}

export function textPaintElement(fill: import('../presentationTypes.js').TextPaint |
  Extract<import('./tablePaint.js').TableCellPatch['fill'], {kind:'gradient' | 'pattern'}>, profile: Pick<PresentationNamespaces, 'drawingml' | 'presentationml' | 'relationshipAttributes'>) {
  if (fill === undefined) return;
  if (fill?.kind === 'inherit') return;
  if (fill?.kind === 'image') {
    const id = nonemptyString(fill.relationshipId, 'text fill image relationship');
    const dml = profile.drawingml;
    return ooxmlElement(ooxmlName('a', 'blipFill', dml), [], [
      ooxmlElement(ooxmlName('a', 'blip', dml), [
        { name: ooxmlName('xmlns', 'r', OOXML_NAMESPACE.xmlns), value: profile.relationshipAttributes },
        { name: ooxmlName('r', 'embed', profile.relationshipAttributes), value: id },
      ]),
      ooxmlElement(ooxmlName('a', 'stretch', dml), [], [ooxmlElement(ooxmlName('a', 'fillRect', dml))]),
    ]);
  }
  if (fill !== null && !['none', 'solid', 'gradient', 'pattern', 'group'].includes(fill?.kind)) throw new TypeError('Invalid PPTX text fill');
  if (fill?.kind === 'solid' && fill.scheme) {
    return solidFillElement('#000000', fill.transparency, profile, fill.scheme);
  }
  if (fill?.kind === 'solid' && fill.color === undefined) return;
  const run = ooxmlElement(ooxmlName('a', 'rPr', profile.drawingml));
  setShapePaint(run, fill, profile);
  return elementChildren(run)[0];
}

export function textOutlineElement(line: TextStyle['textOutline'] | null, profile: Pick<PresentationNamespaces, 'drawingml' | 'presentationml' | 'relationshipAttributes'>) {
  if (line === undefined || line === null) return;
  if (!line || typeof line !== 'object' || isList(line)) throw new TypeError('Invalid PPTX text outline');
  if (line.kind === 'none') return ooxmlElement(ooxmlName('a', 'ln', profile.drawingml), [], [
    ooxmlElement(ooxmlName('a', 'noFill', profile.drawingml)),
  ]);
  if (line.width !== undefined && (!Number.isFinite(line.width) || line.width < 0 || line.width > 1584)) {
    throw new RangeError('PPTX text outline width is out of range');
  }
  const run = ooxmlElement(ooxmlName('a', 'rPr', profile.drawingml));
  setLine(run, line, profile);
  return elementChildren(run)[0];
}

function tabStopListElement(tabStops: TextSettings['tabStops'], profile: Pick<PresentationNamespaces, 'drawingml' | 'presentationml' | 'relationshipAttributes'>) {
  if (tabStops === undefined) return undefined;
  const alignments = { left: 'l', center: 'ctr', right: 'r', decimal: 'dec' };
  const sorted = [...tabStops].sort((left, right) => (left.position ?? 0) - (right.position ?? 0));
  return ooxmlElement(ooxmlName('a', 'tabLst', profile.drawingml), [], sorted.map((tab, index) => {
    const attributes: { name: OoxmlQualifiedName; value: string }[] = [];
    if (tab.position !== undefined) attributes.push({
      name: ooxmlName('', 'pos', ''),
      value: String(textCoordinate32(tab.position, `paragraph tab stop ${index} position`)),
    });
    if (tab.alignment !== undefined) attributes.push({
      name: ooxmlName('', 'algn', ''),
      value: alignments[tab.alignment as keyof typeof alignments],
    });
    return ooxmlElement(ooxmlName('a', 'tab', profile.drawingml), attributes);
  }));
}

function highlightElement(color: string, profile: Pick<PresentationNamespaces, 'drawingml' | 'presentationml' | 'relationshipAttributes'>) {
  const value = validateColor(color);
  return ooxmlElement(ooxmlName('a', 'highlight', profile.drawingml), [], [
    ooxmlElement(ooxmlName('a', 'srgbClr', profile.drawingml), [
      { name: ooxmlName('', 'val', ''), value: value.slice(1) },
    ]),
  ]);
}

function runHyperlinkElement(run: TextStyle, profile: Pick<PresentationNamespaces, 'drawingml' | 'presentationml' | 'relationshipAttributes'>) {
  const hyperlinkRelationshipId = run.hyperlink?.relationshipId;
  if (hyperlinkRelationshipId == null && run.action == null && run.tooltip == null) return undefined;
  const attributes: { name: OoxmlQualifiedName; value: string }[] = [];
  if (hyperlinkRelationshipId != null) attributes.push(
    { name: ooxmlName('xmlns', 'r', OOXML_NAMESPACE.xmlns), value: profile.relationshipAttributes }, {
    name: ooxmlName('r', 'id', profile.relationshipAttributes),
    value: nonemptyString(hyperlinkRelationshipId, 'hyperlink.relationshipId'),
  });
  if (run.action != null) attributes.push({ name: ooxmlName('', 'action', ''), value: nonemptyString(run.action, 'action') });
  if (run.tooltip != null) attributes.push({ name: ooxmlName('', 'tooltip', ''), value: string(run.tooltip, 'tooltip') });
  return ooxmlElement(ooxmlName('a', 'hlinkClick', profile.drawingml), attributes);
}

function textSpacingElement(name: string, spacing: TextSettings['lineSpacing'], profile: Pick<PresentationNamespaces, 'drawingml' | 'presentationml' | 'relationshipAttributes'>) {
  if (spacing === undefined) return undefined;
  if (!spacing || typeof spacing !== 'object' || isList(spacing)) throw new TypeError(`PPTX ${name} must be an object`);
  if (spacing.kind === 'points') {
    const value = nonnegativeFinite(spacing.value, `${name}.value`);
    return ooxmlElement(ooxmlName('a', name, profile.drawingml), [], [
      ooxmlElement(ooxmlName('a', 'spcPts', profile.drawingml), [{ name: ooxmlName('', 'val', ''), value: String(Math.round(value * 100)) }]),
    ]);
  }
  if (spacing.kind === 'percent') {
    const value = nonnegativeFinite(spacing.value, `${name}.value`);
    return ooxmlElement(ooxmlName('a', name, profile.drawingml), [], [
      ooxmlElement(ooxmlName('a', 'spcPct', profile.drawingml), [{ name: ooxmlName('', 'val', ''), value: String(Math.round(value * 1000)) }]),
    ]);
  }
  throw new TypeError(`Unsupported PPTX ${name} spacing kind: ${spacing.kind}`);
}

function bulletElement(bullet: TextSettings['bullet'], profile: Pick<PresentationNamespaces, 'drawingml' | 'presentationml' | 'relationshipAttributes'>) {
  if (bullet === undefined) return undefined;
  if (!bullet || typeof bullet !== 'object' || isList(bullet)) throw new TypeError('PPTX bullet must be an object');
  if (bullet.kind === 'none') return ooxmlElement(ooxmlName('a', 'buNone', profile.drawingml));
  if (bullet.kind === 'character') {
    return ooxmlElement(ooxmlName('a', 'buChar', profile.drawingml), [
      { name: ooxmlName('', 'char', ''), value: nonemptyString(bullet.character, 'bullet character') },
    ]);
  }
  if (bullet.kind === 'number') {
    const attributes = [{ name: ooxmlName('', 'type', ''), value: nonemptyString(bullet.type, 'bullet number type') }];
    if (bullet.startAt !== undefined) {
      const startAt = positiveSafeInteger(bullet.startAt, 'bullet startAt');
      if (startAt > 32_767) throw new TypeError('PPTX bullet startAt must not exceed 32767');
      attributes.push({ name: ooxmlName('', 'startAt', ''), value: String(startAt) });
    }
    return ooxmlElement(ooxmlName('a', 'buAutoNum', profile.drawingml), attributes);
  }
  if (bullet.kind === 'picture') {
    return ooxmlElement(ooxmlName('a', 'buBlip', profile.drawingml), [], [
      ooxmlElement(ooxmlName('a', 'blip', profile.drawingml), [
        { name: ooxmlName('xmlns', 'r', OOXML_NAMESPACE.xmlns), value: profile.relationshipAttributes },
        { name: ooxmlName('r', 'embed', profile.relationshipAttributes), value: nonemptyString(bullet.relationshipId, 'bullet relationshipId') },
      ]),
    ]);
  }
  throw new TypeError(`Unsupported PPTX bullet kind: ${bullet.kind}`);
}

function textElement(value: string, profile: Pick<PresentationNamespaces, 'drawingml' | 'presentationml' | 'relationshipAttributes'>) {
  const text = string(value, 'run text');
  // DrawingML a:t is xs:string, so its whitespace is preserved without an xml:space attribute.
  return ooxmlElement(ooxmlName('a', 't', profile.drawingml), [], [{ kind: 'text', value: text }]);
}

function ensureTransform(shape: OoxmlXmlElement, profile: Pick<PresentationNamespaces, 'drawingml' | 'presentationml' | 'relationshipAttributes'>) {
  if (shape.name.localName === 'contentPart') {
    const p14 = OOXML_NAMESPACE.powerpoint2010;
    const existing = firstChildInNamespace(shape, 'xfrm', p14);
    if (existing) return existing;
    const created = transformElement({ x: 0, y: 0, width: 1, height: 1 }, profile, 'p14', p14);
    setOoxmlAttribute(created, ooxmlName('xmlns', 'p14', OOXML_NAMESPACE.xmlns), p14);
    setOoxmlAttribute(created, ooxmlName('xmlns', 'a', OOXML_NAMESPACE.xmlns), profile.drawingml);
    insertBeforeNamedChildren(shape, created, ['extLst']);
    return created;
  }
  if (shape.name.localName === 'graphicFrame') {
    const existing = firstChild(shape, 'xfrm');
    if (existing) return existing;
    const created = transformElement({ x: 0, y: 0, width: 1, height: 1 }, profile, 'p', profile.presentationml);
    shape.children.push(created);
    return created;
  }
  const shapeProperties = ensureShapeProperties(shape, profile);
  const existing = firstChild(shapeProperties, 'xfrm');
  if (existing) return existing;
  const created = transformElement({ x: 0, y: 0, width: 1, height: 1 }, profile);
  shapeProperties.children.unshift(created);
  return created;
}

function transformElement(bounds: NonNullable<PresentationEdit['bounds']>, profile: Pick<PresentationNamespaces, 'drawingml' | 'presentationml' | 'relationshipAttributes'>, prefix = 'a', namespace = profile.drawingml) {
  return ooxmlElement(ooxmlName(prefix, 'xfrm', namespace), [], [
    ooxmlElement(ooxmlName('a', 'off', profile.drawingml), [
      { name: ooxmlName('', 'x', ''), value: String(bounds.x) }, { name: ooxmlName('', 'y', ''), value: String(bounds.y) },
    ]),
    ooxmlElement(ooxmlName('a', 'ext', profile.drawingml), [
      { name: ooxmlName('', 'cx', ''), value: String(bounds.width) }, { name: ooxmlName('', 'cy', ''), value: String(bounds.height) },
    ]),
  ]);
}

function ensureShapeProperties(shape: OoxmlXmlElement, profile: Pick<PresentationNamespaces, 'drawingml' | 'presentationml' | 'relationshipAttributes'>) {
  const expected = shape.name.localName === 'graphicFrame' ? 'xfrm' : shape.name.localName === 'grpSp' ? 'grpSpPr' : 'spPr';
  const existing = firstChild(shape, expected);
  if (existing) return existing;
  const namespace = expected === 'xfrm' ? profile.presentationml : profile.presentationml;
  const created = ooxmlElement(ooxmlName('p', expected, namespace));
  shape.children.push(created);
  return created;
}

type FillColor = { color?:string; transparency?:number; scheme?:string; kind?:string };
type RelativeRectangle = { l?:number; t?:number; r?:number; b?:number };
type ColorStop = FillColor & {position:number};
type ShapePaint = FillColor & {
  angle?: number; scaled?:boolean; flip?:string; rotateWithShape?:boolean;
  stops?:readonly ColorStop[]; path?:{type?:string; bounds?: RelativeRectangle}; tileBounds?:RelativeRectangle;
  preset?:string; foreground?:FillColor; background?:FillColor;
};
function setSolidFill(container: OoxmlXmlElement, fill: FillColor | null, profile: Pick<PresentationNamespaces, 'drawingml' | 'presentationml' | 'relationshipAttributes'>) {
  const replacement = fill === null || fill.kind === 'none'
    ? ooxmlElement(ooxmlName('a', 'noFill', profile.drawingml))
    : solidFillElement(fill.scheme ? '#000000' : validateColor(fill.color), fill.transparency, profile, fill.scheme);
  setPaintElement(container, replacement);
}

const fillNames = ['noFill', 'solidFill', 'gradFill', 'blipFill', 'pattFill', 'grpFill'];
export function setPaintElement(container: OoxmlXmlElement, replacement: OoxmlXmlElement) {
  const previous = container.children.findIndex(child => child.kind === 'element' && fillNames.includes(child.name.localName));
  if (previous >= 0) {
    removeFillChildren(container);
    container.children.splice(previous, 0, replacement);
    return;
  }
  // Geometry precedes fill commands. Outline properties in turn follow the fill.
  insertBeforeNamedChildren(container, replacement, [
    'ln', 'effectLst', 'effectDag', 'scene3d', 'sp3d', 'extLst',
    'prstDash', 'custDash', 'round', 'bevel', 'miter', 'headEnd', 'tailEnd',
  ]);
}

export function setShapePaint(container: OoxmlXmlElement, fill: ShapePaint | null, profile: Pick<PresentationNamespaces, 'drawingml' | 'presentationml' | 'relationshipAttributes'>) {
  const node = (name: string, attributes = {}, children: OoxmlXmlNode[] = []) => ooxmlElement(ooxmlName('a', name, profile.drawingml),
    Object.entries(attributes).map(([key, value]) => ({ name: ooxmlName('', key, ''), value: String(value) })), children);
  const color = (item: FillColor | undefined) => itemAt(solidFillElement(validateColor(item?.color), item?.transparency, profile).children, 0);
  if (fill?.kind === 'gradient') {
    if (!isList(fill.stops) || fill.stops.length < 2 || fill.stops.length > 256) {
      throw new TypeError('PPTX gradient requires 2 to 256 color stops');
    }
    const strict = profile.drawingml === OOXML_NAMESPACE.strictDrawingml;
    const relativeRectangle = (name: string, bounds: RelativeRectangle) => node(name, Object.fromEntries(
      (['l', 't', 'r', 'b'] as const).flatMap(key => {
        if (bounds[key] === undefined) return [];
        const offset = Math.round(finite(bounds[key], key) * 1000);
        if (offset < -2_147_483_648 || offset > 2_147_483_647) throw new RangeError('DrawingML rectangle offset is outside ST_Percentage');
        return [[key, strict ? offset / 1000 + '%' : offset]];
      }),
    ));
    const stops = fill.stops.map((item: ColorStop) => ({
      item, position: Math.round(percentageNumber(item.position, 'position') * 1000),
    })).sort((a, b) => a.position - b.position);
    const children = [
      node('gsLst', {}, stops.map(({ item, position }) => node('gs', {
        pos: strict ? Math.round(position / 10) / 100 + '%' : position,
      }, [color(item)]))),
    ];
    if (fill.path) {
      const type = fill.path.type;
      if (type !== undefined && !['circle', 'rect', 'shape'].includes(type)) throw new TypeError('Unknown DrawingML path gradient');
      children.push(node('path', type === undefined ? {} : { path: type },
        fill.path.bounds ? [relativeRectangle('fillToRect', fill.path.bounds)] : []));
    } else {
      const angle = finite(fill.angle ?? 0, 'angle');
      const nativeAngle = (Math.round(angle * 60_000) % 21_600_000 + 21_600_000) % 21_600_000;
      children.push(node('lin', { ang: nativeAngle, scaled: fill.scaled === true ? 1 : 0 }));
    }
    if (fill.tileBounds) children.push(relativeRectangle('tileRect', fill.tileBounds));
    const { flip } = fill;
    if (flip !== undefined && !['none', 'x', 'y', 'xy'].includes(flip)) throw new TypeError('Unknown DrawingML gradient tile flip');
    setPaintElement(container, node('gradFill', {
      rotWithShape: fill.rotateWithShape === false ? 0 : 1, ...(flip === undefined ? {} : { flip }),
    }, children));
  } else if (fill?.kind === 'pattern') {
    const preset = nonemptyString(fill.preset, 'pattern preset');
    if (!/^(?:pct(?:5|10|20|25|30|40|50|60|70|75|80|90)|(?:lt|dk|nar)(?:Horz|Vert)|(?:lt|dk|wd)(?:Up|Dn)Diag|horz|vert|cross|diagCross|upDiag|dnDiag|dashHorz|dashVert|dashUpDiag|dashDnDiag|smCheck|lgCheck|smGrid|lgGrid|dotGrid|smConfetti|lgConfetti|horzBrick|diagBrick|solidDmnd|openDmnd|dotDmnd|plaid|sphere|weave|divot|shingle|wave|trellis|zigZag)$/u.test(preset)) {
      throw new TypeError('Unknown DrawingML fill pattern');
    }
    setPaintElement(container, node('pattFill', { prst: preset }, [
      node('fgClr', {}, [color(fill.foreground)]), node('bgClr', {}, [color(fill.background)]),
    ]));
  } else if (fill?.kind === 'group') {
    setPaintElement(container, node('grpFill'));
  } else {
    setSolidFill(container, fill, profile);
  }
}

function solidFillElement(color: string, transparency: number | undefined, profile: Pick<PresentationNamespaces, 'drawingml' | 'presentationml' | 'relationshipAttributes'>, scheme?: string) {
  if (scheme !== undefined && !/^(?:(?:bg|dk|lt|tx)[12]|accent[1-6]|hlink|folHlink|phClr)$/u.test(scheme)) {
    throw new TypeError('Invalid DrawingML theme color');
  }
  const srgbChildren: OoxmlXmlElement[] = [];
  if (transparency !== undefined) {
    const value = 100 - percentageNumber(transparency, 'transparency');
    const opacity = profile.drawingml === OOXML_NAMESPACE.strictDrawingml
      ? Math.round(value * 100) / 100 + '%' : String(Math.round(value * 1000));
    srgbChildren.push(ooxmlElement(ooxmlName('a', 'alpha', profile.drawingml), [
      { name: ooxmlName('', 'val', ''), value: opacity },
    ]));
  }
  return ooxmlElement(ooxmlName('a', 'solidFill', profile.drawingml), [], [
    ooxmlElement(ooxmlName('a', scheme ? 'schemeClr' : 'srgbClr', profile.drawingml),
      [{ name: ooxmlName('', 'val', ''), value: scheme ?? color.slice(1) }], srgbChildren),
  ]);
}

function setLine(shapeProperties: OoxmlXmlElement | undefined, line: PresentationEdit['line'], profile: Pick<PresentationNamespaces, 'drawingml' | 'presentationml' | 'relationshipAttributes'>) {
  const existing = firstChild(shapeProperties, 'ln');
  if (line === undefined || !shapeProperties) throw new TypeError('Missing PPTX shape outline');
  if (line === null) {
    if (existing) removeNode(shapeProperties, existing);
    return;
  }
  const target = existing ?? ooxmlElement(ooxmlName('a', 'ln', profile.drawingml));
  if (!existing) {
    setOoxmlAttribute(target, ooxmlName('xmlns', 'a', OOXML_NAMESPACE.xmlns), profile.drawingml);
    insertBeforeNamedChildren(shapeProperties, target, ['effectLst', 'effectDag', 'scene3d', 'sp3d', 'extLst']);
  }
  if (line.width !== undefined) setOoxmlAttribute(target, ooxmlName('', 'w', ''), String(Math.round(nonnegativeFinite(line.width, 'line.width') * 12_700)));
  if (line.kind === 'none' || line.color !== undefined) setSolidFill(target, line, profile);
  if (line.dash !== undefined) {
    let dash = firstChild(target, 'prstDash');
    if (!dash) {
      dash = ooxmlElement(ooxmlName('a', 'prstDash', profile.drawingml));
      const custom = firstChild(target, 'custDash');
      if (custom) target.children.splice(target.children.indexOf(custom), 1, dash);
      else insertBeforeNamedChildren(target, dash, ['round', 'bevel', 'miter', 'headEnd', 'tailEnd', 'extLst']);
    }
    setOoxmlAttribute(dash, ooxmlName('', 'val', ''), nonemptyString(line.dash, 'line.dash'));
  }
  if (line.join !== undefined) {
    if (!['round','bevel','miter'].includes(line.join)) throw new RangeError('Invalid outline join');
    for (const key of ['round','bevel','miter']) {
      const old = firstChild(target,key);
      if (old && key !== line.join) removeNode(target,old);
    }
    if (!firstChild(target,line.join)) {
      const join = ooxmlElement(ooxmlName('a',line.join,profile.drawingml));
      if (line.join === 'miter' && line.miterLimit !== undefined) {
        setOoxmlAttribute(join,ooxmlName('','lim',''),String(Math.round(nonnegativeFinite(line.miterLimit,'miterLimit')*1000)));
      }
      insertBeforeNamedChildren(target,join,['headEnd','tailEnd','extLst']);
    }
  }
  for (const key of ['headEnd','tailEnd'] as const) {
    const end = line[key];
    if (!end) continue;
    let marker = firstChild(target,key);
    if (!marker) {
      marker = ooxmlElement(ooxmlName('a',key,profile.drawingml));
      insertBeforeNamedChildren(target,marker,key === 'headEnd' ? ['tailEnd','extLst'] : ['extLst']);
    }
    for (const [field,value,implicit] of [['type',end.type,'none'],['w',end.width,'med'],['len',end.length,'med']] as const) {
      if (value !== undefined && (attribute(marker,field) ?? implicit) !== value) {
        setOoxmlAttribute(marker,ooxmlName('',field,''),value);
      }
    }
  }
}

function removeFillChildren(container: OoxmlXmlElement) {
  container.children = container.children.filter((child) => child.kind !== 'element' || !fillNames.includes(child.name.localName));
}

function replaceOrderedChildren(container: OoxmlXmlElement, names: readonly string[], replacement: OoxmlXmlNode, afterName: string) {
  const indexes = container.children.flatMap((child, index: number) => child.kind === 'element' && names.includes(child.name.localName) ? [index] : []);
  const insertion = indexes[0] ?? Math.max(0, container.children.findIndex((child) => child.kind === 'element' && child.name.localName === afterName) + 1);
  container.children = container.children.filter((child) => child.kind !== 'element' || !names.includes(child.name.localName));
  container.children.splice(Math.min(insertion, container.children.length), 0, replacement);
}

function replaceString(value: string, search: string, replacement: string, command: PresentationEdit) {
  const matchCase = command.matchCase === true;
  const all = command.all !== false;
  const source = matchCase ? value : value.toLocaleLowerCase('und');
  const needle = matchCase ? search : search.toLocaleLowerCase('und');
  let offset = 0;
  let output = '';
  let count = 0;
  while (offset <= value.length) {
    const found = source.indexOf(needle, offset);
    if (found < 0) break;
    output += value.slice(offset, found) + replacement;
    offset = found + search.length;
    count += 1;
    if (!all) break;
  }
  return { count, value: count === 0 ? value : output + value.slice(offset) };
}

function distributeText(elements: OoxmlXmlElement[], value: string, originalValues: readonly string[]) {
  if (elements.length === 0) return;
  let offset = 0;
  for (let index = 0; index < elements.length; index += 1) {
    const take = index === elements.length - 1 ? value.length - offset : Math.min((originalValues[index] ?? '').length, value.length - offset);
    setElementText(itemAt(elements, index), value.slice(offset, offset + Math.max(0, take)));
    offset += Math.max(0, take);
  }
}

export function replaceTextBodyCharacters(body: Pick<OoxmlXmlElement, 'children'>, paragraphs: PresentationEdit['paragraphs']) {
  const source = elementChildren(body, 'p');
  if (!paragraphs || source.length !== paragraphs.length) throw new Error('PPTX paragraph structure has changed');
  for (const [index, paragraph] of source.entries()) {
    const nodes = elementChildren(paragraph).filter((node: OoxmlXmlElement) => ['r', 'br', 'fld'].includes(node.name.localName));
    const runs = paragraphs[index]?.runs.filter(run => !run.math) ?? [];
    if (nodes.length !== runs.length) throw new Error('PPTX run structure has changed');
    for (const [runIndex, node] of nodes.entries()) {
      const value = firstChild(node, 't');
      if (node.name.localName !== 'r' || !value || elementText(value) === runs[runIndex]?.text) continue;
      const run = runs[runIndex];
      if (run) setElementText(value, run.text);
    }
  }
}

function setElementText(element: OoxmlXmlElement, value: string): void {
  element.children = element.children.filter(({ kind }) => kind !== 'text' && kind !== 'cdata');
  element.children.unshift({ kind: 'text', value });
  const drawingText = element.name.localName === 't'
    && ([OOXML_NAMESPACE.drawingml, OOXML_NAMESPACE.strictDrawingml] as readonly string[]).includes(element.name.namespaceUri);
  const chartText = ([OOXML_NAMESPACE.chart, OOXML_NAMESPACE.strictChart] as readonly string[]).includes(element.name.namespaceUri);
  setOoxmlAttribute(element, ooxmlName('xml', 'space', OOXML_NAMESPACE.xml),
    !drawingText && !chartText && (value.startsWith(' ') || value.endsWith(' ')) ? 'preserve' : undefined);
}

function validateParagraphs(value: PresentationEdit['paragraphs']) {
  if (!isList(value) || value.length === 0) throw new TypeError('PPTX paragraphs must be a non-empty array');
  return value.map((paragraph:EditParagraph, paragraphIndex) => {
    if (!paragraph || typeof paragraph !== 'object' || isList(paragraph)) throw new TypeError(`PPTX paragraph ${paragraphIndex} must be an object`);
    if (!isList(paragraph.runs)) throw new TypeError(`PPTX paragraph ${paragraphIndex} runs must be an array`);
    const runs = paragraph.runs.map((run: EditParagraph['runs'][number], runIndex: number) => {
      if (!run || typeof run !== 'object' || isList(run)) throw new TypeError(`PPTX run ${paragraphIndex}:${runIndex} must be an object`);
      const validated = { ...run, text: string(run.text, `paragraphs[${paragraphIndex}].runs[${runIndex}].text`) };
      if (validated.action !== undefined && validated.action !== null) {
        const action = nonemptyString(validated.action, `paragraphs[${paragraphIndex}].runs[${runIndex}].action`);
        if (!SAFE_PPTX_TEXT_ACTIONS.has(action)) throw new TypeError(`Unsupported or unsafe PPTX text action: ${action}`);
      }
      if (validated.tooltip !== undefined && validated.tooltip !== null
        && string(validated.tooltip, `paragraphs[${paragraphIndex}].runs[${runIndex}].tooltip`).length > 255) {
        throw new RangeError('PPTX text hyperlink tooltip cannot exceed 255 characters');
      }
      return validated;
    });
    for (const field of ['eastAsianLineBreak', 'latinLineBreak', 'hangingPunctuation'] as const) {
      if (paragraph[field] !== undefined) requiredBoolean(paragraph[field], `paragraph ${field}`);
    }
    let tabStops: { alignment?: string; position?: number }[] | undefined;
    if (paragraph.tabStops !== undefined) {
      if (!isList(paragraph.tabStops)) throw new TypeError(`PPTX paragraph ${paragraphIndex} tab stops must be an array`);
      if (paragraph.tabStops.length > 32) throw new RangeError(`PPTX paragraph ${paragraphIndex} cannot contain more than 32 tab stops`);
      tabStops = paragraph.tabStops.map((tab: {position?:number;alignment?:string}, tabIndex: number) => {
        if (!tab || typeof tab !== 'object' || isList(tab)) throw new TypeError(`PPTX paragraph ${paragraphIndex} tab stop ${tabIndex} must be an object`);
        const alignment = tab.alignment;
        if (alignment !== undefined && !['left', 'center', 'right', 'decimal'].includes(alignment)) {
          throw new TypeError(`Unsupported PPTX paragraph tab alignment: ${alignment}`);
        }
        if (tab.position !== undefined) textCoordinate32(tab.position, `paragraph ${paragraphIndex} tab stop ${tabIndex} position`);
        return {
          ...(tab.position === undefined ? {} : { position: tab.position }),
          ...(alignment === undefined ? {} : { alignment }),
        };
      });
    }
    return { ...paragraph, ...(tabStops === undefined ? {} : { tabStops }), runs };
  });
}

function validateBounds(value: PresentationEdit['bounds'], flatLine = false) {
  if (!value || typeof value !== 'object' || isList(value)) throw new TypeError('PPTX bounds must be an object');
  const extent = flatLine ? nonnegativeInteger : positiveSafeInteger;
  const bounds = {
    x: safeInteger(value.x, 'bounds.x'), y: safeInteger(value.y, 'bounds.y'),
    width: extent(value.width, 'bounds.width'), height: extent(value.height, 'bounds.height'),
  };
  if (flatLine && !bounds.width && !bounds.height) throw new RangeError('A PPTX line must have a nonzero extent');
  return Object.freeze(bounds);
}

function allocateSlideId(slides: readonly { id: string }[], retired: readonly string[] = [], preferred?: string) {
  return allocatePptxNativeId([...slides.map(({ id }) => id), ...retired], 256, PPTX_MAX_SLIDE_ID, preferred);
}

function allocateShapeId(slideRoot: OoxmlXmlElement | undefined, preferred: string | undefined = undefined) {
  const ids = allShapeNodes(slideRoot).map(shapeIdentity);
  ids.push('1');
  if (slideRoot) ids.push(...readPptxRetiredIds(slideRoot, 1, PPTX_MAX_SHAPE_ID));
  return allocatePptxNativeId(ids, 1, PPTX_MAX_SHAPE_ID, preferred);
}

function allocateRelationshipId(relationships: readonly { id: string }[]) {
  const ids = new Set(relationships.map(({ id }) => id));
  let candidate = 1;
  while (ids.has(`rId${candidate}`)) candidate += 1;
  return `rId${candidate}`;
}

function allocateSiblingPart(entries: OoxmlArchiveEntries, sourcePart: string, stem: string) {
  return allocatePart(entries, path.posix.dirname(sourcePart), stem, path.posix.extname(sourcePart) || '.xml');
}

function allocatePart(entries: Pick<OoxmlArchiveEntries, "has">, directory: string, stem: string, extension: string) {
  let candidate = 1;
  while (entries.has(path.posix.join(directory, `${stem}${candidate}${extension}`))) candidate += 1;
  return path.posix.join(directory, `${stem}${candidate}${extension}`);
}

function relationshipPart(sourcePart: string) {
  return path.posix.join(path.posix.dirname(sourcePart), '_rels', `${path.posix.basename(sourcePart)}.rels`);
}

function relativeTarget(sourcePart: string, targetPart: string): string {
  return path.posix.relative(path.posix.dirname(sourcePart), targetPart) || path.posix.basename(targetPart);
}

function deletePart(entries: Map<string, Uint8Array>, partPath: string) {
  entries.delete(partPath);
  entries.delete(relationshipPart(partPath));
}

function insertionPosition(value: number | string | undefined, length: number): number {
  const position = value ?? length;
  if (typeof position !== 'number' || !Number.isSafeInteger(position) || position < 0 || position > length) throw new TypeError(`PPTX slide insertion position must be between 0 and ${length}: ${position}`);
  return position;
}

function existingPosition(value: number | string | undefined, length: number): number {
  if (typeof value !== 'number' || !Number.isSafeInteger(value) || value < 0 || value >= length) throw new TypeError(`PPTX slide position must be between 0 and ${length - 1}: ${value}`);
  return value;
}

function insertElementAt(container: OoxmlXmlElement, localName: string, position: number, element: OoxmlXmlElement) {
  const elements = elementChildren(container, localName);
  const target = elements[position];
  if (!target) {
    const last = elements.at(-1);
    const index = last ? container.children.indexOf(last) + 1 : container.children.length;
    container.children.splice(index, 0, element);
  } else {
    container.children.splice(container.children.indexOf(target), 0, element);
  }
}

function insertBeforeNamedChildren(container: OoxmlXmlElement, element: OoxmlXmlElement, followingNames: string[]) {
  const index = container.children.findIndex((child) => child.kind === 'element' && followingNames.includes(child.name.localName));
  container.children.splice(index < 0 ? container.children.length : index, 0, element);
}

function ensureChild(parent: OoxmlXmlElement, localName: string, prefix: string, namespaceUri: string) {
  const existing = firstChild(parent, localName);
  if (existing) return existing;
  const child = ooxmlElement(ooxmlName(prefix, localName, namespaceUri));
  parent.children.push(child);
  return child;
}

function findParent(rootNode: OoxmlXmlNode | OoxmlXmlDocument | undefined, target: OoxmlXmlNode | undefined): OoxmlXmlElement | undefined {
  if (!rootNode || !('children' in rootNode) || !target) return undefined;
  for (const child of rootNode.children) {
    if (child === target && rootNode.kind === 'element') return rootNode;
    if (child.kind === 'element') {
      const parent = findParent(child, target);
      if (parent) return parent;
    }
  }
  return undefined;
}

function removeNode(parent: OoxmlXmlElement | undefined, target: OoxmlXmlNode | undefined) {
  if (!parent || !target) return;
  const index = parent.children.indexOf(target);
  if (index >= 0) parent.children.splice(index, 1);
}

function root(document: OoxmlXmlDocument) {
  const element = document.children.find(node => node.kind === 'element');
  if (!element) throw new Error('PPTX XML part is missing its document element');
  return element;
}

function elementChildren(node: Pick<OoxmlXmlElement, 'children'> | undefined, localName?: string) {
  const children = node?.children?.filter((child): child is OoxmlXmlElement => child.kind === 'element') ?? [];
  return localName ? children.filter(({ name }) => name.localName === localName) : children;
}

function elementChildrenInNamespace(node: OoxmlXmlElement | undefined, localName: string | undefined, namespaceUri: string) {
  return elementChildren(node, localName).filter(({ name }) => name.namespaceUri === namespaceUri);
}

function firstChildInNamespace(node: OoxmlXmlElement | undefined, localName: string, namespaceUri: string) {
  return elementChildrenInNamespace(node, localName, namespaceUri)[0];
}

function firstChild(node: OoxmlXmlElement | undefined, localName: string | undefined) {
  return elementChildren(node, localName)[0];
}

function allDescendants(node: OoxmlXmlElement | undefined): OoxmlXmlElement[] {
  return elementChildren(node).flatMap((child) => [child, ...allDescendants(child)]);
}

export function referencedPptxRelationshipIds(rootNode: OoxmlXmlElement) {
  const ids = new Set<string>();
  for (const element of [rootNode, ...allDescendants(rootNode)]) {
    for (const item of element.attributes ?? []) {
      if ((item.name.localName === 'id' || item.name.localName === 'embed' || item.name.localName === 'link')
        && item.name.namespaceUri.includes('/relationships')) ids.add(item.value);
    }
  }
  return ids;
}

export function powerpoint2010Media(picture: OoxmlXmlElement) {
  return allDescendants(picture)
    .find((element: OoxmlXmlElement) => element.name.localName === 'media'
      && element.name.namespaceUri === OOXML_NAMESPACE.powerpoint2010);
}

function descendants(node: OoxmlXmlElement | undefined, localName: string) {
  return allDescendants(node).filter(({ name }) => name.localName === localName);
}

function firstDescendant(node: OoxmlXmlElement | undefined, localName: string): OoxmlXmlElement | undefined {
  return allDescendants(node).find(({ name }) => name.localName === localName);
}

function attribute(node: OoxmlXmlElement | undefined, localName: string | undefined) {
  return node?.attributes.find(({ name }) => name.localName === localName)?.value;
}

function elementText(node: OoxmlXmlElement | undefined): string {
  if (!node) return '';
  return node.children.map((child) => child.kind === 'text' || child.kind === 'cdata' ? child.value : child.kind === 'element' ? elementText(child) : '').join('');
}

function paragraphAlignment(value: string | undefined) {
  const codes: Record<string,string> = { left: 'l', center: 'ctr', right: 'r', justify: 'just', 'justify-low': 'justLow', distributed: 'dist', 'thai-distributed': 'thaiDist' };
  const code = value && Object.hasOwn(codes, value) ? codes[value] : undefined;
  if (!code) throw new TypeError(`PPTX paragraph alignment is invalid: ${value}`);
  return code;
}

function validateColor(value: string | undefined) {
  const color = nonemptyString(value, 'color').toUpperCase();
  if (!/^#[0-9A-F]{6}$/u.test(color)) throw new TypeError(`PPTX color must be #RRGGBB: ${value}`);
  return color;
}

function validatedId(value: unknown, name: string) {
  const id = nonemptyString(String(value), name);
  if (!/^[A-Za-z0-9_.:-]+$/u.test(id)) throw new TypeError(`PPTX ${name} is invalid: ${id}`);
  return id;
}

function nonemptyString(value: string | undefined, name: string) {
  const result = string(value, name);
  if (!result) throw new TypeError(`PPTX ${name} must not be empty`);
  return result;
}

function string(value: unknown, name: string | undefined) {
  if (typeof value !== 'string') throw new TypeError(`PPTX ${name} must be a string`);
  return value;
}

function safeInteger(value: number | undefined, name: string) {
  if (typeof value !== 'number' || !Number.isSafeInteger(value)) throw new TypeError(`PPTX ${name} must be a safe integer`);
  return value;
}

function positiveSafeInteger(value: number | undefined, name: string) {
  const result = safeInteger(value, name);
  if (result <= 0) throw new TypeError(`PPTX ${name} must be positive`);
  return result;
}

function nonnegativeInteger(value: number | undefined, name: string) {
  const result = safeInteger(value, name);
  if (result < 0) throw new TypeError(`PPTX ${name} must be nonnegative`);
  return result;
}

function finite(value: unknown, name: string) {
  if (typeof value !== 'number' || !Number.isFinite(value)) throw new TypeError(`PPTX ${name} must be finite`);
  return value;
}

function textCoordinate32(value: unknown, name: string) {
  const emu = Math.round(finite(value, name) * 12_700);
  if (emu < -2_147_483_648 || emu > 2_147_483_647) throw new RangeError(`PPTX ${name} must fit ST_Coordinate32`);
  return emu;
}

function positiveFinite(value: unknown, name: string) {
  const result = finite(value, name);
  if (result <= 0) throw new TypeError(`PPTX ${name} must be positive`);
  return result;
}

function nonnegativeFinite(value: unknown, name: string) {
  const result = finite(value, name);
  if (result < 0) throw new TypeError(`PPTX ${name} must be nonnegative`);
  return result;
}

function percentageNumber(value: unknown, name: string) {
  const result = finite(value, name);
  if (result < 0 || result > 100) throw new TypeError(`PPTX ${name} must be between 0 and 100`);
  return result;
}

function requiredBoolean(value: boolean | undefined, name: string): boolean {
  if (typeof value !== 'boolean') throw new TypeError(`PPTX ${name} must be a boolean`);
  return value;
}

function xmlToken(value: string, name: string) {
  const result = nonemptyString(value, name);
  if (!/^[A-Za-z][A-Za-z0-9_.-]*$/u.test(result)) throw new TypeError(`PPTX ${name} must be an XML token`);
  return result;
}

export { slideEditContext, requiredSlide, requiredShape, drawingLockContext, setShapeLocks, directShapeIdentity, shapeLockEnabled, assertShapeUnlocked, explicitShapeTransform, assertShapeTransformUnlocked, selectedTopLevelShapes, assertShapeArrangementUnlocked, projectedArrangementBounds, allShapeNodes, shapeIdentity, placeholderType, ensureTextBody, createTextBody, replaceTextBodyParagraphs, paragraphElement, textCharacterPropertiesElement, tabStopListElement, highlightElement, runHyperlinkElement, textSpacingElement, bulletElement, textElement, ensureTransform, transformElement, ensureShapeProperties, setSolidFill, solidFillElement, setLine, removeFillChildren, replaceOrderedChildren, replaceString, distributeText, setElementText, validateParagraphs, validateBounds, allocateSlideId, allocateShapeId, allocateRelationshipId, allocateSiblingPart, allocatePart, relationshipPart, relativeTarget, deletePart, insertionPosition, existingPosition, insertElementAt, insertBeforeNamedChildren, ensureChild, findParent, removeNode, root, elementChildren, elementChildrenInNamespace, firstChildInNamespace, firstChild, allDescendants, descendants, firstDescendant, attribute, elementText, paragraphAlignment, validateColor, validatedId, nonemptyString, string, safeInteger, positiveSafeInteger, nonnegativeInteger, finite, textCoordinate32, positiveFinite, nonnegativeFinite, percentageNumber, requiredBoolean, xmlToken };
