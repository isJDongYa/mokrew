// @ts-nocheck
// Ported from Echo Ink Studio echoink.growth.document.pptx/src/pptxRuntime/presentation/editorPresentationSettings.mjs
import * as path from 'node:path';
import { readArchiveText, writeArchiveText } from '@mokrew/document/opc/opc/package';
import { OOXML_NAMESPACE } from '@mokrew/document/opc/ooxml/namespaces';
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
import { SLIDE_CONTENT_TYPE, NOTES_CONTENT_TYPE, COMMENTS_CONTENT_TYPE, COMMENT_AUTHORS_CONTENT_TYPE, LEGACY_COMMENT_PRESENCE_EXTENSION_URI, CHART_CONTENT_TYPE, IMAGE_FORMATS, VIDEO_FORMATS, AUDIO_FORMATS, SLIDE_SIZE_TYPES, CATEGORY_VALUE_CHARTS, INSERTABLE_PRESET_SHAPES, INSERTABLE_CONNECTOR_PRESETS, BASIC_ENTRANCE_ANIMATIONS, ANIMATION_TRIGGER_NODE_TYPES, SAFE_PPTX_TEXT_ACTIONS, PPTX_RELATIVE_SHAPE_ACTIONS, SECTION_EXTENSION_URI, MEDIA_EXTENSION_URI, MEDIA_RELATIONSHIP_TYPE } from './editorConstants.js';
import { slideEditContext, requiredSlide, requiredShape, drawingLockContext, setShapeLocks, directShapeIdentity, shapeLockEnabled, assertShapeUnlocked, explicitShapeTransform, assertShapeTransformUnlocked, selectedTopLevelShapes, assertShapeArrangementUnlocked, projectedArrangementBounds, allShapeNodes, shapeIdentity, placeholderType, ensureTextBody, createTextBody, replaceTextBodyParagraphs, paragraphElement, textCharacterPropertiesElement, tabStopListElement, highlightElement, runHyperlinkElement, textSpacingElement, bulletElement, textElement, ensureTransform, transformElement, ensureShapeProperties, setSolidFill, solidFillElement, setLine, removeFillChildren, replaceOrderedChildren, replaceString, distributeText, setElementText, validateParagraphs, validateBounds, allocateSlideId, allocateShapeId, allocateRelationshipId, allocateSiblingPart, allocatePart, relationshipPart, relativeTarget, deletePart, insertionPosition, existingPosition, insertElementAt, insertBeforeNamedChildren, ensureChild, findParent, removeNode, root, elementChildren, elementChildrenInNamespace, firstChildInNamespace, firstChild, allDescendants, descendants, firstDescendant, attribute, elementText, paragraphAlignment, validateColor, validatedId, nonemptyString, string, safeInteger, positiveSafeInteger, nonnegativeInteger, finite, textCoordinate32, positiveFinite, nonnegativeFinite, percentageNumber, requiredBoolean, xmlToken } from './editorXmlSupport.js';
export function applyPptxSlideSizeEdit(entries, command) {
  const inspection = inspectPptxPackage(entries);
  const document = parseOoxmlXml(readArchiveText(entries, inspection.parts.presentation), inspection.parts.presentation);
  const presentation = root(document);
  const width = positiveSafeInteger(command.width, 'width');
  const height = positiveSafeInteger(command.height, 'height');
  const type = command.type ?? 'custom';
  if (!SLIDE_SIZE_TYPES.has(type)) throw new TypeError(`PPTX slide size type is invalid: ${type}`);
  const slideSize = firstChild(presentation, 'sldSz')
    ?? ooxmlElement(ooxmlName(presentation.name.prefix || 'p', 'sldSz', inspection.profile.presentationml));
  if (!firstChild(presentation, 'sldSz')) insertBeforeNamedChildren(presentation, slideSize, ['notesSz', 'smartTags', 'embeddedFontLst', 'custShowLst', 'photoAlbum', 'custDataLst', 'kinsoku', 'defaultTextStyle', 'modifyVerifier', 'extLst']);
  setOoxmlAttribute(slideSize, ooxmlName('', 'cx', ''), String(width));
  setOoxmlAttribute(slideSize, ooxmlName('', 'cy', ''), String(height));
  setOoxmlAttribute(slideSize, ooxmlName('', 'type', ''), type);
  writeArchiveText(entries, inspection.parts.presentation, serializeOoxmlXml(document));
}

export function applyPptxShowPropertiesEdit(entries, command) {
  const inspection = inspectPptxPackage(entries);
  const presentationPart = inspection.parts.presentation;
  const main = parseOoxmlXml(readArchiveText(entries, presentationPart), presentationPart);
  const presentation = root(main);
  const profile = inspection.profile;
  const existing = inspection.parts.presentationProperties;
  const preferredPath = path.posix.join(path.posix.dirname(presentationPart), 'presProps.xml');
  const partPath = existing?.partPath
    ?? (entries.has(preferredPath) ? allocateSiblingPart(entries, presentationPart, 'presProps') : preferredPath);
  const document = existing ? parseOoxmlXml(readArchiveText(entries, partPath), partPath)
    : parseOoxmlXml(`<p:presentationPr xmlns:p="${profile.presentationml}"/>`, partPath);
  const settings = root(document);
  const legacy = firstChildInNamespace(presentation, 'showPr', profile.presentationml);
  const mode = nonemptyString(command.mode, 'mode');
  if (!['present', 'browse', 'kiosk'].includes(mode)) throw new TypeError(`PPTX show mode is invalid: ${mode}`);
  const selection = validateShowSelection(command.selection, inspection, presentation);
  let show = firstChildInNamespace(settings, 'showPr', profile.presentationml);
  if (!show) {
    show = legacy ? cloneOoxmlNode(legacy) : ooxmlElement(ooxmlName(settings.name.prefix, 'showPr', profile.presentationml));
    if (legacy) for (const item of presentation.attributes) {
      if (item.name.namespaceUri === OOXML_NAMESPACE.xmlns
        && !show.attributes.some(({ name }) => name.namespaceUri === item.name.namespaceUri && name.localName === item.name.localName)) {
        show.attributes.push(item);
      }
    }
    insertBeforeNamedChildren(settings, show, ['clrMru', 'extLst']);
  }
  setOoxmlAttribute(show, ooxmlName('', 'loop', ''), requiredBoolean(command.loop, 'loop') ? '1' : '0');
  setOoxmlAttribute(show, ooxmlName('', 'showNarration', ''), requiredBoolean(command.showNarration, 'showNarration') ? '1' : '0');
  setOoxmlAttribute(show, ooxmlName('', 'showAnimation', ''), requiredBoolean(command.showAnimation, 'showAnimation') ? '1' : '0');
  setOoxmlAttribute(show, ooxmlName('', 'useTimings', ''), requiredBoolean(command.useTimings, 'useTimings') ? '1' : '0');
  show.children = show.children.filter((child) => child.kind !== 'element'
    || child.name.namespaceUri !== profile.presentationml
    || !['present', 'browse', 'kiosk', 'sldAll', 'sldRg', 'custShow'].includes(child.name.localName));
  const modeAttributes = [];
  if (mode === 'browse') modeAttributes.push({
    name: ooxmlName('', 'showScrollbar', ''),
    value: requiredBoolean(command.showScrollbar, 'showScrollbar') ? '1' : '0',
  });
  if (mode === 'kiosk') modeAttributes.push({
    name: ooxmlName('', 'restart', ''),
    value: String(nonnegativeInteger(command.restartMilliseconds, 'restartMilliseconds')),
  });
  const prefix = show.name.prefix;
  const modeElement = ooxmlElement(ooxmlName(prefix, mode, profile.presentationml), modeAttributes);
  const selectionElement = showSelectionElement(selection, profile, prefix);
  insertBeforeNamedChildren(show, modeElement, ['sldAll', 'sldRg', 'custShow', 'penClr', 'extLst']);
  insertBeforeNamedChildren(show, selectionElement, ['penClr', 'extLst']);
  if (command.penColor !== undefined) {
    const penColor = validateColor(command.penColor);
    let pen = firstChildInNamespace(show, 'penClr', profile.presentationml);
    if (!pen) {
      pen = ooxmlElement(ooxmlName(prefix, 'penClr', profile.presentationml));
      insertBeforeNamedChildren(show, pen, ['extLst']);
    }
    pen.children = pen.children.filter((child) => child.kind !== 'element');
    pen.children.push(ooxmlElement(ooxmlName('a', 'srgbClr', profile.drawingml), [
      { name: ooxmlName('xmlns', 'a', OOXML_NAMESPACE.xmlns), value: profile.drawingml },
      { name: ooxmlName('', 'val', ''), value: penColor.slice(1) },
    ]));
  }
  writeArchiveText(entries, partPath, serializeOoxmlXml(document));
  if (legacy) {
    removeNode(presentation, legacy);
    writeArchiveText(entries, presentationPart, serializeOoxmlXml(main));
  }
  if (!existing) {
    updateOoxmlContentTypes(entries, { overrides: { [partPath]: 'application/vnd.openxmlformats-officedocument.presentationml.presProps+xml' } });
    const relationships = pptxRelationshipsFor(inspection.packageModel, presentationPart);
    updateOoxmlRelationships(entries, presentationPart, { upsert: [{
      id: allocateRelationshipId(relationships), type: `${profile.documentRelationships}/presProps`,
      target: relativeTarget(presentationPart, partPath), targetMode: 'Internal',
    }] });
  }
}

export function applyPptxShowOrganizationEdit(entries, command) {
  const inspection = inspectPptxPackage(entries);
  const document = parseOoxmlXml(readArchiveText(entries, inspection.parts.presentation), inspection.parts.presentation);
  const presentation = root(document);
  if (['presentation.addCustomShow', 'presentation.updateCustomShow', 'presentation.deleteCustomShow'].includes(command.kind)) {
    editCustomShows(entries, presentation, inspection, command);
  } else if (['presentation.addSection', 'presentation.updateSection', 'presentation.deleteSection'].includes(command.kind)) {
    editPresentationSections(presentation, inspection, command);
  } else if (command.kind === 'presentation.writeSectionRoster') {
    writeSectionRoster(presentation, inspection, command.sections);
  } else {
    throw new TypeError(`Unsupported PPTX show organization command: ${command.kind}`);
  }
  writeArchiveText(entries, inspection.parts.presentation, serializeOoxmlXml(document));
}

function writeSectionRoster(presentation, inspection, sections) {
  let list = presentationSectionList(presentation, inspection.profile.presentationml);
  if (!list && !sections.length) return;
  if (!list) list = createPresentationSectionList(presentation, inspection);
  const existing = elementChildrenInNamespace(list, 'section', OOXML_NAMESPACE.powerpoint2010);
  const byId = new Map(existing.map(node => [attribute(node, 'id'), node]));
  const roster = sections.map(section => {
    const node = byId.get(section.id) ?? ooxmlElement(ooxmlName(list.name.prefix, 'section', OOXML_NAMESPACE.powerpoint2010));
    setOoxmlAttribute(node, ooxmlName('', 'name', ''), section.name);
    setOoxmlAttribute(node, ooxmlName('', 'id', ''), section.id);
    setSectionSlides(node, section.slideIds);
    return node;
  });
  const replaced = new Set(existing);
  list.children = [...roster, ...list.children.filter(child => !replaced.has(child))];
  if (!roster.length) cleanupEmptySectionList(presentation, list);
}

function editCustomShows(entries, presentation, inspection, command) {
  const namespace = inspection.profile.presentationml;
  let list = firstChildInNamespace(presentation, 'custShowLst', namespace);
  const shows = () => elementChildrenInNamespace(list, 'custShow', namespace);
  if (command.kind === 'presentation.addCustomShow') {
    const name = presentationCollectionName(command.name, 'custom show name');
    const slideIds = presentationSlideIds(command.slideIds, inspection, 'custom show slideIds');
    if (shows().some((show) => attribute(show, 'name')?.toLocaleLowerCase() === name.toLocaleLowerCase())) {
      throw new Error(`PPTX custom show already exists: ${name}`);
    }
    if (!list) {
      list = ooxmlElement(ooxmlName(presentation.name.prefix, 'custShowLst', namespace));
      insertBeforeNamedChildren(presentation, list, ['photoAlbum', 'custDataLst', 'kinsoku', 'defaultTextStyle', 'modifyVerifier', 'extLst']);
    }
    const id = allocateCustomShowId(shows());
    const show = ooxmlElement(ooxmlName(list.name.prefix, 'custShow', namespace), [
      { name: ooxmlName('', 'name', ''), value: name },
      { name: ooxmlName('', 'id', ''), value: id },
    ]);
    setCustomShowSlides(show, slideIds, inspection);
    list.children.push(show);
    return;
  }
  const customShowId = nonemptyString(command.customShowId, 'customShowId');
  const show = shows().find((candidate) => attribute(candidate, 'id') === customShowId);
  if (!show) throw new Error(`PPTX custom show was not found: ${customShowId}`);
  if (command.kind === 'presentation.deleteCustomShow') {
    removeNode(list, show);
    const clearSelection = (parent) => {
      const properties = firstChildInNamespace(parent, 'showPr', inspection.profile.presentationml);
      const selected = firstChildInNamespace(properties, 'custShow', inspection.profile.presentationml);
      if (attribute(selected, 'id') !== customShowId) return false;
      removeNode(properties, selected);
      insertBeforeNamedChildren(properties, showSelectionElement({ kind: 'all' }, inspection.profile, properties.name.prefix), ['penClr', 'extLst']);
      return true;
    };
    clearSelection(presentation);
    const part = inspection.parts.presentationProperties?.partPath;
    if (part) {
      const properties = parseOoxmlXml(readArchiveText(entries, part), part);
      if (clearSelection(root(properties))) writeArchiveText(entries, part, serializeOoxmlXml(properties));
    }
    if (shows().length === 0) removeNode(presentation, list);
    return;
  }
  if (command.name === undefined && command.slideIds === undefined) {
    throw new TypeError('PPTX custom show update must change name or slideIds');
  }
  if (command.name !== undefined) {
    const name = presentationCollectionName(command.name, 'custom show name');
    if (shows().some((candidate) => candidate !== show
      && attribute(candidate, 'name')?.toLocaleLowerCase() === name.toLocaleLowerCase())) {
      throw new Error(`PPTX custom show already exists: ${name}`);
    }
    setOoxmlAttribute(show, ooxmlName('', 'name', ''), name);
  }
  if (command.slideIds !== undefined) {
    setCustomShowSlides(show, presentationSlideIds(command.slideIds, inspection, 'custom show slideIds'), inspection);
  }
}

function setCustomShowSlides(show, slideIds, inspection) {
  const { presentationml, relationshipAttributes } = inspection.profile;
  let slideList = firstChildInNamespace(show, 'sldLst', presentationml);
  if (!slideList) {
    slideList = ooxmlElement(ooxmlName(show.name.prefix, 'sldLst', presentationml));
    insertBeforeNamedChildren(show, slideList, ['extLst']);
  }
  slideList.children = slideList.children.filter(child => child.kind !== 'element'
    || child.name.localName !== 'sld' || child.name.namespaceUri !== presentationml);
  const byId = new Map(inspection.parts.slides.map((slide) => [slide.id, slide]));
  for (const slideId of slideIds) {
    slideList.children.push(ooxmlElement(ooxmlName(slideList.name.prefix, 'sld', presentationml), [
      { name: ooxmlName('xmlns', 'r', OOXML_NAMESPACE.xmlns), value: relationshipAttributes },
      { name: ooxmlName('r', 'id', relationshipAttributes), value: byId.get(slideId).relationshipId },
    ]));
  }
}

function allocateCustomShowId(shows) {
  const used = new Set(shows.map((show) => attribute(show, 'id')).filter(Boolean));
  let id = 1;
  while (used.has(String(id))) id += 1;
  return String(id);
}

function editPresentationSections(presentation, inspection, command) {
  let list = presentationSectionList(presentation, inspection.profile.presentationml);
  const sections = () => elementChildrenInNamespace(list, 'section', OOXML_NAMESPACE.powerpoint2010);
  if (command.kind === 'presentation.addSection') {
    const name = presentationCollectionName(command.name, 'section name');
    if (sections().some((section) => attribute(section, 'name')?.toLocaleLowerCase() === name.toLocaleLowerCase())) {
      throw new Error(`PPTX section already exists: ${name}`);
    }
    if (!list) list = createPresentationSectionList(presentation, inspection);
    const slideIds = presentationSectionSlideIds(command.slideIds, inspection, sections());
    const section = ooxmlElement(ooxmlName('p14', 'section', OOXML_NAMESPACE.powerpoint2010), [
      { name: ooxmlName('', 'name', ''), value: name },
      { name: ooxmlName('', 'id', ''), value: allocateSectionId(sections()) },
    ]);
    setSectionSlides(section, slideIds);
    list.children.push(section);
    return;
  }
  const sectionId = nonemptyString(command.sectionId, 'sectionId');
  const section = sections().find((candidate) => attribute(candidate, 'id') === sectionId);
  if (!section) throw new Error(`PPTX section was not found: ${sectionId}`);
  if (command.kind === 'presentation.deleteSection') {
    const parent = findParent(presentation, section);
    removeNode(parent, section);
    cleanupEmptySectionList(presentation, list);
    return;
  }
  if (command.name === undefined && command.slideIds === undefined) {
    throw new TypeError('PPTX section update must change name or slideIds');
  }
  if (command.name !== undefined) {
    const name = presentationCollectionName(command.name, 'section name');
    if (sections().some((candidate) => candidate !== section
      && attribute(candidate, 'name')?.toLocaleLowerCase() === name.toLocaleLowerCase())) {
      throw new Error(`PPTX section already exists: ${name}`);
    }
    setOoxmlAttribute(section, ooxmlName('', 'name', ''), name);
  }
  if (command.slideIds !== undefined) {
    setSectionSlides(section, presentationSectionSlideIds(command.slideIds, inspection, sections().filter((candidate) => candidate !== section)));
  }
}

function createPresentationSectionList(presentation, inspection) {
  let extensionList = firstChildInNamespace(presentation, 'extLst', inspection.profile.presentationml);
  if (!extensionList) {
    extensionList = ooxmlElement(ooxmlName(presentation.name.prefix || 'p', 'extLst', inspection.profile.presentationml));
    presentation.children.push(extensionList);
  }
  const extension = ooxmlElement(ooxmlName(presentation.name.prefix || 'p', 'ext', inspection.profile.presentationml), [
    { name: ooxmlName('', 'uri', ''), value: SECTION_EXTENSION_URI },
  ]);
  const list = ooxmlElement(ooxmlName('p14', 'sectionLst', OOXML_NAMESPACE.powerpoint2010), [
    { name: ooxmlName('xmlns', 'p14', 'http://www.w3.org/2000/xmlns/'), value: OOXML_NAMESPACE.powerpoint2010 },
  ]);
  extension.children.push(list);
  extensionList.children.push(extension);
  return list;
}

function presentationSectionList(presentation, presentationNamespace) {
  const extensionList = firstChildInNamespace(presentation, 'extLst', presentationNamespace);
  const extension = elementChildrenInNamespace(extensionList, 'ext', presentationNamespace)
    .find((candidate) => attribute(candidate, 'uri') === SECTION_EXTENSION_URI);
  return firstChildInNamespace(extension, 'sectionLst', OOXML_NAMESPACE.powerpoint2010);
}

function cleanupEmptySectionList(presentation, list) {
  if (elementChildrenInNamespace(list, 'section', OOXML_NAMESPACE.powerpoint2010).length > 0) return;
  const parent = findParent(presentation, list);
  if (!parent) return;
  removeNode(parent, list);
  if (elementChildren(parent).length === 0) {
    const extensionList = findParent(presentation, parent);
    if (extensionList) {
      removeNode(extensionList, parent);
      if (elementChildren(extensionList).length === 0) removeNode(presentation, extensionList);
    }
  }
}

function setSectionSlides(section, slideIds) {
  let list = firstChildInNamespace(section, 'sldIdLst', OOXML_NAMESPACE.powerpoint2010);
  if (!list) {
    list = ooxmlElement(ooxmlName(section.name.prefix, 'sldIdLst', OOXML_NAMESPACE.powerpoint2010));
    section.children.push(list);
  }
  const existing = elementChildrenInNamespace(list, 'sldId', OOXML_NAMESPACE.powerpoint2010);
  if (existing.length === slideIds.length && existing.every((node, index) => attribute(node, 'id') === slideIds[index])) return;
  const byId = new Map(existing.map(node => [attribute(node, 'id'), node]));
  const replaced = new Set(existing);
  list.children = list.children.filter(child => !replaced.has(child));
  for (const slideId of slideIds) {
    list.children.push(byId.get(slideId) ?? ooxmlElement(ooxmlName(list.name.prefix, 'sldId', OOXML_NAMESPACE.powerpoint2010), [
      { name: ooxmlName('', 'id', ''), value: slideId },
    ]));
  }
}

function allocateSectionId(sections) {
  const used = new Set(sections.map((section) => attribute(section, 'id')?.toUpperCase()).filter(Boolean));
  for (let value = 1; value <= Number.MAX_SAFE_INTEGER; value += 1) {
    const id = `{00000000-0000-0000-0000-${value.toString(16).toUpperCase().padStart(12, '0')}}`;
    if (!used.has(id)) return id;
  }
  throw new RangeError('PPTX section identity space is exhausted');
}

function presentationSectionSlideIds(value, inspection, otherSections) {
  const slideIds = presentationSlideIds(value, inspection, 'section slideIds');
  const assigned = new Set(otherSections.flatMap((section) => elementChildrenInNamespace(
    firstChildInNamespace(section, 'sldIdLst', OOXML_NAMESPACE.powerpoint2010),
    'sldId',
    OOXML_NAMESPACE.powerpoint2010,
  )
    .map((slide) => attribute(slide, 'id')).filter(Boolean)));
  if (slideIds.some((slideId) => assigned.has(slideId))) {
    throw new Error('PPTX slide already belongs to another section');
  }
  const order = new Map(inspection.parts.slides.map((slide, index) => [slide.id, index]));
  const indexes = slideIds.map((slideId) => order.get(slideId));
  if (indexes.some((index, position) => position > 0 && index !== indexes[position - 1] + 1)) {
    throw new TypeError('PPTX section slideIds must be one contiguous range in presentation order');
  }
  return slideIds;
}

function presentationSlideIds(value, inspection, label) {
  if (!Array.isArray(value) || value.length === 0) throw new TypeError(`PPTX ${label} must be a non-empty array`);
  if (value.some((slideId) => typeof slideId !== 'string' || slideId.length === 0)
    || new Set(value).size !== value.length) throw new TypeError(`PPTX ${label} must contain unique slide identities`);
  const available = new Set(inspection.parts.slides.map(({ id }) => id));
  const missing = value.find((slideId) => !available.has(slideId));
  if (missing) throw new Error(`PPTX slide was not found: ${missing}`);
  return [...value];
}

function presentationCollectionName(value, label) {
  const name = nonemptyString(value, label);
  if (name.trim() !== name || name.length > 255 || /[\u0000-\u001F\u007F]/u.test(name)) {
    throw new TypeError(`PPTX ${label} must be trimmed, contain no control characters, and use at most 255 characters`);
  }
  return name;
}

function validateShowSelection(value, inspection, presentation) {
  if (!value || typeof value !== 'object' || Array.isArray(value)) throw new TypeError('PPTX show selection must be an object');
  if (value.kind === 'all') return Object.freeze({ kind: 'all' });
  if (value.kind === 'range') {
    const start = positiveSafeInteger(value.start, 'selection.start');
    const end = positiveSafeInteger(value.end, 'selection.end');
    if (start > end || end > inspection.parts.slides.length) throw new RangeError('PPTX show slide range is outside the presentation');
    return Object.freeze({ kind: 'range', start, end });
  }
  if (value.kind === 'customShow') {
    const id = nonemptyString(value.id, 'selection.id');
    const customShows = elementChildren(firstChild(presentation, 'custShowLst'), 'custShow');
    if (!customShows.some((show) => attribute(show, 'id') === id)) throw new Error(`PPTX custom show was not found: ${id}`);
    return Object.freeze({ kind: 'customShow', id });
  }
  throw new TypeError(`PPTX show selection kind is invalid: ${value.kind}`);
}

function showSelectionElement(selection, profile, prefix) {
  if (selection.kind === 'all') return ooxmlElement(ooxmlName(prefix, 'sldAll', profile.presentationml));
  if (selection.kind === 'range') return ooxmlElement(ooxmlName(prefix, 'sldRg', profile.presentationml), [
    { name: ooxmlName('', 'st', ''), value: String(selection.start) },
    { name: ooxmlName('', 'end', ''), value: String(selection.end) },
  ]);
  return ooxmlElement(ooxmlName(prefix, 'custShow', profile.presentationml), [
    { name: ooxmlName('', 'id', ''), value: selection.id },
  ]);
}

