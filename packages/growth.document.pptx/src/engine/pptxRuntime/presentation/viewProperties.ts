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
import { isList } from '@mokrew/contracts/field-values';
import type { PresentationEdit, PresentationNamespaces, PresentationTheme } from '../presentationTypes.js';
import type { OoxmlArchiveEntries, OoxmlXmlDocument, OoxmlXmlElement, OoxmlXmlNode } from '@mokrew/document/opc/ooxml/index';
import path from 'node:path';
import { allocateViewPropertiesPath } from '../ast/slideViewport.js';

import { readArchiveText, writeArchiveText } from '@mokrew/document/opc/opc/package';
import { updateOoxmlContentTypes } from '@mokrew/document/opc/ooxml/contentTypes';
import { SUPPORTED_PPTX_NAMESPACES } from '@mokrew/document/opc/ooxml/namespaces';
import { processMarkupCompatibility } from '@mokrew/document/opc/ooxml/mce';
import { updateOoxmlRelationships } from '@mokrew/document/opc/ooxml/relationships';
import {
  childOoxmlElements,
  getOoxmlAttribute,
  ooxmlElement,
  ooxmlName,
  parseOoxmlXml,
  serializeOoxmlXml,
  setOoxmlAttribute,
} from '@mokrew/document/opc/ooxml/xmlAst';
import { openPptxPresentationPropertiesPart } from './presentationPropertiesPart.js';
import { parsePptxCoordinate } from './coordinates.js';
import { inspectPptxPackage, pptxRelationshipsFor } from './package.js';
import { notesList, hasPptxExtendedSlideGuides, readPptxSlideGuides,
  validatePptxSlideGuides, writePptxExtendedSlideGuides } from './slideGuides.js';

const VIEW_PROPERTIES_CONTENT_TYPE = 'application/vnd.openxmlformats-officedocument.presentationml.viewProps+xml';
const XMLNS = 'http://www.w3.org/2000/xmlns/';
const GUIDE_EMU_NUMERATOR = 12_700;
const GUIDE_EMU_DENOMINATOR = 8;

// MS-PPTX 2.2.16. A recommendation is independent of modifyVerifier.
const recommendedUri = '{1BD7E111-0CB8-44D6-8891-C1BB2F81B7CC}';
const recommendedNamespace = 'http://schemas.microsoft.com/office/powerpoint/2017/10/main';

function recommendation(settings: OoxmlXmlNode | undefined, p: string) {
  const list = child(settings as OoxmlXmlElement, p, 'extLst');
  const slots = list ? childOoxmlElements(list, p, 'ext')
    .filter(ext => getOoxmlAttribute(ext, '', 'uri')?.toUpperCase() === recommendedUri) : [];
  const values = slots.flatMap(slot => childOoxmlElements(slot, recommendedNamespace, 'readonlyRecommended'));
  return { list, slot: slots[0], node: values[0], conflict: slots.length > 1 || values.length > 1 };
}

function writeRecommendation(entries: OoxmlArchiveEntries, inspection: ReturnType<typeof inspectPptxPackage>, value: boolean) {
  const part = openPptxPresentationPropertiesPart(entries as Map<string, Uint8Array<ArrayBufferLike>>, inspection as Parameters<typeof openPptxPresentationPropertiesPart>[1]);
  const { settings, profile } = part;
  const p = profile.presentationml;
  const { slot, node, conflict } = recommendation(settings, p);
  if (conflict) throw new Error('Ambiguous PPTX read-only recommendation');
  const list = ensureChild(settings, 'extLst', p, []);
  const ext = slot ?? ooxmlElement(ooxmlName(list.name.prefix, 'ext', p),
    [{ name:ooxmlName('', 'uri', ''), value:recommendedUri }]);
  if (!slot) list.children.push(ext);
  const flag = node ?? ooxmlElement(ooxmlName('p511', 'readonlyRecommended', recommendedNamespace),
    [{ name:ooxmlName('xmlns','p511',XMLNS), value:recommendedNamespace }]);
  if (!node) ext.children.push(flag);
  setOoxmlAttribute(flag, ooxmlName('', 'val', ''), value ? '1' : '0');
  part.write();
}

export function parsePptxViewProperties(entries: OoxmlArchiveEntries, part: { partPath: string } | undefined, profile: PresentationNamespaces, presentationRoot: OoxmlXmlNode | undefined, theme: PresentationTheme | undefined, settingsRoot: OoxmlXmlNode | undefined, captureExtensions?: (tree: OoxmlXmlDocument, part: string) => void) {
  const defaults: ReturnType<typeof defaultPptxViewProperties> & ReturnType<typeof import('../ast/slideViewport.js').currentPptxView> = defaultPptxViewProperties();
  const advice = recommendation(settingsRoot, profile.presentationml);
  const extended = {
    readOnlyRecommended: xmlBoolean(attribute(advice.node, 'val'), false),
    ...(advice.conflict ? { conflictingRecommendation: true } : {}),
    ...(hasPptxExtendedSlideGuides(presentationRoot as Parameters<typeof hasPptxExtendedSlideGuides>[0]) ? { extendedGuides: true } : {}),
    ...(hasPptxExtendedSlideGuides(presentationRoot as Parameters<typeof hasPptxExtendedSlideGuides>[0], notesList) ? { extendedNotesGuides: true } : {}),
  };
  if (!part) return Object.freeze({ ...defaults, ...extended,
    notesGuides: readPptxSlideGuides(presentationRoot as Parameters<typeof readPptxSlideGuides>[0], undefined, profile.presentationml, theme, notesList),
    guides: readPptxSlideGuides(presentationRoot as Parameters<typeof readPptxSlideGuides>[0], undefined, profile.presentationml, theme) });
  const source = readArchiveText(entries, part.partPath);
  const raw = parseOoxmlXml(source, part.partPath);
  captureExtensions?.(raw,part.partPath);
  const document = processMarkupCompatibility(raw, SUPPORTED_PPTX_NAMESPACES);
  const view = document.children.find((node) => node.kind === 'element');
  const slideView = child(view, profile.presentationml, 'slideViewPr');
  const common = child(slideView, profile.presentationml, 'cSldViewPr');
  const grid = child(view, profile.presentationml, 'gridSpacing');
  const guideList = child(common, profile.presentationml, 'guideLst');
  const ordinary = child(view, profile.presentationml, 'normalViewPr');
  const sorter = child(view, profile.presentationml, 'sorterViewPr');
  const outline = child(view, profile.presentationml, 'outlineViewPr');
  const outlineSlides = child(outline, profile.presentationml, 'sldLst');
  const notesText = child(view, profile.presentationml, 'notesTextViewPr');
  const notes = child(child(view, profile.presentationml, 'notesViewPr'), profile.presentationml, 'cSldViewPr');
  const normalView = ordinary && Object.freeze({
    horizontalSplitter: attribute(ordinary, 'horzBarState') ?? 'restored',
    verticalSplitter: attribute(ordinary, 'vertBarState') ?? 'restored',
    showOutlineIcons: xmlBoolean(attribute(ordinary, 'showOutlineIcons'), true),
    snapVerticalSplitter: xmlBoolean(attribute(ordinary, 'snapVertSplitter'), false),
    preferSingleView: xmlBoolean(attribute(ordinary, 'preferSingleView'), false),
    ...splitterSize(ordinary, profile, 'restoredLeft', 'left'),
    ...splitterSize(ordinary, profile, 'restoredTop', 'top'),
  });
  const slideViewport = parseViewArea(common, profile);
  const sorterViewport = parseViewArea(sorter, profile);
  const outlineViewport = parseViewArea(outline, profile);
  const notesTextViewport = parseViewArea(notesText, profile);
  const notesViewport = parseViewArea(notes, profile);
  return Object.freeze({
    lastView: attribute(view, 'lastView') ?? 'sldView',
    showComments: xmlBoolean(attribute(view, 'showComments'), true),
    ...(normalView ? { normalView } : {}),
    ...(slideViewport ? { slideViewport } : {}),
    ...(sorterViewport ? { sorterViewport, sorterShowsFormatting: xmlBoolean(attribute(sorter, 'showFormatting'), true) } : {}),
    ...(outlineViewport ? { outlineViewport } : {}),
    ...(outlineSlides ? { outlineSlides: Object.freeze(childOoxmlElements(outlineSlides, profile.presentationml, 'sld')
      .map(slide => Object.freeze({ relationshipId: getOoxmlAttribute(slide, profile.relationshipAttributes, 'id'),
        collapsed: xmlBoolean(attribute(slide, 'collapse'), false) }))) } : {}),
    ...(notesTextViewport ? { notesTextViewport } : {}),
    ...(notesViewport ? { notesViewport } : {}),
    showNotesGuides: xmlBoolean(attribute(notes, 'showGuides'), false),
    notesGuides: readPptxSlideGuides(presentationRoot as Parameters<typeof readPptxSlideGuides>[0], child(notes,profile.presentationml,'guideLst'), profile.presentationml, theme, notesList),
    showGuides: xmlBoolean(attribute(common, 'showGuides'), false),
    snapToGrid: xmlBoolean(attribute(common, 'snapToGrid'), true),
    snapToObjects: xmlBoolean(attribute(common, 'snapToObjects'), false),
    gridSpacing: grid ? Object.freeze({
      width: gridCoordinate(Number(attribute(grid, 'cx')?.trim() || NaN), 'grid spacing width'),
      height: gridCoordinate(Number(attribute(grid, 'cy')?.trim() || NaN), 'grid spacing height'),
    }) : defaultPptxViewProperties().gridSpacing,
    ...extended,
    guides: readPptxSlideGuides(presentationRoot as Parameters<typeof readPptxSlideGuides>[0], guideList, profile.presentationml, theme),
  });
}

function splitterSize(panel: OoxmlXmlElement, profile: PresentationNamespaces, localName: string, side: string) {
  const splitter = child(panel, profile.presentationml, localName);
  if (!splitter) return {};
  const authored = attribute(splitter, 'sz') ?? '';
  const percentage = authored.endsWith('%') ? Number(authored.slice(0, -1)) : authored ? Number(authored) / 1000 : NaN;
  return Number.isFinite(percentage) ? { [side]: Object.freeze({ percentage, autoAdjust: xmlBoolean(attribute(splitter, 'autoAdjust'), true) }) } : {};
}

function parseViewArea(parent: OoxmlXmlElement | undefined, profile: PresentationNamespaces) {
  const view = child(parent, profile.presentationml, 'cViewPr');
  if (!view) return undefined;
  const scale = child(view, profile.presentationml, 'scale');
  const origin = child(view, profile.presentationml, 'origin');
  const fraction = (axis: string) => {
    const value = child(scale, profile.drawingml, axis);
    const numerator = Number(attribute(value, 'n'));
    const denominator = Number(attribute(value, 'd'));
    return Number.isSafeInteger(numerator) && Number.isSafeInteger(denominator) && denominator !== 0
      ? Object.freeze({ numerator, denominator }) : undefined;
  };
  const x = fraction('sx');
  const y = fraction('sy');
  return Object.freeze({ variableScale: xmlBoolean(attribute(view, 'varScale'), false),
    ...(x && y ? { scale: Object.freeze({ x, y }) } : {}),
    ...(origin ? { origin: Object.freeze({ x: parsePptxCoordinate(attribute(origin, 'x')) ?? 0,
      y: parsePptxCoordinate(attribute(origin, 'y')) ?? 0 }) } : {}),
  });
}

function writeViewportSettings(common: OoxmlXmlElement, viewport: NonNullable<import('../presentationTypes.js').PresentationEdit['slideViewport']>, profile: PresentationNamespaces) {
  const view = child(common, profile.presentationml, 'cViewPr');
  if (!view || !viewport.scale) throw new TypeError('Missing PPTX slide viewport scale');
  const scale = ensureChild(view, 'scale', profile.presentationml, ['origin']);
  setOoxmlAttribute(view, ooxmlName('', 'varScale', ''), viewport.variableScale ? '1' : '0');
  for (const name of ['x','y'] as const) {
    let axis = child(scale, profile.drawingml, 's'+name);
    if (!axis) {
      axis = ooxmlElement(ooxmlName('a','s'+name,profile.drawingml),
        [{name:ooxmlName('xmlns','a',XMLNS),value:profile.drawingml}]);
      if (name === 'x') scale.children.unshift(axis);
      else scale.children.push(axis);
    }
    const fraction = viewport.scale[name];
    setOoxmlAttribute(axis, ooxmlName('', 'n', ''), String(fraction.numerator));
    setOoxmlAttribute(axis, ooxmlName('', 'd', ''), String(fraction.denominator));
  }
}

function writePaneSettings(view: OoxmlXmlElement, data: NonNullable<import('../presentationTypes.js').PresentationEdit['normalView']>, profile: PresentationNamespaces) {
  const normal = ensureChild(view, 'normalViewPr', profile.presentationml,
    ['slideViewPr','outlineViewPr','notesTextViewPr','sorterViewPr','notesViewPr','gridSpacing','extLst']);
  setOoxmlAttribute(normal, ooxmlName('', 'horzBarState', ''), data.horizontalSplitter);
  setOoxmlAttribute(normal, ooxmlName('', 'vertBarState', ''), data.verticalSplitter);
  if (!('left' in data) || !('top' in data)) return;
  for (const [name, position] of [['restoredLeft',data.left],['restoredTop',data.top]] as const) {
    if (!position) continue;
    const node = ensureChild(normal, name, profile.presentationml, name === 'restoredLeft' ? ['restoredTop','extLst'] : ['extLst']);
    const size = profile.conformance === 'strict' ? position.percentage+'%' : String(Math.round(position.percentage*1000));
    setOoxmlAttribute(node, ooxmlName('', 'sz', ''), size);
  }
}

export function applyPptxViewPropertiesEdit(entries: Map<string, Uint8Array>, command: PresentationEdit, {
  fields,
}: {fields?: readonly string[]} = {}) {
  let inspection = inspectPptxPackage(entries);
  const value = validatePptxViewProperties(command);
  const dirty = new Set(fields);
  if (dirty.delete('readOnlyRecommended')) {
    writeRecommendation(entries, inspection, value.readOnlyRecommended);
    if (!dirty.size) return;
    if (!inspection.parts.presentationProperties) inspection = inspectPptxPackage(entries);
  }
  const existing = inspection.parts.viewProperties;
  const partPath = existing?.partPath ?? allocateViewPropertiesPath(inspection.parts.presentation,entries.keys());
  const document = existing
    ? parseOoxmlXml(readArchiveText(entries, partPath), partPath)
    : createViewPropertiesDocument(inspection.profile);
  const view = document.children.find((node) => node.kind === 'element');
  if (!view || view.kind !== 'element') throw new Error(`PPTX view properties root is missing: ${partPath}`);
  const profile = inspection.profile;
  if (dirty.has('lastView')) setOoxmlAttribute(view, ooxmlName('', 'lastView', ''), value.lastView);
  if (dirty.has('normalView') && command.normalView) writePaneSettings(view, command.normalView, profile);
  // Notes have their own legacy and extension lists. A notes edit must not
  // regenerate a slide list or rewrite the user's original zoom or grid.
  for (const notes of [false, true]) {
    const guideKey = notes ? 'notesGuides' : 'guides';
    const flag = notes ? 'showNotesGuides' : 'showGuides';
    const fields = notes ? [flag, guideKey] : [flag, guideKey, 'snapToGrid', 'snapToObjects', 'slideViewport'];
    if (existing && !fields.some(key => dirty.has(key)) || notes && !dirty.has(flag) && !dirty.has(guideKey)) continue;
    const parent = notes
      ? ensureChild(view, 'notesViewPr', profile.presentationml, ['gridSpacing', 'extLst'])
      : ensureChild(view, 'slideViewPr', profile.presentationml, ['outlineViewPr', 'notesTextViewPr', 'sorterViewPr', 'notesViewPr', 'gridSpacing', 'extLst']);
    const common = ensureChild(parent, 'cSldViewPr', profile.presentationml, ['extLst']);
    ensureCommonViewProperties(common, profile);
    if (!notes && dirty.has('slideViewport') && command.slideViewport) writeViewportSettings(common, command.slideViewport, profile);
    if (!existing || dirty.has(flag)) setOoxmlAttribute(common, ooxmlName('', 'showGuides', ''), value[flag] ? '1' : '0');
    if (!notes) for (const name of ['snapToGrid','snapToObjects']) {
      if (!existing || dirty.has(name)) setOoxmlAttribute(common, ooxmlName('', name, ''), value[name as keyof typeof value] ? '1' : '0');
    }
    if (!dirty.has(guideKey)) continue;
    const deckPart = inspection.parts.presentation;
    const deck = parseOoxmlXml(readArchiveText(entries, deckPart), deckPart);
    const root = deck.children.find((node) => node.kind === 'element');
    const target = notes ? notesList : undefined;
    const guides = value[guideKey];
    const extended = notes ? command.extendedNotesGuides : command.extendedGuides;
    if (root && writePptxExtendedSlideGuides(root, guides, extended === true, target)) {
      writeArchiveText(entries, deckPart, serializeOoxmlXml(deck));
    }
    replaceGuides(common, guides, profile);
  }
  if (!existing || dirty.has('gridSpacing')) {
    const grid = ensureChild(view, 'gridSpacing', profile.presentationml, ['extLst']);
    setOoxmlAttribute(grid, ooxmlName('', 'cx', ''), String(value.gridSpacing.width));
    setOoxmlAttribute(grid, ooxmlName('', 'cy', ''), String(value.gridSpacing.height));
  }
  writeArchiveText(entries, partPath, serializeOoxmlXml(document as OoxmlXmlDocument));
  if (!existing) attachViewPropertiesPart(entries, inspection, partPath);
}

function defaultPptxViewProperties() {
  return Object.freeze({
    lastView: 'sldView',
    showComments: true,
    showNotesGuides: false,
    notesGuides: Object.freeze([]),
    showGuides: false,
    snapToGrid: false,
    snapToObjects: true,
    gridSpacing: Object.freeze({ width: 76_200, height: 76_200 }),
    guides: Object.freeze([]),
  });
}

export function validatePptxViewProperties(command: PresentationEdit) {
  const grid = command.gridSpacing;
  const lastView = command.lastView === undefined ? 'sldView' : command.lastView;
  if (!['sldView','sldMasterView','notesView','handoutView','notesMasterView','outlineView','sldSorterView','sldThumbnailView'].includes(lastView)) {
    throw new RangeError('Invalid PPTX lastView');
  }
  if (!grid || typeof grid !== 'object' || isList(grid)) throw new TypeError('PPTX gridSpacing must be an object');
  return {
    lastView,
    readOnlyRecommended: requiredBoolean(command.readOnlyRecommended === undefined ? false : command.readOnlyRecommended, 'readOnlyRecommended'),
    showNotesGuides: requiredBoolean(command.showNotesGuides === undefined ? false : command.showNotesGuides, 'showNotesGuides'),
    notesGuides: validatePptxSlideGuides(command.notesGuides === undefined ? [] : command.notesGuides),
    showGuides: requiredBoolean(command.showGuides, 'showGuides'),
    snapToGrid: requiredBoolean(command.snapToGrid, 'snapToGrid'),
    snapToObjects: requiredBoolean(command.snapToObjects, 'snapToObjects'),
    gridSpacing: {
      width: gridCoordinate(grid.width, 'gridSpacing.width'),
      height: gridCoordinate(grid.height, 'gridSpacing.height'),
    },
    guides: validatePptxSlideGuides(command.guides),
  };
}

function createViewPropertiesDocument(profile: PresentationNamespaces) {
  return {
    kind: 'document',
    declaration: { version: '1.0', encoding: 'UTF-8', standalone: 'yes' },
    children: [ooxmlElement(ooxmlName('p', 'viewPr', profile.presentationml), [
      { name: ooxmlName('xmlns', 'p', XMLNS), value: profile.presentationml },
      { name: ooxmlName('xmlns', 'a', XMLNS), value: profile.drawingml },
      { name: ooxmlName('xmlns', 'r', XMLNS), value: profile.relationshipAttributes },
      { name: ooxmlName('', 'lastView', ''), value: 'sldView' },
    ])],
  };
}

function ensureCommonViewProperties(common: OoxmlXmlElement, profile: PresentationNamespaces) {
  let view = child(common, profile.presentationml, 'cViewPr');
  if (!view) {
    view = ooxmlElement(ooxmlName('p', 'cViewPr', profile.presentationml), [
      { name: ooxmlName('', 'varScale', ''), value: '1' },
    ], [
      ooxmlElement(ooxmlName('p', 'scale', profile.presentationml), [], [
        ooxmlElement(ooxmlName('a', 'sx', profile.drawingml), [
          { name: ooxmlName('', 'n', ''), value: '1' }, { name: ooxmlName('', 'd', ''), value: '1' },
        ]),
        ooxmlElement(ooxmlName('a', 'sy', profile.drawingml), [
          { name: ooxmlName('', 'n', ''), value: '1' }, { name: ooxmlName('', 'd', ''), value: '1' },
        ]),
      ]),
      ooxmlElement(ooxmlName('p', 'origin', profile.presentationml), [
        { name: ooxmlName('', 'x', ''), value: '0' }, { name: ooxmlName('', 'y', ''), value: '0' },
      ]),
    ]);
    common.children.unshift(view);
  }
}

function replaceGuides(common: OoxmlXmlElement, guides: readonly import('./slideGuides.js').PptxSlideGuide[], profile: PresentationNamespaces) {
  let list = child(common, profile.presentationml, 'guideLst');
  if (!list) {
    list = ooxmlElement(ooxmlName('p', 'guideLst', profile.presentationml));
    const extensionIndex = elementIndex(common, ['extLst']);
    common.children.splice(extensionIndex, 0, list);
  }
  list.children = list.children.filter((node) => node.kind !== 'element' || node.name.namespaceUri !== profile.presentationml || node.name.localName !== 'guide');
  const extensionIndex = elementIndex(list, ['extLst']);
  list.children.splice(extensionIndex, 0, ...guides.map((guide) => ooxmlElement(
    ooxmlName('p', 'guide', profile.presentationml),
    [
      { name: ooxmlName('', 'orient', ''), value: guide.orientation === 'horizontal' ? 'horz' : 'vert' },
      { name: ooxmlName('', 'pos', ''), value: String(emuToGuideCoordinate(guide.position)) },
    ],
  )));
}

function attachViewPropertiesPart(entries: Map<string, Uint8Array>, inspection: ReturnType<typeof inspectPptxPackage>, partPath: string) {
  updateOoxmlContentTypes(entries, { overrides: { [partPath]: VIEW_PROPERTIES_CONTENT_TYPE } });
  const relationships = pptxRelationshipsFor(inspection.packageModel, inspection.parts.presentation);
  updateOoxmlRelationships(entries, inspection.parts.presentation, { upsert: [{
    id: allocateRelationshipId(relationships),
    type: `${inspection.profile.documentRelationships}/viewProps`,
    target: path.posix.relative(path.posix.dirname(inspection.parts.presentation), partPath),
    targetMode: 'Internal',
  }] });
}

function allocateRelationshipId(relationships: readonly {id: string}[]) {
  const used = new Set(relationships.map(({ id }) => id));
  let index = 1;
  while (used.has(`rId${index}`)) index += 1;
  return `rId${index}`;
}

function ensureChild(parent: OoxmlXmlElement, localName: string, namespaceUri: string, before: string[]) {
  const existing = child(parent, namespaceUri, localName);
  if (existing) return existing;
  const value = ooxmlElement(ooxmlName(parent.name.prefix, localName, namespaceUri));
  parent.children.splice(elementIndex(parent, before), 0, value);
  return value;
}

function child(parent: OoxmlXmlElement | undefined, namespaceUri: string, localName: string) {
  return parent && childOoxmlElements(parent, namespaceUri, localName)[0];
}

function elementIndex(parent: OoxmlXmlElement, names: string[]) {
  const index = parent.children.findIndex((node) => node.kind === 'element' && names.includes(node.name.localName));
  return index < 0 ? parent.children.length : index;
}

function attribute(element: OoxmlXmlElement | undefined, localName: string) {
  return element ? getOoxmlAttribute(element, undefined, localName) : undefined;
}

function xmlBoolean(value: string | undefined, fallback: boolean) {
  if (value === undefined) return fallback;
  if (value === '1' || value === 'true') return true;
  if (value === '0' || value === 'false') return false;
  throw new TypeError(`PPTX boolean value is invalid: ${value}`);
}

function coordinate32(value: string, label: string) {
  const parsed = Number(value);
  if (!Number.isInteger(parsed) || parsed < -2_147_483_648 || parsed > 2_147_483_647) throw new RangeError(`${label} is outside ST_Coordinate32`);
  return parsed;
}

function emuToGuideCoordinate(value: number) {
  const coordinate = Math.round(value * GUIDE_EMU_DENOMINATOR / GUIDE_EMU_NUMERATOR);
  return coordinate32(String(coordinate), 'PPTX guide position');
}

// ST_PositiveCoordinate includes 0 and is bounded below the JavaScript
// integer limit. Preserve the stored value even if the view uses a fallback.
function gridCoordinate(value: number, label: string) {
  if (!Number.isSafeInteger(value) || value < 0 || value > 27_273_042_316_900) {
    throw new RangeError(`PPTX ${label} is outside ST_PositiveCoordinate`);
  }
  return value;
}

function requiredBoolean(value: boolean | undefined, label: string): boolean {
  if (typeof value !== 'boolean') throw new TypeError(`PPTX ${label} must be a boolean`);
  return value;
}
