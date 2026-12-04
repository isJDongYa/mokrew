// @ts-nocheck
// Ported from Echo Ink Studio echoink.growth.document.pptx/src/pptxRuntime/presentation/presentationModel.mjs
import { readArchiveText } from '@mokrew/document/opc/opc/package';
import { processMarkupCompatibility } from '@mokrew/document/opc/ooxml/mce';
import { OOXML_NAMESPACE, SUPPORTED_PPTX_NAMESPACES } from '@mokrew/document/opc/ooxml/namespaces';
import { getOoxmlAttribute, parseOoxmlXml } from '@mokrew/document/opc/ooxml/xmlAst';
import {
  inspectPptxPackage,
  pptxRelationshipsFor,
} from './package.js';
import {
  parsePptxBackground,
  parsePptxColorMap,
  parsePptxShapeTree,
  parsePptxTableStyleCatalog,
  parsePptxTextBody,
  parsePptxTheme,
  pptxThemeWithColorMap,
  PPTX_STANDARD_COLOR_MAP,
} from './drawingModel.js';
import { parsePptxViewProperties } from './viewProperties.js';
import { readPptxSlideChartExtensions } from './chartSourceProperties.js';
import { readPptxSlideModels } from './model3d.js';
import {
  parsePptxModernCommentAuthors,
  parsePptxModernCommentsForSlide,
} from './modernComments.js';
import { parsePptxChangesInfo, parsePptxRevisionInfo } from './collaborationMetadata.js';
import { readPptxEmbeddedFont } from './embeddedFonts.js';
import { readLegacyPptx } from './legacyVml.js';
import { readPptxAttachedMetadata, readPptxHtmlPublication, readPptxLegacyWebProperties } from './legacyMetadata.js';

const DEFAULT_SLIDE_SIZE = Object.freeze({ width: 9_144_000, height: 5_143_500 });
const DEFAULT_NOTES_SIZE = Object.freeze({ width: 6_858_000, height: 9_144_000 });
const SECTION_EXTENSION_URI = '{521415D9-36F7-43E2-AB2F-B90AF26B5E84}';
const LEGACY_COMMENT_PRESENCE_EXTENSION_URI = '{19B8F6BF-5375-455C-9EA6-DF929625EA0E}';
export const PPTX_HANDOUT_COUNTS = Object.freeze([1, 2, 3, 4, 6, 9]);

export function parsePptxPresentationModel(entries, addResource = () => '') {
  const inspection = inspectPptxPackage(entries);
  const { packageModel, parts, profile } = inspection;
  const presentationRoot = root(parse(entries, parts.presentation));
  const defaultTextStyle = firstChild(presentationRoot, 'defaultTextStyle');
  const textStylesByPart = new Map();
  const settingsRoot = parts.presentationProperties && root(parse(entries, parts.presentationProperties.partPath));
  const slideSizeNode = firstChild(presentationRoot, 'sldSz');
  const notesSizeNode = firstChild(presentationRoot, 'notesSz');
  const themes = new Map(parts.themes.map(({ partPath }) => [partPath, parsePptxTheme(entries, partPath)]));
  const tableStyles = parsePptxTableStyleCatalog(entries, parts.tableStyles, themes);
  const commentAuthors = parseCommentAuthors(entries, parts.commentAuthors);
  const modernCommentAuthors = parsePptxModernCommentAuthors(entries, packageModel, parts.presentation);
  const revisionInfo = parsePptxRevisionInfo(entries, packageModel, parts.presentation);
  const changesInfo = parsePptxChangesInfo(entries, packageModel, parts.presentation);
  const attachedMetadata = readPptxAttachedMetadata(entries, packageModel, profile, parts.presentation, presentationRoot);
  const htmlPublication = parts.presentationProperties
    ? readPptxHtmlPublication(packageModel, profile, parts.presentationProperties.partPath, settingsRoot) : undefined;
  const legacyWebProperties = profile.conformance === 'transitional' ? readPptxLegacyWebProperties(profile, settingsRoot) : undefined;
  const notesMasters = parts.notesMasters.map((record) => parseInheritedPart({
    addResource,
    entries,
    packageModel,
    profile,
    record,
    rootName: 'notesMaster',
    theme: record.theme ? themes.get(record.theme.partPath) : undefined,
  }));
  const notesMastersByPart = new Map(notesMasters.map((master) => [master.partPath, master]));
  const printPropertiesNode = firstChild(settingsRoot, 'prnPr');
  const printProperties = printPropertiesNode ? parsePrintProperties(printPropertiesNode) : undefined;
  const handoutCount = Number(printProperties?.printWhat?.match(/^handouts([1-9])$/u)?.[1]);
  const handoutMasters = parts.handoutMasters.map((record) => Object.freeze({
    ...parseInheritedPart({
      addResource, entries, packageModel, profile, record, rootName: 'handoutMaster',
      theme: record.theme ? themes.get(record.theme.partPath) : undefined,
    }),
    printLayout: Object.freeze(PPTX_HANDOUT_COUNTS.includes(handoutCount) ? {
      count: handoutCount, partPath: parts.presentationProperties.partPath,
    } : { count: 6 }),
  }));
  const masters = parts.slideMasters.map((record) => {
    const themeRecord = relatedRecord(packageModel, record.partPath, 'theme', parts.themes);
    return parseInheritedPart({
      addResource,
      entries,
      packageModel,
      profile,
      record,
      rootName: 'sldMaster',
      theme: themeRecord ? themes.get(themeRecord.partPath) : undefined,
      textStylesByPart,
      defaultTextStyle,
    });
  });
  const mastersByPart = new Map(masters.map((master) => [master.partPath, master]));
  const layouts = parts.slideLayouts.map((record) => {
    const masterRecord = relatedRecord(packageModel, record.partPath, 'slideMaster', parts.slideMasters);
    const master = masterRecord ? mastersByPart.get(masterRecord.partPath) : undefined;
    const parsed = parseInheritedPart({
      addResource,
      entries,
      packageModel,
      profile,
      record,
      rootName: 'sldLayout',
      theme: master?.theme,
      masterColorMap: master?.theme?.colorMap,
      textStylesByPart,
      defaultTextStyle,
      master,
    });
    return Object.freeze({
      ...parsed,
      ...(master ? { master: partReference(master),
        effectiveElements: resolveSlidePlaceholders(parsed.elements, [], master.elements, {
          directPartPath: parsed.partPath, masterPartPath: master.partPath,
        }),
      } : {}),
    });
  });
  const layoutsByPart = new Map(layouts.map((layout) => [layout.partPath, layout]));
  const slideSize = Object.freeze({
    width: positiveNumber(attribute(slideSizeNode, 'cx'), DEFAULT_SLIDE_SIZE.width),
    height: positiveNumber(attribute(slideSizeNode, 'cy'), DEFAULT_SLIDE_SIZE.height),
  });
  const slides = parts.slides.map((record, index) => parseSlide({
    slideSize,
    addResource,
    commentAuthors,
    modernCommentAuthors,
    entries,
    index,
    packageModel,
    profile,
    record,
    themes,
    notesMastersByPart,
    layoutsByPart,
    mastersByPart,
    textStylesByPart,
    defaultTextStyle,
  }));
  return Object.freeze({
    conformance: profile.conformance,
    partPath: parts.presentation,
    slideSize,
    slideSizeType: attribute(slideSizeNode, 'type') ?? 'custom',
    notesSize: Object.freeze({
      width: positiveNumber(attribute(notesSizeNode, 'cx'), DEFAULT_NOTES_SIZE.width),
      height: positiveNumber(attribute(notesSizeNode, 'cy'), DEFAULT_NOTES_SIZE.height),
    }),
    slides: Object.freeze(slides),
    slideCount: slides.length,
    masters: Object.freeze(masters),
    layouts: Object.freeze(layouts),
    notesMasters: Object.freeze(notesMasters),
    handoutMasters: Object.freeze(handoutMasters),
    themes: Object.freeze([...themes.values()]),
    tableStyles,
    sections: parseSections(presentationRoot),
    customShows: parseCustomShows(presentationRoot, slides),
    showProperties: parseShowProperties(firstChild(settingsRoot, 'showPr') ?? firstChild(presentationRoot, 'showPr')),
    ...(printProperties ? { printProperties } : {}),
    viewProperties: parsePptxViewProperties(entries, parts.viewProperties, profile),
    ...(revisionInfo ? { revisionInfo } : {}),
    ...(changesInfo ? { changesInfo } : {}),
    ...(attachedMetadata ? { attachedMetadata } : {}),
    ...(htmlPublication ? { htmlPublication } : {}),
    ...(legacyWebProperties ? { legacyWebProperties } : {}),
    commentAuthors: Object.freeze([...commentAuthors.values()]),
    modernCommentAuthors: Object.freeze([...modernCommentAuthors.values()]),
    embeddedFonts: parseEmbeddedFonts(presentationRoot, packageModel, parts.presentation, entries, addResource),
    defaultTextStyle: parsePptxTextBody(defaultTextStyle, themes.values().next().value),
    properties: Object.freeze({
      firstSlideNumber: integer(attribute(presentationRoot, 'firstSlideNum'), 1),
      autoCompressPictures: boolean(attribute(presentationRoot, 'autoCompressPictures'), true),
      bookmarkIdSeed: integer(attribute(presentationRoot, 'bookmarkIdSeed'), 1),
      compatibilityMode: boolean(attribute(presentationRoot, 'compatMode'), false),
      removePersonalInformationOnSave: boolean(attribute(presentationRoot, 'removePersonalInfoOnSave'), false),
      rightToLeft: boolean(attribute(presentationRoot, 'rtl'), false),
      saveSubsetFonts: boolean(attribute(presentationRoot, 'saveSubsetFonts'), false),
      serverZoom: attribute(presentationRoot, 'serverZoom') ?? '50%',
      strictFirstAndLastCharacters: boolean(attribute(presentationRoot, 'strictFirstAndLastChars'), true),
    }),
    package: Object.freeze({
      properties: packageModel.properties,
      propertyParts: packageModel.propertyParts,
      specialParts: packageModel.specialParts,
    }),
  });
}

function parseSlide({ slideSize, addResource, commentAuthors, modernCommentAuthors, entries, index, packageModel, profile, record, themes,
  notesMastersByPart, layoutsByPart, mastersByPart, textStylesByPart, defaultTextStyle }) {
  const document = parse(entries, record.partPath);
  const slideRoot = root(document);
  const commonSlide = firstChild(slideRoot, 'cSld');
  const shapeTree = firstChild(commonSlide, 'spTree');
  const layout = record.layout ? layoutsByPart.get(record.layout.partPath) : undefined;
  const master = record.master ? mastersByPart.get(record.master.partPath) : undefined;
  const theme = effectivePartTheme(entries, record.relationships, slideRoot,
    layout?.theme ?? master?.theme ?? (record.theme ? themes.get(record.theme.partPath) : undefined),
    master?.theme?.colorMap);
  const rawElements = parsePptxShapeTree({
    entries,
    shapeTree,
    relationships: record.relationships,
    packageModel,
    addResource,
    theme,
    inheritedTextStyles: placeholder => inheritedPlaceholderTextStyles(placeholder, layout, master, textStylesByPart, defaultTextStyle),
  });
  const timing = firstChild(slideRoot, 'timing');
  const elements = attachMediaPlayback(
    resolveSlidePlaceholders(rawElements, layout?.elements ?? [], master?.elements ?? [], {
      directPartPath: record.partPath, layoutPartPath: layout?.partPath, masterPartPath: master?.partPath,
    }),
    parseMediaPlayback(timing),
  );
  const inheritedElements = inheritedSlideElements(layout, master, boolean(attribute(slideRoot, 'showMasterSp'), true));
  const legacy = profile.conformance === 'transitional' ? readLegacyPptx({ entries, relationships: record.relationships, packageModel, addResource },
    commonSlide, slideSize, picture => parsePptxShapeTree({ entries, shapeTree: { children: [picture] },
      relationships: record.relationships, packageModel, addResource, theme })[0]) : undefined;
  const notes = parseNotes(entries, packageModel, record, profile, addResource, theme, notesMastersByPart);
  const comments = parseComments(entries, packageModel, record, profile, commentAuthors);
  const chartExtensions = readPptxSlideChartExtensions(entries, record.relationships);
  const models3d = readPptxSlideModels(record.partPath, profile.presentationml, { entries, relationships: record.relationships,
    contentTypes: packageModel.contentTypes, relationshipNamespace: profile.relationshipAttributes, addResource });
  const modernComments = parsePptxModernCommentsForSlide(entries, packageModel, record, modernCommentAuthors, elements);
  const attachedMetadata = readPptxAttachedMetadata(entries, packageModel, profile, record.partPath, slideRoot, commonSlide);
  const directBackground = parsePptxBackground(commonSlide, theme, {
    entries, packageModel, addResource, relationshipMap: new Map(record.relationships.map(relation => [relation.id, relation])),
  });
  const defaultBackground = Object.freeze({ kind: 'properties', fill: Object.freeze({ kind: 'solid', color: '#FFFFFF' }) });
  const inheritedBackground = layout?.background ?? master?.background ?? defaultBackground;
  const inheritedBackgroundOrigin = layout?.background ? 'layout' : master?.background ? 'master' : 'default';
  return Object.freeze({
    id: record.id,
    relationshipId: record.relationshipId,
    partPath: record.partPath,
    name: attribute(commonSlide, 'name') ?? `Slide ${index + 1}`,
    hidden: boolean(attribute(slideRoot, 'show'), true) === false,
    showMasterShapes: boolean(attribute(slideRoot, 'showMasterSp'), true),
    showMasterPlaceholderAnimations: boolean(attribute(slideRoot, 'showMasterPhAnim'), true),
    background: directBackground ?? inheritedBackground,
    ...(directBackground ? { directBackground } : {}),
    inheritedBackground,
    inheritedBackgroundOrigin,
    backgroundOrigin: directBackground ? 'slide' : inheritedBackgroundOrigin,
    directElements: rawElements,
    elements,
    inheritedElements,
    ...(legacy ? { legacy } : {}),
    ...(layout ? { layout: partReference(layout) } : {}),
    ...(master ? { master: partReference(master) } : {}),
    ...(theme ? { theme } : {}),
    notes,
    comments,
    modernComments,
    ...(chartExtensions.length ? { chartExtensions } : {}),
    ...(models3d.length ? { models3d } : {}),
    ...(attachedMetadata ? { attachedMetadata } : {}),
    transition: parseTransition(firstChild(slideRoot, 'transition'), record.relationships, addResource),
    animations: parseAnimations(timing),
    timingNodeIds: Object.freeze(elementDescendants(timing, 'cTn')
      .map((node) => attribute(node, 'id')).filter(Boolean)),
    customerData: parseRelationshipReferences(firstChild(slideRoot, 'custDataLst')),
    tags: parseRelationshipReferences(firstChild(commonSlide, 'tags')),
  });
}

function attachMediaPlayback(elements, playbackByShapeId) {
  return Object.freeze(elements.map((element) => {
    if (element.children?.length) return Object.freeze({ ...element, children: attachMediaPlayback(element.children, playbackByShapeId) });
    const playback = playbackByShapeId.get(element.id);
    return playback ? Object.freeze({ ...element, playback }) : element;
  }));
}

function parseMediaPlayback(timing) {
  const output = new Map();
  if (!timing) return output;
  for (const mediaNode of allDescendants(timing).filter(({ name }) => ['audio', 'video'].includes(name.localName))) {
    const common = firstChild(mediaNode, 'cMediaNode');
    const shapeId = attribute(firstDescendant(common, 'spTgt'), 'spid');
    if (!common || !shapeId || output.has(shapeId)) continue;
    const timeNode = firstChild(common, 'cTn');
    const repeatCount = attribute(timeNode, 'repeatCount');
    const starts = elementChildren(firstChild(timeNode, 'stCondLst'), 'cond');
    const simpleStart = starts.length === 1 ? starts[0] : undefined;
    const delay = optionalInteger(attribute(simpleStart, 'delay'));
    const canStartOnLoad = simpleStart && !attribute(simpleStart, 'evt') && !elementChildren(simpleStart).length && delay !== undefined;
    const startsOnClick = attribute(simpleStart, 'evt') === 'onClick'
      && attribute(firstDescendant(simpleStart, 'spTgt'), 'spid') === shapeId;
    output.set(shapeId, Object.freeze(compact({
      volume: fixedPercentage(attribute(common, 'vol'), 50),
      muted: boolean(attribute(common, 'mute'), false),
      playAcrossSlides: integer(attribute(common, 'numSld'), 1),
      showWhenStopped: boolean(attribute(common, 'showWhenStopped'), true),
      loop: repeatCount === 'indefinite' || (Number.isFinite(Number(repeatCount)) && Number(repeatCount) > 1000),
      rewind: attribute(timeNode, 'fill') === 'remove',
      autoplay: canStartOnLoad ? true : startsOnClick ? false : undefined,
      startDelayMs: canStartOnLoad ? delay : undefined,
      ...(mediaNode.name.localName === 'video' ? { fullScreen: boolean(attribute(mediaNode, 'fullScrn'), false) } : {}),
      ...(mediaNode.name.localName === 'audio' ? { narration: boolean(attribute(mediaNode, 'isNarration'), false) } : {}),
    })));
  }
  return output;
}

function fixedPercentage(value, fallback) {
  if (value === undefined) return fallback;
  const parsed = value.endsWith('%') ? Number(value.slice(0, -1)) : Number(value) / 1000;
  if (!Number.isFinite(parsed)) return fallback;
  return Math.max(0, Math.min(100, Math.round(parsed * 1000) / 1000));
}

function masterPlaceholderType(type) {
  if (type === 'ctrTitle') return 'title';
  return ['obj', 'chart', 'tbl', 'dgm', 'media', 'pic', 'clipArt'].includes(type) ? 'body' : type;
}

function findPlaceholderSources(placeholder, layoutElements, masterElements) {
  const index = placeholder.index ?? 0;
  const layoutsAtIndex = layoutElements.filter(candidate => candidate.placeholder && (candidate.placeholder.index ?? 0) === index);
  const layout = layoutsAtIndex.length === 1 ? layoutsAtIndex[0]
    : layoutsAtIndex.find(candidate => candidate.placeholder.type === placeholder.type);
  const type = layout?.placeholder.type ?? placeholder.type;
  const matchingType = match => masterElements.filter(candidate => candidate.placeholder?.type === match);
  const masterCandidates = matchingType(type);
  const masters = masterCandidates.length ? masterCandidates : matchingType(masterPlaceholderType(type));
  const master = masters.find(candidate => (candidate.placeholder.index ?? 0) === (layout?.placeholder.index ?? index)) ?? masters[0];
  return { layout, master, type };
}

function inheritedPlaceholderTextStyles(placeholder, layout, master, stylesByPart, defaultTextStyle, ownStyles) {
  if (!placeholder || placeholder.index === 0xffffffff) return [];
  const sources = findPlaceholderSources(placeholder, layout?.elements ?? [], master?.elements ?? []);
  const layoutStyles = stylesByPart.get(layout?.partPath);
  const masterStyles = stylesByPart.get(master?.partPath);
  const type = masterPlaceholderType(sources.type);
  const role = type === 'title' ? 'titleStyle' : type === 'body' || type === 'subTitle' ? 'bodyStyle' : 'otherStyle';
  return [layoutStyles?.placeholders.get(sources.layout?.id), masterStyles?.placeholders.get(sources.master?.id),
    firstChild(ownStyles ?? masterStyles?.defaults, role), defaultTextStyle].filter(Boolean);
}

function resolveSlidePlaceholders(elements, layoutElements, masterElements, source = {}) {
  return Object.freeze(elements.map((element) => {
    if (!element.placeholder || element.placeholder.index === 0xffffffff) return element;
    const { layout, master } = findPlaceholderSources(element.placeholder, layoutElements, masterElements);
    const inherited = layout ? mergePlaceholder(master, layout) : master;
    if (!inherited) return element;
    const identify = (item, partPath) => item && partPath ? Object.freeze({
      partPath, shapeId: item.id, type: item.placeholder.type, index: item.placeholder.index ?? 0,
    }) : undefined;
    return Object.freeze({
      ...mergePlaceholder(inherited, element),
      placeholderSources: Object.freeze(compact({
        direct: identify(element, source.directPartPath),
        layout: identify(layout, source.layoutPartPath),
        master: identify(master, source.masterPartPath),
        transform: element.transformExplicit ? 'direct' : layout?.transformExplicit ? 'layout' : master?.transformExplicit ? 'master' : undefined,
      })),
    });
  }));
}

function inheritedSlideElements(layout, master, showMasterShapes) {
  const layoutElements = layout?.elements ?? [];
  const inherited = [];
  if (showMasterShapes && layout?.showMasterShapes !== false) {
    for (const element of master?.elements ?? []) {
      if (!element.placeholder) inherited.push(Object.freeze({ ...element, inheritedFrom: 'master' }));
    }
  }
  // Placeholder prompts belong to the template. A slide paints its own placeholder content.
  for (const element of layoutElements) {
    if (!element.placeholder) inherited.push(Object.freeze({ ...element, inheritedFrom: 'layout' }));
  }
  return Object.freeze(inherited);
}

function mergePlaceholder(base, direct) {
  if (!base) return direct;
  if (!direct) return base;
  return {
    ...base,
    ...direct,
    bounds: direct.transformExplicit ? direct.bounds : base.bounds,
    rotation: direct.transformExplicit ? direct.rotation : base.rotation,
    flipHorizontal: direct.transformExplicit ? direct.flipHorizontal : base.flipHorizontal,
    flipVertical: direct.transformExplicit ? direct.flipVertical : base.flipVertical,
    transformExplicit: direct.transformExplicit || base.transformExplicit,
    geometry: direct.geometry ?? base.geometry,
    fill: direct.fill ?? base.fill,
    line: direct.line ?? base.line,
    effects: direct.effects?.length ? direct.effects : base.effects,
    text: direct.text,
    textBody: direct.textBody ? Object.freeze({
      ...base.textBody,
      ...direct.textBody,
      properties: Object.freeze({ ...(base.textBody?.properties ?? {}), ...(direct.textBody.properties ?? {}) }),
      paragraphs: direct.textBody.paragraphs,
      text: direct.textBody.text,
    }) : undefined,
  };
}

export function resolvePptxSlidePlaceholders(elements, layoutElements, masterElements) {
  return resolveSlidePlaceholders(elements, layoutElements, masterElements);
}

export function inheritedPptxSlideElements(layout, master, showMasterShapes) {
  return inheritedSlideElements(layout, master, showMasterShapes);
}

export function pptxPartReference(part) {
  return partReference(part);
}

function parseInheritedPart({ addResource, entries, packageModel, record, rootName, theme: baseTheme, masterColorMap, textStylesByPart,
  master, defaultTextStyle }) {
  const document = parse(entries, record.partPath);
  const partRoot = root(document);
  const commonSlide = firstChild(partRoot, 'cSld');
  const relationships = pptxRelationshipsFor(packageModel, record.partPath);
  const theme = effectivePartTheme(entries, relationships, partRoot, baseTheme, masterColorMap);
  const headerFooterNode = firstChild(partRoot, 'hf');
  const defaults = firstChild(partRoot, 'txStyles');
  const placeholders = textStylesByPart ? new Map() : undefined;
  if (placeholders) textStylesByPart.set(record.partPath, { defaults, placeholders });
  return Object.freeze({
    ...record,
    ...(theme ? { theme } : {}),
    name: attribute(commonSlide, 'name') ?? ({
      sldLayout: 'Layout', notesMaster: 'Notes Master', handoutMaster: 'Handout Master',
    }[rootName] ?? 'Master'),
    type: attribute(partRoot, 'type'),
    preserve: boolean(attribute(partRoot, 'preserve'), false),
    showMasterShapes: boolean(attribute(partRoot, 'showMasterSp'), true),
    showMasterPlaceholderAnimations: boolean(attribute(partRoot, 'showMasterPhAnim'), true),
    ...(headerFooterNode ? { headerFooter: Object.freeze(Object.fromEntries(
      ['dt', 'sldNum', 'hdr', 'ftr'].map(key => [key, boolean(attribute(headerFooterNode, key), true)]),
    )) } : {}),
    background: parsePptxBackground(commonSlide, theme, {
      entries, packageModel, addResource, relationshipMap: new Map(relationships.map(relation => [relation.id, relation])),
    }),
    elements: parsePptxShapeTree({
      entries,
      shapeTree: firstChild(commonSlide, 'spTree'),
      relationships,
      packageModel,
      addResource,
      theme,
      placeholderListStyles: placeholders,
      inheritedTextStyles: textStylesByPart ? placeholder =>
        inheritedPlaceholderTextStyles(placeholder, undefined, master, textStylesByPart, defaultTextStyle, defaults) : undefined,
    }),
  });
}

function effectivePartTheme(entries, relationships, root, theme, masterColorMap = PPTX_STANDARD_COLOR_MAP) {
  const override = firstChild(root, 'clrMapOvr');
  const mapping = firstChild(root, 'clrMap') ?? firstChild(override, 'overrideClrMapping');
  const colorMap = mapping ? parsePptxColorMap(mapping, masterColorMap)
    : firstChild(override, 'masterClrMapping') ? masterColorMap
      : theme?.colorMap ?? masterColorMap;
  const themeOverride = relationships.find(({ type, targetMode }) =>
    type.endsWith('/themeOverride') && targetMode === 'Internal');
  const variant = themeOverride ? parsePptxTheme(entries, themeOverride.resolvedTarget, theme) : theme;
  return pptxThemeWithColorMap(variant, colorMap);
}

function parseNotes(entries, packageModel, slideRecord, profile, addResource, slideTheme, notesMastersByPart) {
  const relation = slideRecord.relationships.find(({ type }) => type === `${profile.documentRelationships}/notesSlide`);
  if (!relation || relation.targetMode !== 'Internal' || !entries.has(relation.resolvedTarget)) {
    return Object.freeze({ partPath: undefined, text: '', elements: Object.freeze([]), inheritedElements: Object.freeze([]) });
  }
  const document = parse(entries, relation.resolvedTarget);
  const notesRoot = root(document);
  const commonSlide = firstChild(notesRoot, 'cSld');
  const relationships = pptxRelationshipsFor(packageModel, relation.resolvedTarget);
  const masterRelationship = relationships.find(({ type }) => type === `${profile.documentRelationships}/notesMaster`);
  const master = masterRelationship?.targetMode === 'Internal'
    ? notesMastersByPart.get(masterRelationship.resolvedTarget)
    : undefined;
  const theme = effectivePartTheme(entries, relationships, notesRoot, master?.theme ?? slideTheme, master?.theme?.colorMap);
  const rawElements = parsePptxShapeTree({
    entries,
    shapeTree: firstChild(commonSlide, 'spTree'),
    relationships,
    packageModel,
    addResource,
    theme,
  });
  const elements = resolveSlidePlaceholders(rawElements, [], master?.elements ?? [], {
    directPartPath: relation.resolvedTarget, masterPartPath: master?.partPath,
  });
  const showMasterShapes = boolean(attribute(notesRoot, 'showMasterSp'), true);
  const inheritedElements = inheritedSlideElements(undefined, master, showMasterShapes);
  const bodyElements = elements.filter(({ placeholder }) => placeholder?.type === 'body');
  const text = (bodyElements.length > 0 ? bodyElements : elements)
    .map((element) => element.text ?? '')
    .filter(Boolean)
    .join('\n');
  return Object.freeze({
    partPath: relation.resolvedTarget,
    text,
    elements,
    inheritedElements,
    showMasterShapes,
    showMasterPlaceholderAnimations: boolean(attribute(notesRoot, 'showMasterPhAnim'), true),
    background: parsePptxBackground(commonSlide, theme, {
      entries, packageModel, addResource, relationshipMap: new Map(relationships.map(relation => [relation.id, relation])),
    })
      ?? master?.background
      ?? Object.freeze({ kind: 'properties', fill: Object.freeze({ kind: 'solid', color: '#FFFFFF' }) }),
    ...(master ? { master: partReference(master) } : {}),
    ...(theme ? { theme } : {}),
  });
}

function parseComments(entries, packageModel, slideRecord, profile, commentAuthors) {
  const relationships = slideRecord.relationships.filter(({ type }) =>
    type === `${profile.documentRelationships}/comments`);
  return Object.freeze(relationships.flatMap((relation) => {
    if (relation.targetMode !== 'Internal' || !entries.has(relation.resolvedTarget)) return [];
    const document = parse(entries, relation.resolvedTarget);
    const commentRoot = root(document);
    return elementDescendants(commentRoot, 'cm').map((comment) => {
      const position = firstChild(comment, 'pos');
      const text = elementText(firstChild(comment, 'text')) || elementDescendants(comment, 't').map(elementText).join('');
      const authorId = attribute(comment, 'authorId');
      const author = commentAuthors.get(authorId);
      return Object.freeze(compact({
        id: attribute(comment, 'id') ?? attribute(comment, 'idx') ?? '',
        index: attribute(comment, 'idx'),
        authorId,
        authorName: author?.name,
        authorInitials: author?.initials,
        authorUserId: author?.userId,
        authorProviderId: author?.providerId,
        createdAt: attribute(comment, 'dt'),
        text,
        position: position ? Object.freeze({ x: number(attribute(position, 'x'), 0), y: number(attribute(position, 'y'), 0) }) : undefined,
        partPath: relation.resolvedTarget,
      }));
    });
  }));
}

function parseCommentAuthors(entries, part) {
  if (!part?.partPath || !entries.has(part.partPath)) return new Map();
  const document = parse(entries, part.partPath);
  return new Map(elementDescendants(root(document), 'cmAuthor').map((author) => {
    const id = attribute(author, 'id');
    const presence = parseLegacyCommentAuthorPresence(author);
    return [id, Object.freeze({
      id,
      name: attribute(author, 'name'),
      initials: attribute(author, 'initials'),
      lastIndex: attribute(author, 'lastIdx'),
      partPath: part.partPath,
      ...presence,
    })];
  }));
}

function parseLegacyCommentAuthorPresence(author) {
  const namespaceUri = author.name.namespaceUri;
  const extensionList = firstChildInNamespace(author, 'extLst', namespaceUri);
  const extensions = elementChildrenInNamespace(extensionList, 'ext', namespaceUri)
    .filter((extension) => attribute(extension, 'uri') === LEGACY_COMMENT_PRESENCE_EXTENSION_URI);
  if (extensions.length > 1) throw new Error('PPTX legacy comment author has duplicate presence extensions');
  if (extensions.length === 0) return {};
  const elements = elementChildrenInNamespace(extensions[0], 'presenceInfo', OOXML_NAMESPACE.powerpoint2012);
  if (elements.length !== 1) throw new Error('PPTX legacy comment author presence extension must contain exactly one presenceInfo');
  const userId = attribute(elements[0], 'userId');
  const providerId = attribute(elements[0], 'providerId');
  if (!userId || !providerId) throw new Error('PPTX legacy comment author presenceInfo requires userId and providerId');
  return { userId, providerId };
}

function parseTransition(node, relationships = [], addResource = () => '') {
  if (!node) return undefined;
  const transition = elementChildren(node).find(({ name }) => name.localName !== 'sndAc' && name.localName !== 'extLst');
  const soundAction = firstChild(node, 'sndAc');
  const startSound = firstDescendant(soundAction, 'stSnd');
  const embeddedSound = firstDescendant(startSound, 'snd');
  const soundRelationshipId = relationshipAttribute(embeddedSound, 'embed');
  const soundName = attribute(embeddedSound, 'name');
  const soundRelationship = relationships.find(({ id }) => id === soundRelationshipId);
  const soundResourceId = soundRelationship?.targetMode === 'Internal'
    && soundRelationship.type.endsWith('/audio')
    && soundRelationship.resolvedTarget
    ? addResource(soundRelationship.resolvedTarget)
    : undefined;
  return Object.freeze(compact({
    type: transition?.name.localName ?? 'none',
    morphOption: transition?.name.namespaceUri === OOXML_NAMESPACE.powerpoint2015Morph
      ? attribute(transition, 'option') : undefined,
    direction: transition ? attribute(transition, 'dir') : undefined,
    orientation: transition ? attribute(transition, 'orient') : undefined,
    throughBlack: transition ? optionalBoolean(attribute(transition, 'thruBlk')) : undefined,
    spokes: transition ? optionalInteger(attribute(transition, 'spokes')) : undefined,
    advanceAfterMs: optionalInteger(attribute(node, 'advTm')),
    advanceOnClick: boolean(attribute(node, 'advClick'), true),
    durationMs: optionalInteger(getOoxmlAttribute(node, OOXML_NAMESPACE.powerpoint2010, 'dur')),
    speed: attribute(node, 'spd') ?? 'fast',
    sound: startSound ? Object.freeze({
      relationshipId: soundRelationshipId,
      ...(soundResourceId ? { resourceId: soundResourceId } : {}),
      ...(soundName ? { name: soundName } : {}),
      loop: boolean(attribute(startSound, 'loop'), false),
    }) : undefined,
    stopSound: firstDescendant(soundAction, 'endSnd') ? true : undefined,
  }));
}

function parseAnimations(timing) {
  if (!timing) return Object.freeze([]);
  const output = [];
  const builds = new Map(elementChildren(firstChild(timing, 'bldLst'), 'bldP').map(entry =>
    [attribute(entry, 'spid') + ':' + attribute(entry, 'grpId'), entry]));
  const clickTrigger = node => {
    const start = firstChild(node, 'stCondLst');
    const condition = elementChildren(start, 'cond').find(item => attribute(item, 'evt') === 'onClick' && firstDescendant(item, 'spTgt'));
    return attribute(firstDescendant(condition, 'spTgt'), 'spid');
  };
  const walk = (node, inheritedTrigger) => {
    const isTimeNode = node.name.localName === 'cTn';
    const shapeTrigger = isTimeNode ? clickTrigger(node) ?? inheritedTrigger : inheritedTrigger;
    const presetId = isTimeNode ? attribute(node, 'presetID') : undefined;
    if (presetId) readEffect(node, presetId, shapeTrigger);
    for (const child of elementChildren(node)) walk(child, shapeTrigger);
  };
  const readEffect = (node, presetId, shapeTrigger) => {
    const filter = firstChild(firstChild(node, 'childTnLst'), 'animEffect');
    const timed = attribute(filter,'filter') === 'fade' && attribute(filter,'transition') === 'in' ? filter : node;
    const behavior = firstDescendant(timed, 'cBhvr');
    const target = firstDescendant(behavior ?? node, 'spTgt');
    const condition = firstDescendant(firstChild(node, 'stCondLst'), 'cond');
    const bookmarkTarget = elementDescendants(condition, 'bmkTgt')
      .find(({ name }) => name.namespaceUri === OOXML_NAMESPACE.powerpoint2010);
    const behaviorTimeNode = firstDescendant(behavior, 'cTn');
    const repeated = attribute(node, 'repeatCount');
    const color = attribute(firstDescendant(firstChild(firstDescendant(node, 'animClr'), 'to'), 'srgbClr'), 'val');
    const build = builds.get(attribute(target, 'spid') + ':' + attribute(node, 'grpId'));
    const paragraphRange = firstDescendant(target, 'pRg');
    output.push(Object.freeze(compact({
      id: attribute(node, 'id') ?? '',
      behaviorTimeNodeId: attribute(behaviorTimeNode, 'id'),
      presetId: integer(presetId, 0),
      presetClass: attribute(node, 'presetClass'),
      presetSubtype: optionalInteger(attribute(node, 'presetSubtype')),
      preset: animationPreset(attribute(node, 'presetClass'), integer(presetId, 0)),
      trigger: bookmarkTarget ? 'mediaBookmark' : shapeTrigger ? 'shapeClick' : animationTrigger(attribute(node, 'nodeType')),
      triggerShapeId: bookmarkTarget ? undefined : shapeTrigger,
      sequenceTrigger: shapeTrigger ? animationTrigger(attribute(node, 'nodeType')) : undefined,
      mediaBookmarkTrigger: bookmarkTarget ? Object.freeze({
        mediaShapeId: attribute(bookmarkTarget, 'spid') ?? '',
        bookmarkName: attribute(bookmarkTarget, 'bmkName') ?? '',
      }) : undefined,
      targetShapeId: attribute(target, 'spid'),
      delayMs: duration(attribute(condition, 'delay')),
      durationMs: duration(attribute(node, 'dur') ?? (timed !== node ? attribute(behaviorTimeNode, 'dur') : undefined)),
      repeatCount: repeated,
      repeatTimes: animationPercentage(repeated),
      accelerate: animationPercentage(attribute(node, 'accel')),
      decelerate: animationPercentage(attribute(node, 'decel')),
      color: /^[0-9a-f]{6}$/iu.test(color ?? '') ? '#' + color.toUpperCase() : undefined,
      motionPath: attribute(firstDescendant(node, 'animMotion'), 'path'),
      paragraphBuild: attribute(build, 'build'),
      paragraphStart: optionalInteger(attribute(paragraphRange, 'st')),
      paragraphEnd: optionalInteger(attribute(paragraphRange, 'end')),
      autoReverse: optionalBoolean(attribute(node, 'autoRev')),
      fill: attribute(node, 'fill'),
      restart: attribute(node, 'restart'),
    })));
  };
  walk(timing);
  return Object.freeze(output);
}

function animationPercentage(value) {
  if (value === undefined || value === 'indefinite') return undefined;
  const number = value.endsWith('%') ? Number.parseFloat(value) : Number(value) / 1000;
  return Number.isFinite(number) ? number : undefined;
}

function animationTrigger(nodeType) {
  return ({
    clickEffect: 'onClick',
    withEffect: 'withPrevious',
    afterEffect: 'afterPrevious',
  })[nodeType] ?? 'onClick';
}

function animationPreset(presetClass, presetId) {
  const common = {
    'entr:1': 'appear', 'entr:2': 'fly-in', 'entr:10': 'fade',
    'exit:1': 'disappear', 'exit:2': 'fly-out', 'exit:10': 'fade-out',
    'emph:1': 'change-fill-color', 'path:1': 'motion-path',
  };
  return common[`${presetClass}:${presetId}`] ?? `preset-${presetClass ?? 'unknown'}-${presetId}`;
}

function parseSections(rootElement) {
  const list = presentationSectionList(rootElement);
  return Object.freeze(elementChildrenInNamespace(list, 'section', OOXML_NAMESPACE.powerpoint2010).map((section) => Object.freeze({
    id: attribute(section, 'id') ?? '',
    name: attribute(section, 'name') ?? '',
    slideIds: Object.freeze(elementChildrenInNamespace(
      firstChildInNamespace(section, 'sldIdLst', OOXML_NAMESPACE.powerpoint2010),
      'sldId',
      OOXML_NAMESPACE.powerpoint2010,
    ).map((item) => attribute(item, 'id') ?? '').filter(Boolean)),
  })));
}

function presentationSectionList(rootElement) {
  const presentationNamespace = rootElement?.name?.namespaceUri;
  const extensionList = firstChildInNamespace(rootElement, 'extLst', presentationNamespace);
  const extension = elementChildrenInNamespace(extensionList, 'ext', presentationNamespace)
    .find((candidate) => attribute(candidate, 'uri') === SECTION_EXTENSION_URI);
  return firstChildInNamespace(extension, 'sectionLst', OOXML_NAMESPACE.powerpoint2010);
}

function parseCustomShows(rootElement, slides) {
  const list = firstChild(rootElement, 'custShowLst');
  return Object.freeze(elementChildren(list, 'custShow').map((show) => {
    const relationshipIds = elementDescendants(show, 'sld').map((item) => relationshipAttribute(item, 'id')).filter(Boolean);
    return Object.freeze({
      id: attribute(show, 'id') ?? '',
      name: attribute(show, 'name') ?? '',
      relationshipIds: Object.freeze(relationshipIds),
      slideIds: Object.freeze(relationshipIds.flatMap((relationshipId) => {
        const slide = slides.find((candidate) => candidate.relationshipId === relationshipId);
        return slide ? [slide.id] : [];
      })),
    });
  }));
}

function parseShowProperties(show) {
  if (!show) return Object.freeze({
    mode: 'present', loop: false, showNarration: false, showAnimation: true, useTimings: true,
    selection: Object.freeze({ kind: 'all' }),
  });
  const browse = firstChild(show, 'browse');
  const kiosk = firstChild(show, 'kiosk');
  const range = firstChild(show, 'sldRg');
  const customShow = firstChild(show, 'custShow');
  const rgb = firstDescendant(firstChild(show, 'penClr'), 'srgbClr');
  const rawColor = attribute(rgb, 'val');
  const selection = range
    ? Object.freeze({ kind: 'range', start: integer(attribute(range, 'st'), 1), end: integer(attribute(range, 'end'), 1) })
    : customShow
      ? Object.freeze({ kind: 'customShow', id: attribute(customShow, 'id') ?? '' })
      : Object.freeze({ kind: 'all' });
  return Object.freeze(compact({
    mode: kiosk ? 'kiosk' : browse ? 'browse' : 'present',
    ...(browse ? { showScrollbar: boolean(attribute(browse, 'showScrollbar'), true) } : {}),
    ...(kiosk ? { restartMilliseconds: integer(attribute(kiosk, 'restart'), 300_000) } : {}),
    loop: boolean(attribute(show, 'loop'), false),
    showNarration: boolean(attribute(show, 'showNarration'), false),
    showAnimation: boolean(attribute(show, 'showAnimation'), true),
    useTimings: boolean(attribute(show, 'useTimings'), true),
    selection,
    penColor: rawColor && /^[0-9a-f]{6}$/iu.test(rawColor) ? `#${rawColor.toUpperCase()}` : undefined,
  }));
}

function parsePrintProperties(element) {
  return Object.freeze({
    printWhat: attribute(element, 'prnWhat') ?? 'slides',
    colorMode: attribute(element, 'clrMode') ?? 'clr',
    frameSlides: boolean(attribute(element, 'frameSlides'), false),
    printHiddenSlides: boolean(attribute(element, 'hiddenSlides'), false),
    scaleToFitPaper: boolean(attribute(element, 'scaleToFitPaper'), false),
  });
}

function parseEmbeddedFonts(rootElement, packageModel, presentationPart, entries, addResource) {
  const relationships = pptxRelationshipsFor(packageModel, presentationPart);
  return Object.freeze(elementChildren(firstChild(rootElement, 'embeddedFontLst'), 'embeddedFont').map((font) => {
    const typeface = attribute(firstChild(font, 'font'), 'typeface') ?? '';
    const variants = {};
    for (const kind of ['regular', 'bold', 'italic', 'boldItalic']) {
      const relationshipId = relationshipAttribute(firstChild(font, kind), 'id');
      const relationship = relationships.find(({ id }) => id === relationshipId);
      if (!relationshipId) continue;
      const partPath = relationship?.targetMode === 'Internal' && relationship.type.endsWith('/font') ? relationship.resolvedTarget : undefined;
      const bytes = partPath ? entries.get(partPath) : undefined;
      const loaded = bytes ? readPptxEmbeddedFont(bytes) : undefined;
      variants[kind] = Object.freeze(compact({
        relationshipId, partPath,
        resourceId: loaded ? addResource(partPath, loaded.mimeType) : undefined,
        encoding: loaded?.encoding,
        status: loaded ? 'available' : bytes ? 'unsupported' : 'unavailable',
      }));
    }
    return Object.freeze({ typeface, variants: Object.freeze(variants) });
  }));
}

function parseRelationshipReferences(node) {
  return Object.freeze(allDescendants(node).flatMap((element) => element.attributes
    .filter(({ name }) => name.namespaceUri.includes('/relationships'))
    .map(({ value }) => value)));
}

function relatedRecord(packageModel, sourcePart, relationshipKind, records) {
  const relationship = pptxRelationshipsFor(packageModel, sourcePart).find(({ type, targetMode }) =>
    targetMode === 'Internal' && type.endsWith(`/${relationshipKind}`));
  return relationship
    ? records.find(({ partPath }) => partPath === relationship.resolvedTarget)
    : undefined;
}

function partReference(part) {
  return Object.freeze(compact({ id: part.id, relationshipId: part.relationshipId, partPath: part.partPath, name: part.name, type: part.type }));
}

function parse(entries, partPath) {
  return processMarkupCompatibility(
    parseOoxmlXml(readArchiveText(entries, partPath), partPath),
    SUPPORTED_PPTX_NAMESPACES,
  );
}

function root(document) {
  return document.children.find(({ kind }) => kind === 'element');
}

function elementChildren(node, localName) {
  const children = node?.children?.filter(({ kind }) => kind === 'element') ?? [];
  return localName ? children.filter(({ name }) => name.localName === localName) : children;
}

function elementChildrenInNamespace(node, localName, namespaceUri) {
  return elementChildren(node, localName).filter(({ name }) => name.namespaceUri === namespaceUri);
}

function firstChildInNamespace(node, localName, namespaceUri) {
  return elementChildrenInNamespace(node, localName, namespaceUri)[0];
}

function firstChild(node, localName) {
  return elementChildren(node, localName)[0];
}

function firstDescendant(node, localName) {
  if (!node) return undefined;
  for (const child of elementChildren(node)) {
    if (child.name.localName === localName) return child;
    const found = firstDescendant(child, localName);
    if (found) return found;
  }
  return undefined;
}

function allDescendants(node) {
  return elementChildren(node).flatMap((child) => [child, ...allDescendants(child)]);
}

function elementDescendants(node, localName) {
  return allDescendants(node).filter(({ name }) => name.localName === localName);
}

function elementText(node) {
  if (!node) return '';
  return node.children.map((child) => child.kind === 'text' || child.kind === 'cdata' ? child.value : child.kind === 'element' ? elementText(child) : '').join('');
}

function relationshipAttribute(node, localName) {
  return node?.attributes.find(({ name }) => name.localName === localName && name.namespaceUri.includes('/relationships'))?.value;
}

function attribute(node, localName) {
  return node?.attributes.find(({ name }) => name.localName === localName)?.value;
}

function compact(value) {
  return Object.fromEntries(Object.entries(value).filter(([, item]) => item !== undefined));
}

function number(value, fallback) {
  const parsed = Number(value);
  return Number.isFinite(parsed) ? parsed : fallback;
}

function positiveNumber(value, fallback) {
  const parsed = number(value, fallback);
  return parsed > 0 ? parsed : fallback;
}

function integer(value, fallback) {
  const parsed = Number(value);
  return Number.isSafeInteger(parsed) ? parsed : fallback;
}

function optionalInteger(value) {
  if (value === undefined) return undefined;
  const parsed = Number(value);
  return Number.isSafeInteger(parsed) ? parsed : undefined;
}

function boolean(value, fallback) {
  if (value === undefined) return fallback;
  return value === '1' || value === 'true' || value === 'on';
}

function optionalBoolean(value) {
  return value === undefined ? undefined : boolean(value, false);
}

function duration(value) {
  if (value === undefined || value === 'indefinite') return undefined;
  if (/^\d+$/u.test(value)) return Number(value);
  const clock = /^(?:(\d+):)?(\d+):(\d+(?:\.\d+)?)$/u.exec(value);
  if (!clock) return undefined;
  return Math.round(((Number(clock[1] ?? 0) * 60 + Number(clock[2])) * 60 + Number(clock[3])) * 1000);
}
