// @ts-nocheck
// Ported from Echo Ink Studio echoink.growth.document.pptx/src/pptxRuntime/presentation/presentationModel.mjs
import { freezePptxTiming, pptxTimingNodeIds, projectPptxAnimations } from '../ast/timingModel.js';
import { OOXML_NAMESPACE } from '@mokrew/document/opc/ooxml/namespaces';
import { getOoxmlAttribute } from '@mokrew/document/opc/ooxml/xmlAst';
import { readPptxMarkupPart, sourcePptxPictureMarkup, sourcePptxSlideMarkup, sourcePptxTextMarkup, sourcePptxTimingMarkup } from '../parser/markup.js';
import { freezePptxTextMarkup } from '../ast/textBody.js';
import {
  inspectPptxPackage,
  pptxRelationshipsFor,
} from './package.js';
import {
  parsePptxBackground,
  parsePptxColorMap,
  parsePptxShapeTree,
  parsePptxTableStyleCatalog, pptxTableStyleThemeKey,
  parsePptxTextBody,
  parsePptxTheme,
  pptxThemeWithColorMap,
  projectPptxThemeMarkup,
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
import { DEFAULT_PPTX_PRINT_PROPERTIES, pptxHandoutPrintLayout } from '../ast/printProperties.js';

const DEFAULT_SLIDE_SIZE = Object.freeze({ width: 9_144_000, height: 5_143_500 });
const DEFAULT_NOTES_SIZE = Object.freeze({ width: 6_858_000, height: 9_144_000 });
const SECTION_EXTENSION_URI = '{521415D9-36F7-43E2-AB2F-B90AF26B5E84}';
const LEGACY_COMMENT_PRESENCE_EXTENSION_URI = '{19B8F6BF-5375-455C-9EA6-DF929625EA0E}';

export function parsePptxPresentationModel(entries, addResource = () => '', inspection = inspectPptxPackage(entries),
  readMarkup = partPath => readPptxMarkupPart(entries, partPath), captureSlideText, captureSlideMedia, captureTextInheritance) {
  const { packageModel, parts, profile } = inspection;
  const presentationRoot = root(readMarkup(parts.presentation));
  const defaultTextStyle = firstChild(presentationRoot, 'defaultTextStyle');
  const textStylesByPart = new Map();
  const settingsRoot = parts.presentationProperties && root(readMarkup(parts.presentationProperties.partPath));
  const slideSizeNode = firstChild(presentationRoot, 'sldSz');
  const notesSizeNode = firstChild(presentationRoot, 'notesSz');
  const themes = new Map(parts.themes.map(({ partPath }) => [partPath, parsePptxTheme(entries, partPath)]));
  const commentAuthors = parseLegacyCommentAuthors(entries, readMarkup, parts.commentAuthors);
  const modernCommentAuthors = parsePptxModernCommentAuthors(entries, packageModel, parts.presentation);
  const revisionInfo = parsePptxRevisionInfo(entries, packageModel, parts.presentation);
  const changesInfo = parsePptxChangesInfo(entries, packageModel, parts.presentation);
  const attachedMetadata = readPptxAttachedMetadata(entries, packageModel, profile, parts.presentation, presentationRoot);
  const htmlPublication = parts.presentationProperties
    ? readPptxHtmlPublication(packageModel, profile, parts.presentationProperties.partPath, settingsRoot) : undefined;
  const legacyWebProperties = profile.conformance === 'transitional' ? readPptxLegacyWebProperties(profile, settingsRoot) : undefined;
  const notesMasters = parts.notesMasters.map((record) => parseInheritedPart({
    readMarkup,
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
  const handoutMasters = parts.handoutMasters.map((record) => Object.freeze({
    ...parseInheritedPart({
      readMarkup,
      addResource, entries, packageModel, profile, record, rootName: 'handoutMaster',
      theme: record.theme ? themes.get(record.theme.partPath) : undefined,
    }),
    printLayout: pptxHandoutPrintLayout(printProperties, parts.presentationProperties?.partPath),
  }));
  const masters = parts.slideMasters.map((record) => {
    const themeRecord = relatedRecord(packageModel, record.partPath, 'theme', parts.themes);
    return parseInheritedPart({
      readMarkup,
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
      readMarkup,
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
  if (captureTextInheritance) {
    const freeze = node => node && freezePptxTextMarkup(sourcePptxTextMarkup(node));
    captureTextInheritance(Object.freeze({
      defaults: freeze(defaultTextStyle),
      parts: Object.freeze(Object.fromEntries([...textStylesByPart].map(([part, { defaults, placeholders }]) => [part,
        Object.freeze({ defaults: freeze(defaults), placeholders: Object.freeze(Object.fromEntries(
          [...placeholders].map(([id, node]) => [id, freeze(node)]),
        )) })]))),
    }));
  }
  const layoutsByPart = new Map(layouts.map((layout) => [layout.partPath, layout]));
  const slideSize = Object.freeze({
    width: positiveNumber(attribute(slideSizeNode, 'cx'), DEFAULT_SLIDE_SIZE.width),
    height: positiveNumber(attribute(slideSizeNode, 'cy'), DEFAULT_SLIDE_SIZE.height),
  });
  const slides = parts.slides.map((record, index) => parseSlide({
    readMarkup,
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
    captureSlideText,
    captureSlideMedia,
  }));
  const tableThemes = new Map(themes);
  for (const drawing of [...masters, ...layouts, ...slides]) if (drawing.theme) {
    tableThemes.set(pptxTableStyleThemeKey(drawing.theme), drawing.theme);
  }
  const tableStyles = parsePptxTableStyleCatalog(entries, parts.tableStyles, tableThemes, packageModel, addResource);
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
    customShows: parseCustomShows(presentationRoot, slides, profile),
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

function parseSlide({ readMarkup, slideSize, addResource, commentAuthors, modernCommentAuthors, entries, index, packageModel, profile, record, themes,
  notesMastersByPart, layoutsByPart, mastersByPart, textStylesByPart, defaultTextStyle, captureSlideText, captureSlideMedia }) {
  const document = readMarkup(record.partPath);
  const slideRoot = root(document);
  const commonSlide = firstChild(slideRoot, 'cSld');
  const shapeTree = firstChild(commonSlide, 'spTree');
  const layout = record.layout ? layoutsByPart.get(record.layout.partPath) : undefined;
  const master = record.master ? mastersByPart.get(record.master.partPath) : undefined;
  const themeSource = slideThemeSource(record.relationships, slideRoot, readMarkup, record.theme?.partPath);
  const theme = projectPptxSlideTheme(themeSource, layout, master, record.theme && themes.get(record.theme.partPath));
  const textBoxes = captureSlideText ? Object.create(null) : undefined;
  const rawElements = parsePptxShapeTree({
    entries,
    shapeTree,
    relationships: record.relationships,
    packageModel,
    addResource,
    theme,
    pictureMarkupSource: sourcePptxPictureMarkup,
    inheritedTextStyles: placeholder => inheritedPlaceholderTextStyles(placeholder, layout, master, textStylesByPart, defaultTextStyle),
    ...(textBoxes ? { captureTextBody(id, body, placeholder, inheritedListStyles) {
      if (!id) return;
      const sources = placeholder && placeholder.index !== 0xffffffff
        ? findPlaceholderSources(placeholder, layout?.elements ?? [], master?.elements ?? []) : undefined;
      textBoxes[id] = Object.freeze({
        syntax: body && freezePptxTextMarkup(sourcePptxTextMarkup(body)),
        inheritedListStyles: Object.freeze((inheritedListStyles ?? []).map(freezePptxTextMarkup)),
        inheritedBoxProperties: Object.freeze({
          ...sources?.master?.textBody?.properties,
          ...sources?.layout?.textBody?.properties,
        }),
      });
    } } : {}),
  });
  if (textBoxes) captureSlideText(record.id, Object.freeze({
    sourcePart: record.partPath,
    rootName: Object.freeze({ ...slideRoot.name }),
    scope: Object.freeze(slideRoot.attributes.filter(({ name }) =>
      name.namespaceUri === OOXML_NAMESPACE.xmlns || name.namespaceUri === OOXML_NAMESPACE.markupCompatibility)
      .map(attribute => Object.freeze({ ...attribute, name: Object.freeze({ ...attribute.name }) }))),
    boxes: Object.freeze(textBoxes),
  }));
  if (captureSlideMedia && record.relationships.some(relationship => /\/(?:video|audio|media)$/u.test(relationship.type))) {
    const source = sourcePptxSlideMarkup(slideRoot);
    const ids = new Set(record.relationships.filter(relationship => /\/(?:video|audio|media)$/u.test(relationship.type))
      .map(relationship => relationship.id));
    const references = Object.create(null);
    for (const node of [source, ...allDescendants(source)]) {
      for (const { name, value } of node.attributes) {
        if (name.namespaceUri === profile.relationshipAttributes && ids.has(value)
          && ['id', 'embed', 'link'].includes(name.localName)) references[value] = (references[value] ?? 0) + 1;
      }
    }
    captureSlideMedia(record.id, Object.freeze({
      relationships: record.relationships, references: Object.freeze(references),
    }));
  }
  const timing = firstChildInNamespace(slideRoot, 'timing', profile.presentationml);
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
  const notes = parseNotes(entries, readMarkup, packageModel, record, profile, addResource, theme, notesMastersByPart);
  const comments = parseLegacyComments(entries, readMarkup, record, profile, commentAuthors);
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
    ...(theme ? { theme, tableStyleThemeKey:pptxTableStyleThemeKey(theme) } : {}),
    themeSource,
    notes,
    comments,
    modernComments,
    ...(chartExtensions.length ? { chartExtensions } : {}),
    ...(models3d.length ? { models3d } : {}),
    ...(attachedMetadata ? { attachedMetadata } : {}),
    transition: parseTransition(firstChild(slideRoot, 'transition'), record.relationships, addResource),
    ...(timing ? {
      timing: freezePptxTiming(sourcePptxTimingMarkup(timing)),
      timingPrefix: slideRoot.name.prefix,
      timingAttributes: Object.freeze(slideRoot.attributes.filter(({ name }) =>
        name.namespaceUri === OOXML_NAMESPACE.xmlns || name.namespaceUri === OOXML_NAMESPACE.markupCompatibility).map(attribute => {
        Object.freeze(attribute.name);
        return Object.freeze(attribute);
      })),
    } : {}),
    animations: projectPptxAnimations(timing),
    timingNodeIds: pptxTimingNodeIds(timing),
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

export function resolvePptxSlidePlaceholders(elements, layoutElements, masterElements, source) {
  return resolveSlidePlaceholders(elements, layoutElements, masterElements, source);
}

export function pptxSlideTextInheritance(placeholder, layout, master, inheritance) {
  if (!placeholder || placeholder.index === 0xffffffff || !inheritance) return { styles: Object.freeze([]) };
  const sources = findPlaceholderSources(placeholder, layout?.elements ?? [], master?.elements ?? []);
  const layoutStyles = inheritance.parts[layout?.partPath];
  const masterStyles = inheritance.parts[master?.partPath];
  const type = masterPlaceholderType(sources.type);
  const role = type === 'title' ? 'titleStyle' : type === 'body' || type === 'subTitle' ? 'bodyStyle' : 'otherStyle';
  return {
    styles: Object.freeze([layoutStyles?.placeholders[sources.layout?.id], masterStyles?.placeholders[sources.master?.id],
      firstChild(masterStyles?.defaults, role), inheritance.defaults].filter(Boolean)),
    properties: Object.freeze({
      ...sources.master?.textBody?.properties,
      ...sources.layout?.textBody?.properties,
    }),
  };
}

export function inheritedPptxSlideElements(layout, master, showMasterShapes) {
  return inheritedSlideElements(layout, master, showMasterShapes);
}

export function pptxPartReference(part) {
  return partReference(part);
}

function parseInheritedPart({ readMarkup, addResource, entries, packageModel, record, rootName, theme: baseTheme, masterColorMap, textStylesByPart,
  master, defaultTextStyle }) {
  const document = readMarkup(record.partPath);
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

function slideThemeSource(relationships, slideRoot, readMarkup, fallbackPart) {
  const override = firstChild(slideRoot, 'clrMapOvr');
  const mapping = firstChild(slideRoot, 'clrMap') ?? firstChild(override, 'overrideClrMapping');
  const themeOverride = relationships.find(({ type, targetMode }) =>
    type.endsWith('/themeOverride') && targetMode === 'Internal');
  const background = firstChild(firstChild(slideRoot, 'cSld'), 'bg');
  const ownThemeRoot = themeOverride && root(readMarkup(themeOverride.resolvedTarget));
  return Object.freeze({
    ...(mapping ? { mapping: freezePptxTextMarkup(sourcePptxTextMarkup(mapping)) } : {}),
    useMasterMapping: Boolean(firstChild(override, 'masterClrMapping')),
    ...(fallbackPart ? { fallbackPart } : {}),
    ...(background ? { background: freezePptxTextMarkup(background) } : {}),
    ...(ownThemeRoot ? {
      override: freezePptxTextMarkup(sourcePptxTextMarkup(ownThemeRoot)), overridePart: themeOverride.resolvedTarget,
    } : {}),
  });
}

export function projectPptxSlideTheme(source = {}, layout, master, fallback) {
  const theme = layout?.theme ?? master?.theme ?? fallback;
  const masterColorMap = master?.theme?.colorMap ?? PPTX_STANDARD_COLOR_MAP;
  const colorMap = source.mapping ? parsePptxColorMap(source.mapping, masterColorMap)
    : source.useMasterMapping ? masterColorMap : theme?.colorMap ?? masterColorMap;
  const variant = source.override ? projectPptxThemeMarkup(source.override, source.overridePart, theme) : theme;
  return pptxThemeWithColorMap(variant, colorMap);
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

function parseNotes(entries, readMarkup, packageModel, slideRecord, profile, addResource, slideTheme, notesMastersByPart) {
  const relation = slideRecord.relationships.find(({ type }) => type === `${profile.documentRelationships}/notesSlide`);
  if (!relation || relation.targetMode !== 'Internal' || !entries.has(relation.resolvedTarget)) {
    return Object.freeze({ partPath: undefined, text: '', elements: Object.freeze([]), inheritedElements: Object.freeze([]) });
  }
  const document = readMarkup(relation.resolvedTarget);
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

function parseLegacyComments(entries, readMarkup, slideRecord, profile, commentAuthors) {
  const relationships = slideRecord.relationships.filter(({ type }) =>
    type === `${profile.documentRelationships}/comments`);
  return Object.freeze(relationships.flatMap((relation) => {
    if (relation.targetMode !== 'Internal' || !entries.has(relation.resolvedTarget)) return [];
    const document = readMarkup(relation.resolvedTarget);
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

function parseLegacyCommentAuthors(entries, readMarkup, part) {
  if (!part?.partPath || !entries.has(part.partPath)) return new Map();
  const document = readMarkup(part.partPath);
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

function parseCustomShows(rootElement, slides, profile) {
  const namespace = profile.presentationml;
  const list = firstChildInNamespace(rootElement, 'custShowLst', namespace);
  const slideByRelationship = new Map(slides.map(slide => [slide.relationshipId, slide.id]));
  return Object.freeze(elementChildrenInNamespace(list, 'custShow', namespace).map((show) => {
    const roster = firstChildInNamespace(show, 'sldLst', namespace);
    const relationshipIds = elementChildrenInNamespace(roster, 'sld', namespace)
      .map(item => getOoxmlAttribute(item, profile.relationshipAttributes, 'id')).filter(Boolean);
    return Object.freeze({
      id: getOoxmlAttribute(show, '', 'id') ?? '',
      name: getOoxmlAttribute(show, '', 'name') ?? '',
      relationshipIds: Object.freeze(relationshipIds),
      slideIds: Object.freeze(relationshipIds.flatMap((relationshipId) => {
        const id = slideByRelationship.get(relationshipId);
        return id ? [id] : [];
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
  const defaults = DEFAULT_PPTX_PRINT_PROPERTIES;
  return Object.freeze({
    printWhat: attribute(element, 'prnWhat') ?? defaults.printWhat,
    colorMode: attribute(element, 'clrMode') ?? defaults.colorMode,
    frameSlides: boolean(attribute(element, 'frameSlides'), defaults.frameSlides),
    printHiddenSlides: boolean(attribute(element, 'hiddenSlides'), defaults.printHiddenSlides),
    scaleToFitPaper: boolean(attribute(element, 'scaleToFitPaper'), defaults.scaleToFitPaper),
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
