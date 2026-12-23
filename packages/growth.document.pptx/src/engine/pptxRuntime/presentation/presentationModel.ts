import { compactPptxFields as compact } from '../ast/dictionary.js';
import { PptxParseError } from '../parser/diagnostics.js';
import type { PresentationDrawing, PresentationNamespaces, PresentationTheme } from '../presentationTypes.js';
import type { OoxmlArchiveEntries, OoxmlPackageModel, OoxmlXmlDocument, OoxmlXmlElement } from '@mokrew/document/opc/ooxml/index';
import { pptxThumbnails } from './thumbnails.js';
import { readRecentColors } from '../parser/documentDefaults.js';
import { readPptxCustomXml } from '../parser/customXml.js';
import { readPptxExtendedProperties } from '../parser/extendedProperties.js';
import { pptxPackageProperties } from '../parser/customPropertyValue.js';
import { readPptxLegacyThread } from './commentThread.js';
import { readPptxSlideCreationId } from './slideCreationId.js';
import { resolveSlideGeometry as resolveDrawingShapeGeometry } from '../presentation/slideGeometry.js';
import { masterPlaceholderType, matchPptxSlot } from '../ast/placeholder.js';
import { capturePptxTiming } from '../ast/timingModel.js';
import { OOXML_NAMESPACE } from '@mokrew/document/opc/ooxml/namespaces';
import { getOoxmlAttribute } from '@mokrew/document/opc/ooxml/xmlAst';
import { pptxNotesBody } from './notesBody.js';
import { readPptxMarkupPart, sourcePptxPictureMarkup, sourcePptxSlideMarkup, sourcePptxTextMarkup, sourcePptxTimingMarkup } from '../parser/markup.js';
import { parsePptxSlideTransition } from '../parser/transition.js';
import { readShowExtensions, readSlideShowRecording } from './showExtensions.js';
import { parsePptxMediaPlayback } from '../parser/media.js';
import { createPptxMathFallbackIndex } from '../parser/mathMarkup.js';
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
import { designSlideTags } from '../ast/designMetadata.js';
import { readPptxSlideChartExtensions } from './chartSourceProperties.js';
import { readPptxSlideModels } from '../parser/model3d.js';
import {
  locateMissingCommentReferences,
  parsePptxModernCommentAuthors,
  parsePptxModernCommentsForSlide,
} from './modernComments.js';
import { parsePptxChangesInfo, parsePptxRevisionInfo } from './collaborationMetadata.js';
import { readPptxEmbeddedFont } from './embeddedFonts.js';
import { readLegacyPptx } from './legacyVml.js';
import { readPptxAttachedMetadata, readPptxHtmlPublication, readPptxLegacyWebProperties } from './legacyMetadata.js';
import { DEFAULT_PPTX_PRINT_PROPERTIES, PPTX_HANDOUT_EXTENSION, pptxHandoutPrintLayout } from '../ast/printProperties.js';

const DEFAULT_SLIDE_SIZE = Object.freeze({ width: 9_144_000, height: 5_143_500 });
const DEFAULT_NOTES_SIZE = Object.freeze({ width: 6_858_000, height: 9_144_000 });
const SECTION_EXTENSION_URI = '{521415D9-36F7-43E2-AB2F-B90AF26B5E84}';
const LEGACY_COMMENT_PRESENCE_EXTENSION_URI = '{19B8F6BF-5375-455C-9EA6-DF929625EA0E}';

export function* parsePptxPresentationModelSteps(entries: OoxmlArchiveEntries, addResource: (partPath: string, mime?: string) => string = () => '', inspection = inspectPptxPackage(entries),
  readMarkup = (partPath: string | undefined) => readPptxMarkupPart(entries, partPath!), captureSlideText: (slideId: string, text: Record<string, any>) => void, captureSlideMedia: any, captureTextInheritance: (...args: any[]) => any,
  selectedSlideIds: ReadonlySet<string> | undefined, incomingMarkup: ReadonlyMap<string, unknown> | undefined, captureExtensions?: any) {
  const { packageModel, parts, profile } = inspection;
  const presentationRoot = root(readMarkup(parts.presentation));
  const defaultTextStyle = firstChild(presentationRoot, 'defaultTextStyle');
  const textStylesByPart = new Map();
  const settingsRoot = parts.presentationProperties && root(readMarkup(parts.presentationProperties.partPath));
  const trackingList = firstChildInNamespace(settingsRoot,'extLst',profile.presentationml);
  const trackingOptions = elementChildrenInNamespace(trackingList,'ext',profile.presentationml)
    .filter(el=>attribute(el,'uri')?.toUpperCase()==='{FD5EFAAD-0ECE-453E-9831-46B23BE46B34}')
    .flatMap(el=>elementChildrenInNamespace(el,'chartTrackingRefBased','http://schemas.microsoft.com/office/powerpoint/2012/main'));
  const tracking = trackingOptions.length===1 && attribute(trackingOptions[0],'val');
  const slideSizeNode = firstChild(presentationRoot, 'sldSz');
  const notesSizeNode = firstChild(presentationRoot, 'notesSz');
  const themes = new Map(parts.themes.map(({ partPath }: Record<string, any>) => [partPath, parsePptxTheme(entries, partPath, undefined, captureExtensions)]));
  const commentAuthors = parseLegacyCommentAuthors(entries, readMarkup, parts.commentAuthors);
  const modernCommentAuthors = parsePptxModernCommentAuthors(entries, packageModel, parts.presentation);
  const revisionInfo = parsePptxRevisionInfo(entries, packageModel, parts.presentation);
  const changesInfo = parsePptxChangesInfo(entries, packageModel, parts.presentation);
  const attachedMetadata = readPptxAttachedMetadata(entries as Parameters<typeof readPptxAttachedMetadata>[0], packageModel, profile, parts.presentation, presentationRoot);
  const htmlPublication = parts.presentationProperties
    ? readPptxHtmlPublication(packageModel, profile, parts.presentationProperties.partPath, settingsRoot) : undefined;
  const legacyWebProperties = profile.conformance === 'transitional' ? readPptxLegacyWebProperties(profile, settingsRoot) : undefined;
  const notesMasters = parts.notesMasters.map((record: Record<string, any>) => parseInheritedPart({
    readMarkup,
    addResource,
    entries,
    packageModel,
    profile,
    record,
    rootName: 'notesMaster',
    theme: record.theme ? themes.get(record.theme.partPath) : undefined,
  }));
  const notesMastersByPart = new Map(notesMasters.map((master: Record<string, any>) => [master.partPath, master]));
  const printPropertiesNode = firstChild(settingsRoot, 'prnPr');
  const printProperties = printPropertiesNode ? parsePrintProperties(printPropertiesNode) : undefined;
  const handoutMasters = parts.handoutMasters.map((record: Record<string, any>) => Object.freeze({
    ...parseInheritedPart({
      readMarkup,
      addResource, entries, packageModel, profile, record, rootName: 'handoutMaster',
      theme: record.theme ? themes.get(record.theme.partPath) : undefined,
    }),
    printLayout: pptxHandoutPrintLayout(printProperties, parts.presentationProperties?.partPath),
  }));
  const masters = parts.slideMasters.map((record: Record<string, any>) => {
    const themeRecord = relatedRecord(packageModel, record.partPath, 'theme', parts.themes);
    return parseInheritedPart({
      readMarkup,
      addResource,
      entries,
      packageModel,
      profile,
      record,
      rootName: 'sldMaster', trackChanges: !!changesInfo,
      theme: themeRecord ? themes.get(themeRecord.partPath) : undefined,
      textStylesByPart,
      defaultTextStyle,
    });
  });
  const mastersByPart = new Map(masters.map((master: Record<string, any>) => [master.partPath, master]));
  const layouts = parts.slideLayouts.map((record: Record<string, any>) => {
    const masterRecord = relatedRecord(packageModel, record.partPath, 'slideMaster', parts.slideMasters);
    const master: Record<string, any> | undefined = (masterRecord ? mastersByPart.get(masterRecord.partPath) : undefined) as Record<string, any> | undefined;
    const parsed = parseInheritedPart({
      readMarkup,
      addResource,
      entries,
      packageModel,
      profile,
      record,
      rootName: 'sldLayout', trackChanges: !!changesInfo,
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
    const freeze = (node: OoxmlXmlElement | undefined) => node && freezePptxTextMarkup(sourcePptxTextMarkup(node as Parameters<typeof sourcePptxTextMarkup>[0]));
    captureTextInheritance(Object.freeze({
      defaults: freeze(defaultTextStyle),
      parts: Object.freeze(Object.fromEntries([...textStylesByPart].map(([part, { defaults, placeholders }]) => [part,
        Object.freeze({ defaults: freeze(defaults), placeholders: Object.freeze(Object.fromEntries(
          [...placeholders].map(([id, node]) => [id, freeze(node)]),
        )) })]))),
    }));
  }
  const layoutsByPart = new Map(layouts.map((layout: Record<string, any>) => [layout.partPath, layout]));
  const slideSize = Object.freeze({
    width: positiveNumber(attribute(slideSizeNode, 'cx'), DEFAULT_SLIDE_SIZE.width),
    height: positiveNumber(attribute(slideSizeNode, 'cy'), DEFAULT_SLIDE_SIZE.height),
  });
  const declarations=firstChildInNamespace(presentationRoot,'sldIdLst',profile.presentationml);
  const designTags=new Map(elementChildrenInNamespace(declarations,'sldId',profile.presentationml)
    .map(item=>[attribute(item,'id'),designSlideTags(item)]));
  // Workbook ASTs are deeply immutable. Scope reuse to one parse and the
  // original part path so that a later revision never inherits a stale book.
  const drawingParts = { chartWorkbooks: new Map(), diagrams: new Map() };
  const slides = [];
  for (const [index, record] of parts.slides.entries()) {
    if (selectedSlideIds && !selectedSlideIds.has(record.id)) continue;
    yield;
    const slideOptions = {
      readMarkup,
      slideSize,
      addResource,
      commentAuthors,
      modernCommentAuthors,
      drawingParts,
      incomingMarkup,
      entries,
      index,
      packageModel,
      profile,
      record:designTags.has(record.id) ? {...record,designTags:designTags.get(record.id)} : record,
      themes,
      notesMastersByPart,
      layoutsByPart,
      mastersByPart,
      textStylesByPart,
      defaultTextStyle,
      captureSlideText,
      captureSlideMedia,
    };
    try {
      slides.push(parseSlide(slideOptions));
    } catch (cause) {
      if (!(cause instanceof PptxParseError) || !cause.diagnostic.missingCommentReferences) throw cause;
      throw yield* locateMissingCommentReferences(cause, parts.slides, index, selectedSlideIds,
        (path: string) => sourcePptxSlideMarkup(root(readMarkup(path))));
    }
  }
  const tableThemes = new Map(themes);
  for (const drawing of [...masters, ...layouts, ...slides]) if (drawing.theme) {
    tableThemes.set(pptxTableStyleThemeKey(drawing.theme), drawing.theme);
  }
  const tableStyles = parsePptxTableStyleCatalog(entries, parts.tableStyles, tableThemes, packageModel, addResource);
  const declared = attribute(presentationRoot,'conformance');
  return Object.freeze({
    conformance: profile.conformance,
    ...(declared!==undefined ? {declaredConformance:declared==='strict' || declared==='transitional' ? declared : 'unknown'} : {}),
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
    showProperties: parseShowProperties(firstChild(settingsRoot, 'showPr') ?? firstChild(presentationRoot, 'showPr'),
      masters[0]?.theme ?? themes.values().next().value),
    ...(printProperties ? { printProperties } : {}),
    recentColors: readRecentColors(settingsRoot,profile),
    ...(['1','0','true','false'].includes(tracking as string) ? {chartTrackingRefBased:boolean(tracking as string,false)} : {}),
    viewProperties: parsePptxViewProperties(entries, parts.viewProperties, profile, presentationRoot,
      masters[0]?.theme ?? themes.values().next().value, settingsRoot, captureExtensions),
    ...(revisionInfo ? { revisionInfo } : {}),
    ...(changesInfo ? { changesInfo } : {}),
    ...(attachedMetadata ? { attachedMetadata } : {}),
    ...(htmlPublication ? { htmlPublication } : {}),
    ...(legacyWebProperties ? { legacyWebProperties } : {}),
    commentAuthors: Object.freeze([...commentAuthors.values()]),
    modernCommentAuthors: Object.freeze([...modernCommentAuthors.values()]),
    embeddedFonts: parseEmbeddedFonts(presentationRoot, packageModel, parts.presentation, entries, addResource),
    defaultTextStyle: parsePptxTextBody(defaultTextStyle, themes.values().next().value as Record<string, unknown>),
    properties: Object.freeze({
      firstSlideNumber: integer(attribute(presentationRoot, 'firstSlideNum'), 1),
      ...imageSettings(settingsRoot),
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
      properties: {
        ...pptxPackageProperties(packageModel.properties as Parameters<typeof pptxPackageProperties>[0], () => root(readMarkup(packageModel.propertyParts.custom))),
        ...(packageModel.propertyParts.extended ? readPptxExtendedProperties(
          root(readMarkup(packageModel.propertyParts.extended)), profile.conformance) : {}),
      },
      propertyParts: packageModel.propertyParts,
      specialParts: Object.freeze({ ...packageModel.specialParts, thumbnails: Object.freeze([...new Set(
        pptxThumbnails(entries,packageModel).flatMap(ref => ref.partPath && entries.has(ref.partPath) ? [ref.partPath] : []),
      )]) }),
      customXml: readPptxCustomXml(entries,packageModel,profile),
    }),
  });
}

function parseSlide({ readMarkup, incomingMarkup, drawingParts, slideSize, addResource, commentAuthors, modernCommentAuthors, entries, index, packageModel, profile, record, themes,
  notesMastersByPart, layoutsByPart, mastersByPart, textStylesByPart, defaultTextStyle, captureSlideText, captureSlideMedia }: Record<string, any>) {
  const document = readMarkup(record.partPath);
  const slideRoot = root(document);
  const commonSlide = firstChild(slideRoot, 'cSld');
  const creationId = readPptxSlideCreationId(commonSlide);
  const shapeTree = firstChild(commonSlide, 'spTree');
  const layout = record.layout ? layoutsByPart.get(record.layout.partPath) : undefined;
  const master = record.master ? mastersByPart.get(record.master.partPath) : undefined;
  const themeSource = slideThemeSource(record.relationships, slideRoot, readMarkup, record.theme?.partPath);
  const theme = projectPptxSlideTheme(themeSource, layout, master, record.theme && themes.get(record.theme.partPath));
  const textBoxes = captureSlideText ? Object.create(null) : undefined;
  const mathFallbacks = textBoxes ? createPptxMathFallbackIndex(sourcePptxSlideMarkup(slideRoot as Parameters<typeof sourcePptxSlideMarkup>[0]) as ReturnType<typeof sourcePptxSlideMarkup> & Parameters<typeof createPptxMathFallbackIndex>[0], profile) : undefined;
  const rawElements = parsePptxShapeTree({
    ...drawingParts,
    entries,
    shapeTree,
    relationships: record.relationships,
    packageModel,
    addResource,
    theme,
    pictureMarkupSource: sourcePptxPictureMarkup,
    inheritedTextStyles: (placeholder: Record<string, any>) => inheritedPlaceholderTextStyles(placeholder, layout, master, textStylesByPart, defaultTextStyle),
    ...(textBoxes ? { captureTextBody(id: string, body: any, placeholder: Record<string, any>, inheritedListStyles: any) {
      if (!id) return;
      const sources = placeholder && placeholder.index !== 0xffffffff
        ? findPlaceholderSources(placeholder, layout?.elements ?? [], master?.elements ?? []) : undefined;
      const syntax = body && sourcePptxTextMarkup(body);
      const mathFallback = syntax && mathFallbacks?.get(syntax);
      textBoxes[id] = Object.freeze({
        syntax: syntax && freezePptxTextMarkup(syntax),
        ...(mathFallback ? { mathFallback: freezePptxTextMarkup(mathFallback) } : {}),
        inheritedListStyles: Object.freeze((inheritedListStyles ?? []).map((style: any) => style && freezePptxTextMarkup(style))),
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
  if (captureSlideMedia && record.relationships.some((relationship: Record<string, any>) => /\/(?:video|audio|media)$/u.test(relationship.type))) {
    const source = sourcePptxSlideMarkup(slideRoot as Parameters<typeof sourcePptxSlideMarkup>[0]);
    const ids = new Set(record.relationships.filter((relationship: Record<string, any>) => /\/(?:video|audio|media)$/u.test(relationship.type))
      .map((relationship: Record<string, any>) => relationship.id));
    const references = Object.create(null);
    for (const node of [source, ...allDescendants(source as OoxmlXmlElement)]) {
      for (const { name, value } of node.attributes as OoxmlXmlElement['attributes']) {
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
    parsePptxMediaPlayback(timing),
  );
  const inheritedElements = inheritedSlideElements(layout, master, boolean(attribute(slideRoot, 'showMasterSp'), true));
  const legacy = profile.conformance === 'transitional' ? readLegacyPptx({ entries, relationships: record.relationships, packageModel, addResource },
    commonSlide, slideSize, (picture: any) => parsePptxShapeTree({ entries, shapeTree: { children: [picture] },
      relationships: record.relationships, packageModel, addResource, theme })[0]) : undefined;
  const notes = parseNotes(entries, readMarkup, packageModel, record, profile, addResource, theme, notesMastersByPart);
  const comments = parseLegacyComments(entries, readMarkup, record, profile, commentAuthors);
  const chartExtensions = readPptxSlideChartExtensions(entries, record.relationships, sourcePptxSlideMarkup(slideRoot as Parameters<typeof sourcePptxSlideMarkup>[0]) as Parameters<typeof readPptxSlideChartExtensions>[2], packageModel);
  const models3d = readPptxSlideModels(sourcePptxSlideMarkup(slideRoot as Parameters<typeof sourcePptxSlideMarkup>[0]), profile.presentationml, { entries,
    relationshipMap: new Map(record.relationships.map((relation: Record<string, any>) => [relation.id, relation])),
    contentTypes: packageModel.contentTypes, relationshipNamespace: profile.relationshipAttributes, addResource });
  const modernComments = parsePptxModernCommentsForSlide(entries, packageModel, record, modernCommentAuthors, elements,
    incomingMarkup, incomingMarkup?.has(record.partPath) ? undefined : sourcePptxSlideMarkup(slideRoot as Parameters<typeof sourcePptxSlideMarkup>[0]));
  const attachedMetadata = readPptxAttachedMetadata(entries, packageModel, profile, record.partPath, slideRoot, commonSlide);
  const directBackground = parsePptxBackground(commonSlide, theme, {
    entries, packageModel, addResource, relationshipMap: new Map(record.relationships.map((relation: Record<string, any>) => [relation.id, relation])),
  });
  const defaultBackground = Object.freeze({ kind: 'properties', fill: Object.freeze({ kind: 'solid', color: '#FFFFFF' }) });
  const inheritedBackground = layout?.background ?? master?.background ?? defaultBackground;
  const inheritedBackgroundOrigin = layout?.background ? 'layout' : master?.background ? 'master' : 'default';
  return Object.freeze({
    id: record.id,
    ...(record.designTags ? {designTags:record.designTags} : {}),
    relationshipId: record.relationshipId,
    partPath: record.partPath,
    ...(creationId !== undefined ? { creationId } : {}),
    name: attribute(commonSlide, 'name') ?? `Slide ${index + 1}`,
    ...(attribute(commonSlide, 'name') == null ? { inferredName: true } : {}),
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
    ...readSlideShowRecording(slideRoot),
    ...parsePptxSlideTransition(slideRoot as Parameters<typeof parsePptxSlideTransition>[0], record.partPath, record.relationships, addResource),
    ...(timing ? {
      timingPrefix: slideRoot.name.prefix,
      timingAttributes: Object.freeze(slideRoot.attributes.filter(({ name }) =>
        name.namespaceUri === OOXML_NAMESPACE.xmlns || name.namespaceUri === OOXML_NAMESPACE.markupCompatibility).map(attribute => {
        Object.freeze(attribute.name);
        return Object.freeze(attribute);
      })),
    } : {}),
    ...capturePptxTiming((timing && sourcePptxTimingMarkup(timing as Parameters<typeof sourcePptxTimingMarkup>[0])) as Parameters<typeof capturePptxTiming>[0], timing, elements),
    customerData: parseRelationshipReferences(firstChild(commonSlide, 'custDataLst')!),
    tags: parseRelationshipReferences(firstChild(commonSlide, 'tags')!),
  });
}

function attachMediaPlayback(elements: readonly PresentationDrawing[], playbackByShapeId: ReadonlyMap<string, unknown>): readonly PresentationDrawing[] {
  return Object.freeze(elements.map((element) => {
    if (element.children?.length) return Object.freeze({ ...element, children: attachMediaPlayback(element.children, playbackByShapeId) });
    const playback = playbackByShapeId.get(element.id);
    return playback ? Object.freeze({ ...element, playback }) : element;
  }));
}

function findPlaceholderSources(placeholder: Record<string, any>, layoutElements: readonly PresentationDrawing[], masterElements: readonly PresentationDrawing[]) {
  const describe = (shape: PresentationDrawing) => shape.placeholder;
  const layoutMatch = matchPptxSlot(placeholder as Parameters<typeof matchPptxSlot>[0], layoutElements, describe, 'layout');
  const layout = layoutMatch.shape;
  const type = layout?.placeholder!.type ?? placeholder.type;
  const masterMatch = matchPptxSlot(layout?.placeholder ?? placeholder as Parameters<typeof matchPptxSlot>[0], masterElements, describe, 'master');
  const ambiguous = [layoutMatch, masterMatch].flatMap((match, i) => match.ambiguous.length
    ? [Object.freeze({ layer: i ? 'master' : 'layout', shapeIds: Object.freeze(match.ambiguous.map(shape => shape.id)) })] : []);
  return { layout, master: masterMatch.shape, type, ambiguous: ambiguous.length ? Object.freeze(ambiguous) : undefined };
}

function inheritedPlaceholderTextStyles(placeholder: Record<string, any>, layout: Record<string, any> | undefined, master: Record<string, any>, stylesByPart: Map<string, any>, defaultTextStyle: any, ownStyles?: OoxmlXmlElement) {
  if (!placeholder || placeholder.index === 0xffffffff) return [];
  const sources = findPlaceholderSources(placeholder, layout?.elements ?? [], master?.elements ?? []);
  const layoutStyles = stylesByPart.get(layout?.partPath);
  const masterStyles = stylesByPart.get(master?.partPath);
  const type = masterPlaceholderType(sources.type);
  const role = type === 'title' ? 'titleStyle' : type === 'body' || type === 'subTitle' ? 'bodyStyle' : 'otherStyle';
  // Retain empty slots. The paragraph cascade uses the same layer positions on open and after edits.
  return [layoutStyles?.placeholders.get(sources.layout?.id), masterStyles?.placeholders.get(sources.master?.id),
    firstChild(ownStyles ?? masterStyles?.defaults, role), defaultTextStyle];
}

function resolveSlidePlaceholders(elements: readonly PresentationDrawing[], layoutElements: readonly PresentationDrawing[], masterElements: readonly PresentationDrawing[], source: Record<string, string | undefined> = {}) {
  return Object.freeze(elements.map((element) => {
    if (!element.placeholder || element.placeholder.index === 0xffffffff) return element;
    const { layout, master, ambiguous } = findPlaceholderSources(element.placeholder, layoutElements, masterElements);
    const inherited = layout ? mergePlaceholder(master, layout) : master;
    if (!inherited && !ambiguous) return element;
    const identify = (item: Record<string, any>, partPath?: string) => item && partPath ? Object.freeze({
      partPath, shapeId: item.id, type: item.placeholder.type, index: item.placeholder.index ?? 0,
      ...(item.placeholder.extendedType ? { extendedType: item.placeholder.extendedType } : {}),
    }) : undefined;
    return Object.freeze({
      ...mergePlaceholder(inherited, element),
      placeholderSources: Object.freeze(compact({
        ambiguous, direct: identify(element, source.directPartPath),
        layout: identify(layout!, source.layoutPartPath),
        master: identify(master!, source.masterPartPath),
        autofit: element.textBody?.properties?.overflow ? 'direct' : layout?.textBody?.properties?.overflow ? 'layout'
          : master?.textBody?.properties?.overflow ? 'master' : undefined,
        transform: element.transformExplicit ? 'direct' : layout?.transformExplicit ? 'layout' : master?.transformExplicit ? 'master' : undefined,
      })),
    });
  }));
}

function inheritedSlideElements(layout: Record<string, any> | undefined, master: Record<string, any>, showMasterShapes: boolean) {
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

function mergePlaceholder(base: PresentationDrawing | undefined, direct: PresentationDrawing): PresentationDrawing {
  if (!base) return direct;
  if (!direct) return base;
  const bounds = direct.transformExplicit ? direct.bounds : base.bounds;
  // A placeholder may have no local xfrm. The paths, text rectangle and
  // connection sites must all be evaluated in the inherited size together.
  const source = direct.geometryExplicit === false ? base.geometry ?? direct.geometry : direct.geometry ?? base.geometry;
  const geometry = source && bounds && (source !== direct.geometry || !direct.transformExplicit)
    ? resolveDrawingShapeGeometry(source, bounds.width, bounds.height) : source;
  // The layout can supply formatting, never the slide drawing's own identity.
  const { modificationId, drawingCreationId, ...inherited } = base;
  const bodyProperties = { ...base.textBody?.properties };
  // The three AutoFit elements form one choice. A local choice replaces
  // both attributes of the inherited choice, including omitted defaults.
  if (direct.textBody?.properties?.overflow) {
    delete bodyProperties.fontScale;
    delete bodyProperties.lineSpaceReduction;
  }
  return {
    ...inherited,
    ...direct,
    bounds,
    rotation: direct.transformExplicit ? direct.rotation : base.rotation,
    flipHorizontal: direct.transformExplicit ? direct.flipHorizontal : base.flipHorizontal,
    flipVertical: direct.transformExplicit ? direct.flipVertical : base.flipVertical,
    transformExplicit: direct.transformExplicit || base.transformExplicit,
    geometry,
    fill: direct.fill ?? base.fill,
    line: direct.line ?? base.line,
    effects: direct.effects?.length ? direct.effects : base.effects,
    text: direct.text,
    textBody: direct.textBody ? Object.freeze({
      ...base.textBody,
      ...direct.textBody,
      properties: Object.freeze({ ...bodyProperties, ...(direct.textBody.properties ?? {}) }),
      paragraphs: direct.textBody.paragraphs,
      text: direct.textBody.text,
    }) : undefined,
  };
}

export function resolvePptxSlidePlaceholders(elements: readonly PresentationDrawing[], layoutElements: readonly PresentationDrawing[], masterElements: readonly PresentationDrawing[], source?: Record<string, string>) {
  return resolveSlidePlaceholders(elements, layoutElements, masterElements, source);
}

export function projectPptxNotesDrawing(directElements: any, master: Record<string, any>, partPath: string | undefined, showMasterShapes: boolean) {
  return {
    elements: resolveSlidePlaceholders(directElements, [], master?.elements ?? [], {
      directPartPath: partPath, masterPartPath: master?.partPath,
    }),
    inheritedElements: inheritedSlideElements(undefined, master, showMasterShapes),
  };
}

export function pptxSlideTextInheritance(placeholder: Record<string, any>, layout: Record<string, any>, master: Record<string, any>, inheritance: Record<string, any>) {
  if (!placeholder || placeholder.index === 0xffffffff || !inheritance) return { styles: Object.freeze([]) };
  const sources = findPlaceholderSources(placeholder, layout?.elements ?? [], master?.elements ?? []);
  const layoutStyles = inheritance.parts[layout?.partPath];
  const masterStyles = inheritance.parts[master?.partPath];
  const type = masterPlaceholderType(sources.type);
  const role = type === 'title' ? 'titleStyle' : type === 'body' || type === 'subTitle' ? 'bodyStyle' : 'otherStyle';
  return {
    styles: Object.freeze([layoutStyles?.placeholders[sources.layout?.id!], masterStyles?.placeholders[sources.master?.id!],
      firstChild(masterStyles?.defaults, role), inheritance.defaults]),
    properties: Object.freeze({
      ...sources.master?.textBody?.properties,
      ...sources.layout?.textBody?.properties,
    }),
  };
}

export function inheritedPptxSlideElements(layout: Record<string, any>, master: Record<string, any>, showMasterShapes: boolean) {
  return inheritedSlideElements(layout, master, showMasterShapes);
}

export function pptxPartReference(part: any) {
  return partReference(part);
}

function parseInheritedPart({ readMarkup, addResource, entries, packageModel, record, rootName, theme: baseTheme, masterColorMap, textStylesByPart,
  master, defaultTextStyle, trackChanges }: Record<string, any>) {
  const document = readMarkup(record.partPath);
  const partRoot = root(document);
  const commonSlide = firstChild(partRoot, 'cSld');
  const relationships = pptxRelationshipsFor(packageModel, record.partPath);
  const theme = effectivePartTheme(entries, relationships, partRoot, baseTheme, masterColorMap);
  const headerFooterNode = firstChild(partRoot, 'hf');
  const defaults = firstChild(partRoot, 'txStyles');
  const placeholders = textStylesByPart ? new Map() : undefined;
  if (placeholders) textStylesByPart.set(record.partPath, { defaults, placeholders });
  const creationId = trackChanges ? readPptxSlideCreationId(commonSlide) : undefined;
  return Object.freeze({
    ...record,
    ...(creationId !== undefined ? { creationId } : {}),
    ...(theme ? { theme } : {}),
    themeSource: slideThemeSource(relationships, partRoot, readMarkup, baseTheme?.partPath),
    name: attribute(commonSlide, 'name') ?? ({
      sldLayout: 'Layout', notesMaster: 'Notes Master', handoutMaster: 'Handout Master',
    }[rootName as 'sldLayout' | 'notesMaster' | 'handoutMaster'] ?? 'Master'),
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
      inheritedTextStyles: textStylesByPart ? (placeholder: any) =>
        inheritedPlaceholderTextStyles(placeholder, undefined, master, textStylesByPart, defaultTextStyle, defaults) : undefined,
    }),
  });
}

function slideThemeSource(relationships: readonly any[], slideRoot: OoxmlXmlElement | undefined, readMarkup: (...args: any[]) => any, fallbackPart: any) {
  const override = firstChild(slideRoot, 'clrMapOvr');
  const mapping = firstChild(slideRoot, 'clrMap') ?? firstChild(override, 'overrideClrMapping');
  const themeOverride = relationships.find(({ type, targetMode }) =>
    type.endsWith('/themeOverride') && targetMode === 'Internal');
  const background = firstChild(firstChild(slideRoot, 'cSld'), 'bg');
  const ownThemeRoot = themeOverride && root(readMarkup(themeOverride.resolvedTarget));
  return Object.freeze({
    ...(mapping ? { mapping: freezePptxTextMarkup(sourcePptxTextMarkup(mapping as Parameters<typeof sourcePptxTextMarkup>[0])) } : {}),
    useMasterMapping: Boolean(firstChild(override, 'masterClrMapping')),
    ...(fallbackPart ? { fallbackPart } : {}),
    ...(background ? { background: freezePptxTextMarkup(background) } : {}),
    ...(ownThemeRoot ? {
      override: freezePptxTextMarkup(sourcePptxTextMarkup(ownThemeRoot)), overridePart: themeOverride.resolvedTarget,
    } : {}),
  });
}

export function projectPptxSlideTheme(source: Record<string, any> = {}, layout: Record<string, any> | undefined, master: Record<string, any> | undefined, fallback: Record<string, any> | undefined) {
  const theme = layout?.theme ?? master?.theme ?? fallback;
  const masterColorMap = master?.theme?.colorMap ?? PPTX_STANDARD_COLOR_MAP;
  const colorMap = source.mapping ? parsePptxColorMap(source.mapping, masterColorMap)
    : source.useMasterMapping ? masterColorMap : theme?.colorMap ?? masterColorMap;
  const variant = source.override ? projectPptxThemeMarkup(source.override, source.overridePart, theme) : theme;
  return pptxThemeWithColorMap(variant, colorMap);
}

function effectivePartTheme(entries: OoxmlArchiveEntries, relationships: readonly any[], root: OoxmlXmlElement | undefined, theme: PresentationTheme, masterColorMap = PPTX_STANDARD_COLOR_MAP) {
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

function parseNotes(entries: OoxmlArchiveEntries, readMarkup: (...args: any[]) => any, packageModel: Parameters<typeof parsePptxShapeTree>[0]['packageModel'], slideRecord: Record<string, any>, profile: PresentationNamespaces, addResource: Parameters<typeof parsePptxShapeTree>[0]['addResource'], slideTheme: PresentationTheme, notesMastersByPart: Map<string, any>) {
  const relation = slideRecord.relationships.find(({ type }: { type: string }) => type === `${profile.documentRelationships}/notesSlide`);
  if (!relation || relation.targetMode !== 'Internal' || !entries.has(relation.resolvedTarget)) {
    return Object.freeze({ partPath: undefined, text: '', elements: Object.freeze([]), inheritedElements: Object.freeze([]) });
  }
  const document = readMarkup(relation.resolvedTarget);
  const notesRoot = root(document);
  const commonSlide = firstChild(notesRoot, 'cSld');
  const relationships = pptxRelationshipsFor(packageModel as Parameters<typeof pptxRelationshipsFor>[0], relation.resolvedTarget);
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
  const showMasterShapes = boolean(attribute(notesRoot, 'showMasterSp'), true);
  const drawing = projectPptxNotesDrawing(rawElements, master, relation.resolvedTarget, showMasterShapes);
  const { elements } = drawing;
  const bodyElements = elements.filter(({ placeholder }) => placeholder?.type === 'body');
  const shapeTree = firstChild(commonSlide, 'spTree');
  const target = pptxNotesBody((shapeTree && sourcePptxPictureMarkup(shapeTree as Parameters<typeof sourcePptxPictureMarkup>[0])) as Parameters<typeof pptxNotesBody>[0], profile.presentationml);
  const bodyIssue = target.issue || (bodyElements.length !== Number(!!target.shape) ? 'unresolved-notes-body' : undefined);
  const text = bodyElements
    .map((element) => (element as typeof element & { text: string }).text ?? '')
    .filter(Boolean)
    .join('\n');
  return Object.freeze({
    partPath: relation.resolvedTarget,
    text,
    ...(bodyIssue ? { bodyIssue } : {}),
    ...drawing,
    directElements: rawElements,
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

function parseLegacyComments(entries: OoxmlArchiveEntries, readMarkup: (...args: any[]) => any, slideRecord: Record<string, any>, profile: PresentationNamespaces, commentAuthors: Map<string, any>) {
  const relationships = slideRecord.relationships.filter(({ type }: { type: string }) =>
    type === `${profile.documentRelationships}/comments`);
  return Object.freeze(relationships.flatMap((relation: Record<string, any>) => {
    if (relation.targetMode !== 'Internal' || !entries.has(relation.resolvedTarget)) return [];
    const document = readMarkup(relation.resolvedTarget);
    const commentRoot = root(document);
    return elementDescendants(commentRoot, 'cm').map((comment) => {
      const position = firstChild(comment, 'pos');
      const text = elementText(firstChild(comment, 'text')) || elementDescendants(comment, 't').map(elementText).join('');
      const authorId = attribute(comment, 'authorId');
      const author = commentAuthors.get(authorId!);
      return Object.freeze(compact({
        id: attribute(comment, 'id') ?? attribute(comment, 'idx') ?? '',
        index: attribute(comment, 'idx'),
        authorId,
        authorName: author?.name,
        authorInitials: author?.initials,
        authorUserId: author?.userId,
        authorProviderId: author?.providerId,
        threading: readPptxLegacyThread(comment),
        createdAt: attribute(comment, 'dt'),
        text,
        position: position ? Object.freeze({ x: number(attribute(position, 'x'), 0), y: number(attribute(position, 'y'), 0) }) : undefined,
        partPath: relation.resolvedTarget,
      }));
    });
  }));
}

function parseLegacyCommentAuthors(entries: OoxmlArchiveEntries, readMarkup: (...args: any[]) => any, part: { partPath: string } | undefined) {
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

function parseLegacyCommentAuthorPresence(author: OoxmlXmlElement) {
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

function parseSections(rootElement: OoxmlXmlElement) {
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

function presentationSectionList(rootElement: OoxmlXmlElement) {
  const presentationNamespace = rootElement?.name?.namespaceUri;
  const extensionList = firstChildInNamespace(rootElement, 'extLst', presentationNamespace);
  const extension = elementChildrenInNamespace(extensionList, 'ext', presentationNamespace)
    .find((candidate) => attribute(candidate, 'uri') === SECTION_EXTENSION_URI);
  return firstChildInNamespace(extension, 'sectionLst', OOXML_NAMESPACE.powerpoint2010);
}

function parseCustomShows(rootElement: OoxmlXmlElement, slides: any[], profile: PresentationNamespaces) {
  const namespace = profile.presentationml;
  const list = firstChildInNamespace(rootElement, 'custShowLst', namespace);
  const slideByRelationship = new Map(slides.map(slide => [slide.relationshipId, slide.id]));
  return Object.freeze(elementChildrenInNamespace(list, 'custShow', namespace).map((show: OoxmlXmlElement) => {
    const roster = firstChildInNamespace(show, 'sldLst', namespace);
    const relationshipIds = elementChildrenInNamespace(roster, 'sld', namespace)
      .map((item: OoxmlXmlElement) => getOoxmlAttribute(item, profile.relationshipAttributes, 'id')).filter(Boolean);
    return Object.freeze({
      id: getOoxmlAttribute(show, '', 'id') ?? '',
      name: getOoxmlAttribute(show, '', 'name') ?? '',
      relationshipIds: Object.freeze(relationshipIds),
      slideIds: Object.freeze(relationshipIds.flatMap((relationshipId: string | undefined) => {
        const id = slideByRelationship.get(relationshipId!);
        return id ? [id] : [];
      })),
    });
  }));
}

function parseShowProperties(show: OoxmlXmlElement | undefined, theme: PresentationTheme) {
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
    ...readShowExtensions(show,theme),
  }));
}

function parsePrintProperties(element: OoxmlXmlElement) {
  const defaults = DEFAULT_PPTX_PRINT_PROPERTIES;
  const list = firstChildInNamespace(element, 'extLst', element.name.namespaceUri);
  const slot = elementChildrenInNamespace(list, 'ext', element.name.namespaceUri)
    .find((item: OoxmlXmlElement) => getOoxmlAttribute(item, '', 'uri') === PPTX_HANDOUT_EXTENSION);
  const order = firstChildInNamespace(slot, 'order', PPTX_HANDOUT_EXTENSION);
  const handoutOrder = order && getOoxmlAttribute(order, '', 'val');
  return Object.freeze({
    ...(handoutOrder === 'row' || handoutOrder === 'column' ? { handoutOrder } : {}),
    printWhat: attribute(element, 'prnWhat') ?? defaults.printWhat,
    colorMode: attribute(element, 'clrMode') ?? defaults.colorMode,
    frameSlides: boolean(attribute(element, 'frameSlides'), defaults.frameSlides),
    printHiddenSlides: boolean(attribute(element, 'hiddenSlides'), defaults.printHiddenSlides),
    scaleToFitPaper: boolean(attribute(element, 'scaleToFitPaper'), defaults.scaleToFitPaper),
  });
}

function parseEmbeddedFonts(rootElement: OoxmlXmlElement, packageModel: Pick<OoxmlPackageModel, 'relationshipSets' | 'contentTypes' | 'propertyParts' | 'specialParts'>, presentationPart: string, entries: OoxmlArchiveEntries, addResource: (...args: any[]) => any) {
  const relationships = pptxRelationshipsFor(packageModel, presentationPart);
  return Object.freeze(elementChildren(firstChild(rootElement, 'embeddedFontLst'), 'embeddedFont').map((font) => {
    const typeface = attribute(firstChild(font, 'font'), 'typeface') ?? '';
    const variants: Record<string, any> = {};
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

function parseRelationshipReferences(node: OoxmlXmlElement) {
  return Object.freeze(allDescendants(node).flatMap((element: OoxmlXmlElement) => element.attributes
    .filter(({ name }) => name.namespaceUri.includes('/relationships'))
    .map(({ value }) => value)));
}

function relatedRecord<T extends { partPath: string }>(packageModel: Pick<OoxmlPackageModel, 'relationshipSets' | 'contentTypes' | 'propertyParts' | 'specialParts'>, sourcePart: string, relationshipKind: string, records: readonly T[]) {
  const relationship = pptxRelationshipsFor(packageModel, sourcePart).find(({ type, targetMode }) =>
    targetMode === 'Internal' && type.endsWith(`/${relationshipKind}`));
  return relationship
    ? records.find(({ partPath }) => partPath === relationship.resolvedTarget)
    : undefined;
}

function partReference(part: Record<string, any>) {
  return Object.freeze(compact({ id: part.id, relationshipId: part.relationshipId, partPath: part.partPath, name: part.name, type: part.type }));
}

function root(document: OoxmlXmlDocument) {
  return document.children.find((node): node is OoxmlXmlElement => node.kind === 'element')!;
}

function elementChildren(node: OoxmlXmlElement | undefined, localName?: string) {
  const children = node?.children?.filter((child): child is OoxmlXmlElement => child.kind === 'element') ?? [];
  return localName ? children.filter(({ name }) => name.localName === localName) : children;
}

function elementChildrenInNamespace(node: OoxmlXmlElement | undefined, localName: string, namespaceUri: string) {
  return elementChildren(node, localName).filter(({ name }) => name.namespaceUri === namespaceUri);
}

function firstChildInNamespace(node: OoxmlXmlElement | undefined, localName: string, namespaceUri: string) {
  return elementChildrenInNamespace(node, localName, namespaceUri)[0];
}

function firstChild(node: OoxmlXmlElement | undefined, localName: string | undefined) {
  return elementChildren(node, localName)[0];
}

function firstDescendant(node: OoxmlXmlElement | undefined, localName: string): OoxmlXmlElement | undefined {
  if (!node) return undefined;
  for (const child of elementChildren(node)) {
    if (child.name.localName === localName) return child;
    const found = firstDescendant(child, localName);
    if (found) return found;
  }
  return undefined;
}

function allDescendants(node: OoxmlXmlElement | undefined): OoxmlXmlElement[] {
  return elementChildren(node).flatMap((child) => [child, ...allDescendants(child)]);
}

function elementDescendants(node: OoxmlXmlElement | undefined, localName: string) {
  return allDescendants(node).filter(({ name }) => name.localName === localName);
}

function elementText(node: OoxmlXmlElement | undefined): string {
  if (!node) return '';
  return node.children.map((child) => child.kind === 'text' || child.kind === 'cdata' ? child.value : child.kind === 'element' ? elementText(child) : '').join('');
}

function relationshipAttribute(node: OoxmlXmlElement | undefined, localName: string) {
  return node?.attributes.find(({ name }) => name.localName === localName && name.namespaceUri.includes('/relationships'))?.value;
}

function attribute(node: OoxmlXmlElement | undefined, localName: string | undefined) {
  return node?.attributes.find(({ name }) => name.localName === localName)?.value;
}

function number(value: string | undefined, fallback: number) {
  const parsed = Number(value);
  return Number.isFinite(parsed) ? parsed : fallback;
}

function positiveNumber(value: string | undefined, fallback: number) {
  const parsed = number(value, fallback);
  return parsed > 0 ? parsed : fallback;
}

function integer(value: string | undefined, fallback: number) {
  const parsed = Number(value);
  return Number.isSafeInteger(parsed) ? parsed : fallback;
}

function imageSettings(root: OoxmlXmlElement | undefined) {
  if (!root) return {};
  const p = root.name.namespaceUri;
  const extensions = elementChildrenInNamespace(firstChildInNamespace(root, 'extLst', p), 'ext', p);
  const read = (uri: string, name: string) => {
    const matches = extensions.filter(item => attribute(item, 'uri')?.toUpperCase() === uri)
      .flatMap(item => elementChildrenInNamespace(item, name, OOXML_NAMESPACE.powerpoint2010));
    return matches.length === 1 ? attribute(matches[0], 'val')?.trim() : undefined;
  };
  const dpi = read('{D31A062A-798A-4329-ABDD-BBA856620510}', 'defaultImageDpi');
  const discard = read('{E76CE94A-603C-4142-B9EB-6D1370010A27}', 'discardImageEditData');
  return {
    ...(dpi && /^\+?\d+$/u.test(dpi) && Number(dpi) <= 0xffffffff ? { defaultImageDpi: Number(dpi) } : {}),
    ...(['true','false','1','0'].includes(discard!) ? { discardImageEditData: boolean(discard, false) } : {}),
  };
}

function boolean(value: string | undefined, fallback: boolean) {
  if (value === undefined) return fallback;
  return value === '1' || value === 'true' || value === 'on';
}
