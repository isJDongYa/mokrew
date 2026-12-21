// @ts-nocheck
// Ported from Echo Ink Studio echoink.growth.document.pptx/src/pptxRuntime/presentation/drawingModel.mjs
import { readArchiveText } from '@mokrew/document/opc/opc/package';
import { processMarkupCompatibility } from '@mokrew/document/opc/ooxml/mce';
import { OOXML_NAMESPACE, SUPPORTED_PPTX_NAMESPACES } from '@mokrew/document/opc/ooxml/namespaces';
import { ooxmlContentTypeForPart } from '@mokrew/document/opc/ooxml/packageModel';
import { parseInkMl } from '@mokrew/document/opc/ooxml/ink-ml';
import { officeMathLinearSource } from '@mokrew/document/opc/ooxml/office-math';
import { parseOoxmlXml } from '@mokrew/document/opc/ooxml/xmlAst';
import { sheetRange } from '@mokrew/document/sheet-layout';
import { chartWorkbook } from '@mokrew/document/drawing/chart-workbook';
import { parseEmbeddedWorkbook } from '../ast/workbookDependencies.js';
import { readSlideGeometry as readDrawingShapeGeometry } from './slideGeometry.js';
import { readDrawingTextWarpProperties } from '@mokrew/document/drawing/shape-geometry';
import { editablePptxPlotType } from './chartTypes.js';
import { readPptxChartAppearance } from './chartAppearance.js';
import { canFilterPptxChartSeries, pptxFilteredSeriesIndices, pptxChartSeriesNodes, pptxChartFilterIssue } from './chartSeriesFilter.js';
import { scanChartExtensions } from './chartExtensions.js';
import { bindChartPivotFields } from '../parser/chartPivot.js';
import { readPptxSeriesLabels } from '../parser/chartLabelExtensions.js';
import { readPptxChartSeriesSources } from '../parser/chartSources.js';
import {
  chartExtensionNamespace, readPptxChartAxes, readPptxChartUserShapes, linkedPptxChartExtension, readPptxChartStyleParts, readPptxTransitionalChartProperties,
} from './chartSourceProperties.js';
import { parsePptxCoordinate } from './coordinates.js';
import { describePptxModel3d, pptxModel3dNamespace } from '../parser/model3d.js';
import { addInRelationship, readOfficeAddIn, parsePptxZoom, attachSummaryItems } from '../ast/slideAlternatives.js';
import { sourcePptxDrawing3dMarkup, sourcePptxAlternative } from '../parser/markup.js';
import { freezePptxTextMarkup } from '../ast/textBody.js';
import { pptxRelationshipsFor } from './package.js';
import { parsePptxDiagram, projectPptxDiagramMarkup } from './diagramModel.js';
import { drawingNamespace as diagramDrawingNamespace } from './diagramParts.js';
import { drawingParts, drawingPartSites, inkActionSites, inkContextSites, actionSummary } from '../ast/drawingContent.js';
import { readDrawingExtensions } from '../ast/drawingExtensions.js';
import { drawingDesign } from '../ast/designMetadata.js';
import { readPptxDrawingModificationId } from './drawingModificationId.js';
import { readPptxDrawingId } from './drawingCreationId.js';
import { readPptxDecorativeObject } from './decorativeObjects.js';
import { projectPptxTextScene } from './textAppearance.js';
import { readPptxTableTrack } from './tableTracks.js';
import { PPTX_TABLE_CELL_LINES } from './tablePaint.js';
import { parsePptxMediaPicture } from '../parser/media.js';
import { pptxTextCascade, pptxThemeFontKeys as THEME_FONT_KEYS } from '../ast/textCascade.js';
import { parsePptxDrawingAction } from '../parser/drawingAction.js';
import { pptxOfficeMathRoot, projectPptxOfficeMath } from '../parser/mathMarkup.js';
import { pptxRelationshipRules } from './relationshipRules.js';
import { PPTX_PHOTO_EXTENSION_URI, PPTX_SVG_EXTENSION_URI, PPTX_SVG_MIME, isPptxSvg, pptxNaturalPictureSize, pptxPhysicalPictureSize } from './pictureResources.js';
import { readPptxPictureEffectMarkup, projectPptxPictureEffectMarkup } from '../ast/pictureEffectMarkup.js';

const DEFAULT_BOUNDS = Object.freeze({ x: 0, y: 0, width: 0, height: 0 });
const TABLE_STYLE_REGIONS = ['wholeTbl', 'band1H', 'band2H', 'band1V', 'band2V', 'firstCol', 'lastCol', 'firstRow', 'lastRow', 'nwCell', 'neCell', 'swCell', 'seCell'];
const TABLE_STYLE_LINE_NAMES = { left: 'left', right: 'right', top: 'top', bottom: 'bottom', insideH: 'insideH', insideV: 'insideV', diagonalDown: 'tl2br', diagonalUp: 'tr2bl' };
const BUILTIN_MEDIUM_TABLE = '{5C22544A-7EE6-4342-B048-85BDC9FD1C3A}';
const BUILTIN_GRID_TABLE = '{5940675A-B579-460E-94D1-54222C63F5DA}';
const themeFormatNodes = new WeakMap();
export const PPTX_STANDARD_COLOR_MAP = Object.freeze({
  bg1: 'lt1', tx1: 'dk1', bg2: 'lt2', tx2: 'dk2',
  accent1: 'accent1', accent2: 'accent2', accent3: 'accent3',
  accent4: 'accent4', accent5: 'accent5', accent6: 'accent6',
  hlink: 'hlink', folHlink: 'folHlink',
});

export function pptxTableThemeColors(theme) {
  const colors = theme?.colors ?? {};
  return Object.freeze({ ...colors, ...Object.fromEntries(Object.entries(theme?.colorMap ?? PPTX_STANDARD_COLOR_MAP)
    .map(([role, key]) => [role, colors[key]])) });
}

export function pptxTableStyleThemeKey(theme) {
  if (!theme?.partPath) return 'default';
  const roles = Object.entries(PPTX_STANDARD_COLOR_MAP);
  const mapping = roles.map(([role, fallback]) => theme.colorMap?.[role] ?? fallback);
  return theme.overridePartPath || roles.some(([, fallback], index) => fallback !== mapping[index])
    ? JSON.stringify([theme.partPath, theme.overridePartPath ?? '', mapping]) : theme.partPath;
}

export function parsePptxTableStyleCatalog(entries, part, themes, packageModel, addResource) {
  const root = part && rootElement(processMarkupCompatibility(
    parseOoxmlXml(readArchiveText(entries, part.partPath), part.partPath), SUPPORTED_PPTX_NAMESPACES,
  ));
  const source = part && root ? Object.freeze({ partPath: part.partPath, root: freezePptxTextMarkup(root) }) : undefined;
  return projectPptxTableStyleCatalog(source, themes, { entries, packageModel, addResource });
}

export function projectPptxTableStyleCatalog(source, themes, resources) {
  const root = source?.root;
  const nodes = elementChildren(root, 'tblStyle');
  const context = source && withPptxPartRelationships(resources, source.partPath);
  const definitions = new Map(nodes.filter(node => /^\{[A-F0-9]{8}(?:-[A-F0-9]{4}){3}-[A-F0-9]{12}\}$/iu.test(attribute(node, 'styleId') ?? ''))
    .map(node => [attribute(node, 'styleId').toUpperCase(), node]));
  const choices = new Map([[BUILTIN_MEDIUM_TABLE, 'Medium Style 2 – Accent 1'], [BUILTIN_GRID_TABLE, 'No Style, Table Grid']]);
  for (const [id, node] of definitions) choices.set(id, attribute(node, 'styleName') || id);
  const resolve = theme => Object.freeze({
    [BUILTIN_MEDIUM_TABLE]: builtinTableStyle(theme, true),
    [BUILTIN_GRID_TABLE]: builtinTableStyle(theme, false),
    ...Object.fromEntries([...definitions].map(([id, node]) => [id, parseTableStyleRegions(node, theme, context)])),
  });
  return Object.freeze({
    ...(source ? { source } : {}),
    defaultId: attribute(root, 'def')?.toUpperCase(),
    choices: Object.freeze([...choices].map(([id, name]) => Object.freeze({ id, name }))),
    themes: Object.freeze(Object.fromEntries([...themes, ['default', undefined]].map(([path, theme]) => [path, resolve(theme)]))),
  });
}

function builtinTableStyle(theme, medium) {
  const colors = pptxTableThemeColors(theme);
  const color = (scheme, fallback) => Object.freeze({ kind: 'solid', color: colors[scheme] ?? fallback, scheme });
  const ink = color('tx1', '#000000');
  const paper = color('bg1', '#FFFFFF');
  const accent = color('accent1', '#4F81BD');
  const line = Object.freeze({ ...(medium ? paper : ink), width: 1 });
  const borders = Object.freeze(Object.fromEntries(['left', 'right', 'top', 'bottom', 'insideH', 'insideV'].map(side => [side, line])));
  const whole = Object.freeze({ borders, fill: Object.freeze({ kind: 'none' }), text: Object.freeze({ color: ink.color }) });
  if (!medium) return Object.freeze({ wholeTbl: whole });
  return Object.freeze({
    wholeTbl: whole,
    firstRow: Object.freeze({ fill: accent, text: Object.freeze({ color: paper.color, bold: true }) }),
    band1H: Object.freeze({ fill: Object.freeze({ ...accent, transparency: 75 }) }),
    band2H: Object.freeze({ fill: Object.freeze({ ...accent, transparency: 90 }) }),
  });
}

function parseTableStyleRegions(style, theme, context) {
  const themeWithAliases = tableReferenceTheme(theme);
  const tableContext = { ...context, tablePaint: true };
  const background = firstChild(style, 'tblBg');
  const regions = TABLE_STYLE_REGIONS.flatMap(region => {
    const node = firstChild(style, region);
    if (!node) return [];
    const properties = firstChild(node, 'tcStyle');
    const rawBorders = firstChild(properties, 'tcBdr');
    const borders = Object.fromEntries(Object.entries(TABLE_STYLE_LINE_NAMES).flatMap(([side, localName]) => {
      const wrapper = firstChild(rawBorders, localName);
      const direct = parseLine(wrapper, themeWithAliases, 'ln', tableContext);
      const reference = readTableStyleReference(wrapper, 'lnRef', themeWithAliases);
      const format = themeFormatNodes.get(themeWithAliases);
      const indexed = reference?.index > 0 ? elementChildren(firstChild(format?.node, 'lnStyleLst'))[reference.index - 1] : undefined;
      const resolved = indexed && parseLine({ children:[indexed] },
        { ...themeWithAliases, placeholderColor:reference }, 'ln', withPptxPartRelationships(tableContext, format.partPath));
      if (direct) return [[side, direct]];
      if (!reference) return [];
      return [[side, Object.freeze({ ...(resolved ?? (reference.index === 0 ? { kind:'none' } : {})), lineReference:reference })]];
    }));
    return [[region, Object.freeze(compact({
      ...parseTableStyleFill(properties, themeWithAliases, tableContext),
      borders: Object.keys(borders).length ? Object.freeze(borders) : undefined,
      text: parseTableTextStyle(firstChild(node, 'tcTxStyle'), themeWithAliases),
      cell3D: tablePaintMarkup(firstChild(properties, 'cell3D')),
    }))]];
  });
  if (background) regions.unshift(['tblBg', Object.freeze(compact({
    ...parseTableStyleFill(background, themeWithAliases, tableContext),
    ...parseTableStyleEffects(background, themeWithAliases),
  }))]);
  return Object.freeze(Object.fromEntries(regions));
}

function tableReferenceTheme(theme) {
  const effective = { ...theme, colors:pptxTableThemeColors(theme) };
  const source = themeFormatNodes.get(theme);
  if (source) themeFormatNodes.set(effective, source);
  return effective;
}

function withPptxPartRelationships(context, partPath) {
  if (!context || !partPath || !context.packageModel) return context;
  const relationships = pptxRelationshipsFor(context.packageModel, partPath);
  return { ...context, relationshipMap: new Map(relationships.map(relationship => [relationship.id, relationship])) };
}

function readTableStyleReference(container, key, theme) {
  const node = firstChild(container, key);
  if (!node) return undefined;
  const color = elementChildren(node).find(isColorNode);
  return Object.freeze({ index: integer(attribute(node, 'idx'), 0), ...parseTablePaintColor(color, theme, true) });
}

function tableThemeFillStyle(theme, index) {
  const format = themeFormatNodes.get(theme);
  if (!format || index < 1 || index === 1000) return undefined;
  const styles = index >= 1001 ? 'bgFillStyleLst' : 'fillStyleLst';
  const style = elementChildren(firstChild(format.node, styles))[index >= 1001 ? index - 1001 : index - 1];
  return style ? { style, partPath:format.partPath } : undefined;
}

function parseTableStyleFill(container, theme, context) {
  const direct = parseFill(firstChild(container, 'fill'), theme, context);
  if (direct) return { fill: direct };
  const fillReference = readTableStyleReference(container, 'fillRef', theme);
  if (!fillReference) return {};
  const { index } = fillReference;
  if (index === 0 || index === 1000) return { fill:Object.freeze({ kind:'none' }), fillReference };
  const resolved = tableThemeFillStyle(theme, index);
  const fill = resolved && parseFill({ children:[resolved.style] }, { ...theme, placeholderColor:fillReference },
    withPptxPartRelationships(context, resolved.partPath));
  return { fill, fillReference };
}

function parseTableStyleEffects(container, theme) {
  const effectReference = readTableStyleReference(container, 'effectRef', theme);
  const format = themeFormatNodes.get(theme);
  const referenced = effectReference?.index > 0
    ? elementChildren(firstChild(format?.node, 'effectStyleLst'))[effectReference.index - 1] : undefined;
  const direct = firstChild(container, 'effectLst') || firstChild(container, 'effectDag');
  const effectSource = direct ? container : referenced;
  if (!effectSource) return { effectReference };
  const effectTheme = referenced && !direct ? { ...theme, placeholderColor:effectReference } : theme;
  return { effectReference, effects:parseEffects(effectSource, effectTheme),
    effectGraph:tablePaintMarkup(firstChild(effectSource, 'effectDag')) };
}

function parseTableTextStyle(node, theme) {
  if (!node) return undefined;
  const inlineFont = firstChild(node, 'font');
  const referenceNode = firstChild(node, 'fontRef');
  const index = attribute(referenceNode, 'idx');
  const referencedPaint = parseTablePaintColor(elementChildren(referenceNode).find(isColorNode), theme, true);
  const directPaint = elementChildren(node).find(isColorNode);
  const fontReference = referenceNode ? Object.freeze({ index, ...referencedPaint }) : undefined;
  const themeFont = family => ['major','minor'].includes(index) ? theme.fonts?.[index + family] : undefined;
  const inline = (script, family) => attribute(firstChild(inlineFont, script), 'typeface') || themeFont(family);
  return Object.freeze(compact({
    ...(directPaint ? parseTablePaintColor(directPaint, theme, true) : referencedPaint),
    bold: tableStyleSwitch(attribute(node, 'b')),
    italic: tableStyleSwitch(attribute(node, 'i')),
    fontFamily: inline('latin', 'Latin'),
    eastAsianFont: inline('ea', 'EastAsian'),
    complexScriptFont: inline('cs', 'ComplexScript'),
    fontReference,
    fontCollection: tablePaintMarkup(inlineFont),
  }));
}

function tablePaintMarkup(node) {
  if (!node) return undefined;
  return Object.freeze({
    kind:node.name.localName,
    ...(node.attributes.length ? { attributes:Object.freeze(node.attributes.map(({ name, value }) =>
      Object.freeze({ name:name.qualifiedName, namespace:name.namespaceUri, value }))) } : {}),
    ...(node.children.length ? { children:Object.freeze(node.children.flatMap(child => child.kind === 'element'
      ? [tablePaintMarkup(child)] : child.kind === 'text' ? [child.value] : [])) } : {}),
  });
}

function tableStyleSwitch(value) {
  return value === 'on' ? true : value === 'off' ? false : undefined;
}

export function parsePptxShapeTree({
  entries,
  chartWorkbooks,
  diagrams,
  shapeTree,
  relationships,
  packageModel,
  addResource,
  theme,
  inheritedTextStyles,
  placeholderListStyles,
  captureTextBody,
  pictureMarkupSource,
}) {
  if (!shapeTree) return Object.freeze([]);
  const relationshipMap = new Map(relationships.map((relationship) => [relationship.id, relationship]));
  const inkChoices=inkActionSites(pictureMarkupSource?.(shapeTree)??shapeTree);
  const context = { entries, chartWorkbooks, diagrams, shapeTree, inkChoices, relationshipMap, packageModel, addResource, theme, inheritedTextStyles, placeholderListStyles, captureTextBody, pictureMarkupSource };
  return Object.freeze(elementChildren(shapeTree).flatMap((node) => parseShapeTreeNode(node, context)));
}

export function parsePptxTheme(entries, partPath, baseTheme, captureExtensions?) {
  if (!partPath || !entries.has(partPath)) return baseTheme ?? emptyTheme();
  const raw = parseOoxmlXml(readArchiveText(entries, partPath), partPath);
  captureExtensions?.(raw,partPath);
  const document = processMarkupCompatibility(raw, SUPPORTED_PPTX_NAMESPACES);
  return projectPptxThemeMarkup(rootElement(document), partPath, baseTheme, rootElement(raw));
}

function themeFamily(root) {
  const familyNamespace = 'http://schemas.microsoft.com/office/thememl/2012/main';
  const ext = elementChildren(firstChild(root,'extLst'),'ext').filter(item => item.name.namespaceUri===root.name.namespaceUri
    && [familyNamespace,'{05A4C25C-085E-4340-85A3-A5531E510DB2}'].includes(attribute(item,'uri')));
  const value = ext.flatMap(item => elementChildren(item,'themeFamily'))
    .find(item => item.name.namespaceUri===familyNamespace);
  const guid = /^\{[0-9a-f]{8}-(?:[0-9a-f]{4}-){3}[0-9a-f]{12}\}$/iu;
  const id = attribute(value,'id'), variantId = attribute(value,'vid');
  if (!value || !guid.test(id ?? '') || !guid.test(variantId ?? '')) return {};
  return { family:Object.freeze({ name:attribute(value,'name'), id, variantId }) };
}

export function projectPptxThemeMarkup(root, partPath, baseTheme, original = root) {
  if (!root || !['theme', 'themeOverride'].includes(root.name.localName)) return baseTheme ?? emptyTheme();
  const styles = root.name.localName === 'theme' ? firstChild(root, 'themeElements') : root;
  const colorScheme = firstChild(styles, 'clrScheme');
  const fontScheme = firstChild(styles, 'fontScheme');
  const ownFormat = firstChild(styles, 'fmtScheme');
  const format = ownFormat ? { node: ownFormat, partPath } : themeFormatNodes.get(baseTheme);
  const formatScheme = format?.node;
  const theme = {
    ...(baseTheme ?? emptyTheme()),
    name: attribute(root, 'name') ?? baseTheme?.name ?? '',
    partPath: baseTheme?.partPath ?? partPath,
    ...(root.name.localName === 'themeOverride' ? { overridePartPath: partPath } : {}),
    ...(colorScheme ? { colorSchemeName: attribute(colorScheme, 'name') ?? '', colors: parseColorScheme(colorScheme) } : {}),
    ...(fontScheme ? parseFontScheme(fontScheme) : {}),
    ...(root.name.localName === 'theme' ? {
      ...themeFamily(original),
      colorVariants: Object.freeze(elementChildren(firstChild(root, 'extraClrSchemeLst'), 'extraClrScheme')
        .map(variant => {
          const scheme = firstChild(variant, 'clrScheme');
          return Object.freeze({
            name: attribute(scheme, 'name') ?? '',
            colors: parseColorScheme(scheme),
            colorMap: parsePptxColorMap(firstChild(variant, 'clrMap')),
          });
        })),
    } : {}),
  };
  if (formatScheme) {
    theme.formatSchemeName = attribute(formatScheme, 'name') ?? '';
    theme.effectStyles = Object.freeze(elementChildren(firstChild(formatScheme, 'effectStyleLst'), 'effectStyle')
      .map((style, index) => Object.freeze({
        index: index + 1,
        effects: parseEffects(style, theme),
        ...(firstChild(style, 'effectDag') ? { effectDag: true } : {}),
        ...(firstChild(style, 'scene3d') ? { scene3d: true } : {}),
        ...(firstChild(style, 'sp3d') ? { shape3d: true } : {}),
        appearance3d: parseDrawing3d(style,theme),
      })));
    themeFormatNodes.set(theme, format);
  }
  return Object.freeze(theme);
}

export function copyPptxThemeProjection(theme, changes, keepResourceOwner = false) {
  const copied = Object.freeze({ ...theme, ...changes });
  const format = themeFormatNodes.get(theme);
  if (format) themeFormatNodes.set(copied, !keepResourceOwner && format.partPath === theme.partPath && copied.partPath !== theme.partPath
    ? { ...format, partPath: copied.partPath } : format);
  return copied;
}

function parseColorScheme(colorScheme) {
  const colors = {};
  for (const colorNode of elementChildren(colorScheme)) {
    const color = parseColorNode(elementChildren(colorNode)[0], undefined);
    if (color?.color) colors[colorNode.name.localName] = color.color;
  }
  return Object.freeze(colors);
}

function parseFontScheme(fontScheme) {
  const major = firstDescendant(fontScheme, 'majorFont');
  const minor = firstDescendant(fontScheme, 'minorFont');
  const supplementaryFonts = font => Object.freeze(Object.fromEntries(elementChildren(font, 'font')
    .map(node => [attribute(node, 'script'), attribute(node, 'typeface')])
    .filter(([script, typeface]) => script && typeface)));
  return {
    fontSchemeName: attribute(fontScheme, 'name') ?? '',
    supplementalFonts: Object.freeze({ major: supplementaryFonts(major), minor: supplementaryFonts(minor) }),
    fonts: Object.freeze({
      majorLatin: attribute(firstDescendant(major, 'latin'), 'typeface') ?? '',
      majorEastAsian: attribute(firstDescendant(major, 'ea'), 'typeface') ?? '',
      majorComplexScript: attribute(firstDescendant(major, 'cs'), 'typeface') ?? '',
      minorLatin: attribute(firstDescendant(minor, 'latin'), 'typeface') ?? '',
      minorEastAsian: attribute(firstDescendant(minor, 'ea'), 'typeface') ?? '',
      minorComplexScript: attribute(firstDescendant(minor, 'cs'), 'typeface') ?? '',
    }),
  };
}

export function parsePptxColorMap(node, fallback = PPTX_STANDARD_COLOR_MAP) {
  if (!node) return fallback;
  return Object.freeze(Object.fromEntries(Object.entries(fallback).map(([role, defaultKey]) => [
    role, attribute(node, role) ?? defaultKey,
  ])));
}

export function pptxThemeWithColorMap(theme, colorMap) {
  if (!theme || theme.colorMap === colorMap) return theme;
  const effective = Object.freeze({ ...theme, colorMap });
  const format = themeFormatNodes.get(theme);
  if (format) themeFormatNodes.set(effective, format);
  return effective;
}

export function parsePptxBackground(container, theme, context) {
  const background = firstChild(container, 'bg');
  if (!background) return undefined;
  const properties = firstChild(background, 'bgPr');
  const reference = firstChild(background, 'bgRef');
  if (properties) {
    return Object.freeze({
      kind: 'properties',
      fill: parseFill(properties, theme, context) ?? Object.freeze({ kind: 'none' }),
    });
  }
  if (reference) {
    const index = integer(attribute(reference, 'idx'), 0);
    const color = parseColorNode(elementChildren(reference).find(isColorNode), theme);
    const format = themeFormatNodes.get(theme);
    const style = index >= 1001
      ? elementChildren(firstChild(format?.node, 'bgFillStyleLst'))[index - 1001]
      : elementChildren(firstChild(format?.node, 'fillStyleLst'))[index - 1];
    const fillContext = context && format && style?.name.localName === 'blipFill' ? {
      ...context,
      relationshipMap: new Map(pptxRelationshipsFor(context.packageModel, format.partPath)
        .map(relationship => [relationship.id, relationship])),
    } : context;
    const fill = style ? parseFill({ children: [style] }, { ...theme, placeholderColor: color }, fillContext) : undefined;
    return Object.freeze({
      kind: 'theme-reference',
      index,
      ...color,
      fill: fill ?? Object.freeze({ kind: 'none' }),
    });
  }
  return Object.freeze({ kind: 'none', fill: Object.freeze({ kind: 'none' }) });
}

export function parsePptxTextBody(textBody, theme, relationships = new Map(), addResource = () => undefined, sourceContext,
  inheritedListStyles = []) {
  if (!textBody) return Object.freeze({ paragraphs: Object.freeze([]), text: '' });
  const relationshipMap = relationships instanceof Map
    ? relationships
    : new Map(relationships.map((relationship) => [relationship.id, relationship]));
  const bodyProperties = firstChild(textBody, 'bodyPr');
  const normalAutofit = firstChild(bodyProperties, 'normAutofit');
  const listStyles = [firstChild(textBody, 'lstStyle'), ...inheritedListStyles];
  const paragraphs = elementChildren(textBody)
    .filter(({ name }) => name.localName === 'p')
    .map((paragraph, index) => {
      const level = integer(attribute(firstChild(paragraph, 'pPr'), 'lvl'), 0);
      return parseParagraph(paragraph, theme, index, relationshipMap, addResource,
        listStyles.flatMap(style => [firstChild(style, `lvl${level + 1}pPr`), firstChild(style, 'defPPr')]), sourceContext);
    });
  return Object.freeze({
    text: paragraphs.map(({ text }) => text).join('\n'),
    paragraphs: Object.freeze(paragraphs),
    properties: Object.freeze(compact({
      anchor: normalizedEnum(attribute(bodyProperties, 'anchor'), {
        t: 'top', ctr: 'middle', b: 'bottom', just: 'justified', dist: 'distributed',
      }),
      vertical: normalizedEnum(attribute(bodyProperties, 'vert'), {
        horz: 'horizontal', vert: 'vertical', vert270: 'vertical-270', wordArtVert: 'word-art-vertical',
        eaVert: 'east-asian-vertical', mongolianVert: 'mongolian-vertical', wordArtVertRtl: 'word-art-vertical-rtl',
      }),
      wrap: normalizedEnum(attribute(bodyProperties, 'wrap'), { square: 'square', none: 'none' }),
      verticalOverflow: normalizedEnum(attribute(bodyProperties, 'vertOverflow'), { overflow: 'overflow', clip: 'clip', ellipsis: 'ellipsis' }),
      horizontalOverflow: normalizedEnum(attribute(bodyProperties, 'horzOverflow'), { overflow: 'overflow', clip: 'clip' }),
      leftInset: emuPoints(attribute(bodyProperties, 'lIns')),
      rightInset: emuPoints(attribute(bodyProperties, 'rIns')),
      topInset: emuPoints(attribute(bodyProperties, 'tIns')),
      bottomInset: emuPoints(attribute(bodyProperties, 'bIns')),
      columns: optionalInteger(attribute(bodyProperties, 'numCol')),
      columnSpacing: emuPoints(attribute(bodyProperties, 'spcCol')),
      rotation: angle(attribute(bodyProperties, 'rot')),
      fromWordArt: optionalBoolean(attribute(bodyProperties, 'fromWordArt')),
      anchorCenter: optionalBoolean(attribute(bodyProperties, 'anchorCtr')),
      forceAntiAlias: optionalBoolean(attribute(bodyProperties, 'forceAA')),
      compatibleLineSpacing: optionalBoolean(attribute(bodyProperties, 'compatLnSpc')),
      spaceFirstLastParagraph: optionalBoolean(attribute(bodyProperties, 'spcFirstLastPara')),
      textWarp: readDrawingTextWarpProperties(bodyProperties),
      ...projectPptxTextScene(bodyProperties, theme, { drawingml: bodyProperties?.name.namespaceUri }, parseColorNode, emuPoints, angle),
      rightToLeftColumns: optionalBoolean(attribute(bodyProperties, 'rtlCol')),
      overflow: firstChild(bodyProperties, 'spAutoFit') ? 'shape-autofit'
        : normalAutofit ? 'text-autofit'
          : firstChild(bodyProperties, 'noAutofit') ? 'none' : undefined,
      fontScale: attribute(normalAutofit, 'fontScale') !== undefined ? percentage(attribute(normalAutofit, 'fontScale'), 100) : undefined,
      lineSpaceReduction: attribute(normalAutofit, 'lnSpcReduction') !== undefined ? percentage(attribute(normalAutofit, 'lnSpcReduction'), 0) : undefined,
    })),
  });
}

function parseShapeTreeNode(node, context) {
  switch (node.name.localName) {
    case 'sp': return [parseShape(node, context)];
    case 'pic': return [parsePicture(node, context)].filter(Boolean);
    case 'graphicFrame': return [parseGraphicFrame(node, context)].filter(Boolean);
    case 'grpSp': return [parseGroup(node, context)];
    case 'cxnSp': return [parseConnector(node, context)];
    case 'contentPart': return [parseContentPart(node, context)];
    default: return [];
  }
}

function parseShape(node, context) {
  const identity = parseIdentity(node, context);
  const shapeProperties = firstChild(node, 'spPr');
  const transform = parseTransform(node);
  const placeholder = parsePlaceholder(node, context);
  const body = firstChild(node, 'txBody');
  const listStyle = firstChild(body, 'lstStyle');
  if (placeholder && listStyle) context.placeholderListStyles?.set(identity.id, listStyle);
  const inheritedListStyles = context.inheritedTextStyles?.(placeholder);
  context.captureTextBody?.(identity.id, body, placeholder, inheritedListStyles);
  const textBody = parsePptxTextBody(body, context.theme, context.relationshipMap, context.addResource, context, inheritedListStyles);
  return Object.freeze({
    type: 'shape',
    ...identity,
    locks: parseDrawingLocks(node),
    ...transform,
    ...(placeholder ? { geometryExplicit: !!(firstChild(shapeProperties, 'prstGeom') || firstChild(shapeProperties, 'custGeom')) } : {}),
    geometry: readDrawingShapeGeometry(shapeProperties, transform.bounds.width, transform.bounds.height, 'rect'),
    ...projectPptxDrawingFormat(shapeProperties, firstChild(node, 'style'), context),
    text: textBody.text,
    textBody,
    placeholder,
    textBox: boolean(attribute(firstDescendant(node, 'cNvSpPr'), 'txBox'), false),
  });
}

export function projectPptxDrawingFormat(properties, style, context, { group = false, picture = false } = {}) {
  const { theme } = context;
  // Keep the lower-priority theme values so clearing a local override works
  // in the editing AST before compilation, including after format painting.
  const directFill = group || !picture ? parseFill(properties, theme, context) : undefined;
  const inheritedFill = style && (group || !picture) ? parseTableStyleFill(style, theme, context) : undefined;
  const themeFill = inheritedFill?.fill;
  const fill = directFill ?? themeFill;
  const directLine = !group && parseLine(properties, theme, 'ln', context);
  const lineReference = !group && readTableStyleReference(style, 'lnRef', theme);
  const format = themeFormatNodes.get(theme);
  const themeLine = lineReference?.index > 0 && elementChildren(firstChild(format?.node, 'lnStyleLst'))[lineReference.index - 1];
  const inheritedLine = themeLine ? parseLine({ children: [themeLine] },
    { ...theme, placeholderColor: lineReference }, 'ln', withPptxPartRelationships(context, format.partPath)) : undefined;
  const line = directLine || inheritedLine;
  const directEffect = firstChild(properties, 'effectLst') ?? firstChild(properties, 'effectDag');
  const effectReference = !directEffect && readTableStyleReference(style, 'effectRef', theme);
  const themeEffect = effectReference?.index > 0 && elementChildren(firstChild(format?.node, 'effectStyleLst'))[effectReference.index - 1];
  const effects = themeEffect ? parseEffects(themeEffect, { ...theme, placeholderColor: effectReference }) : parseEffects(properties, theme);
  const threeDimensional = readObject3d(properties, theme, { children: style ? [style] : [] });
  // phClr is local to the matching format-matrix reference. Persist the
  // reference separately from its resolved colors so subsequent palette edits
  // can reapply both the reference tint and the individual stop transforms.
  const references = style ? {} : undefined;
  if (references) for (const [key, ref] of [['fill', inheritedFill?.fillReference], ['line', lineReference], ['effects', effectReference]]) {
    if (ref?.scheme && ref.scheme !== 'phClr') references[key] = compact({ role: ref.scheme, transforms: ref.schemeTransforms });
  }
  const styleInheritance = style ? Object.freeze({ fill: themeFill, line: inheritedLine,
    ...(Object.keys(references).length ? {colorReferences: Object.freeze(references)} : {}),
    localFill: !!directFill, localLine: !!directLine, localEffects: !!directEffect }) : undefined;
  return { fill, line, effects, styleInheritance, appearance3d: threeDimensional.appearance3d,
    drawing3dMarkup: threeDimensional.drawing3dMarkup,
    canEditShapeEffects: Boolean(properties && !firstChild(themeEffect || properties, 'effectDag')) };
}

function parsePicture(node, context) {
  const identity = parseIdentity(node, context);
  const selected=sourcePptxAlternative(node);
  if(selected?.name.localName.endsWith('Zm'))identity.zoom=parsePptxZoom(selected);
  if(selected?.name.localName==='webextensionref'){
    const relationshipId=relationshipAttribute(selected,'id');
    const link=context.relationshipMap.get(relationshipId);
    const path=link?.type===addInRelationship&&link.targetMode==='Internal'&&link.resolvedTarget;
    const base={relationshipId,execution:'disabled'};
    identity.officeAddIn=Object.freeze({...base,status:'unavailable'});
    if(path&&context.entries.has(path)&&ooxmlContentTypeForPart(context.packageModel.contentTypes,path)==='application/vnd.ms-office.webextension+xml'){
      try {
        const details=readOfficeAddIn(rootElement(parseOoxmlXml(readArchiveText(context.entries,path),path)));
        if(details) {
          const references=context.packageModel.relationshipSets.flatMap(owner=>owner.relationships
            .filter(relation=>relation.resolvedTarget===path&&relation.type===addInRelationship)
            .map(relation=>Object.freeze({owner:owner.sourcePart,relationshipId:relation.id})));
          identity.officeAddIn=Object.freeze({...base,...details,partPath:path,status:'preserved',references:Object.freeze(references)});
        }
      } catch { /* Retain the package and use the original static picture. */ }
    }
  }
  const choices=selected?.name.localName==='contentPart'&&context.inkChoices?.get(identity.id);
  if(choices?.length===1){
    const relation=context.relationshipMap.get(choices[0].summary.attributes.relationshipId);
    const part=relation?.targetMode==='Internal' && relation.type.endsWith('/customXml') && relation.resolvedTarget;
    if(part && context.entries.has(part)) {
      try {
        const source=parseOoxmlXml(readArchiveText(context.entries,part),part);
        const extension=actionSummary(choices[0],rootElement(source));
        if(extension)identity.drawingExtensions=Object.freeze([...(identity.drawingExtensions??[]),extension]);
      } catch { /* An unsupported choice must never prevent use of its static fallback. */ }
    }
  }
  const properties = firstChild(node, 'spPr');
  const transform = parseTransform(node);
  const appearance = {
    ...projectPptxDrawingFormat(properties, firstChild(node, 'style'), context, { picture: true }),
  };
  const blipFill = firstChild(node, 'blipFill');
  const blip = firstDescendant(blipFill, 'blip');
  const posterRelationshipId = relationshipAttribute(blip, 'embed') ?? relationshipAttribute(blip, 'link');
  const crop = firstChild(blipFill, 'srcRect');
  const tile = firstChild(blipFill,'tile');
  const media = parsePptxMediaPicture(node, blip, context);
  if (media) {
    return Object.freeze(compact({
      ...media,
      ...identity,
      ...appearance,
      locks: parseDrawingLocks(node),
      ...transform,
      crop: Object.freeze({
        left: percentage(attribute(crop, 'l'), 0),
        top: percentage(attribute(crop, 't'), 0),
        right: percentage(attribute(crop, 'r'), 0),
        bottom: percentage(attribute(crop, 'b'), 0),
      }),
      placeholder: parsePlaceholder(node, context),
    }));
  }
  const sources = pictureSources(blip, context);
  const display = sources.embedded?.resourceId ? sources.embedded : sources.link?.resourceId ? sources.link : sources.vector;
  const resourceId = display?.resourceId;
  const physicalSize = [sources.vector, sources.original, display].map(source =>
    source?.resourceId ? pptxPhysicalPictureSize(context.entries.get(source.resourceId), source.mimeType) : undefined).find(Boolean);
  const rawBlip = blip && (context.pictureMarkupSource?.(blip) ?? blip);
  const propertiesNode = firstChild(firstChild(node, 'nvPicPr'), 'cNvPr');
  const rawProperties = propertiesNode && (context.pictureMarkupSource?.(propertiesNode) ?? propertiesNode);
  const effects = parsePictureEffects(blip, context.theme);
  const pictureEffectMarkup = blip && context.pictureMarkupSource
    ? readPptxPictureEffectMarkup(blip, effects, context.pictureMarkupSource) : undefined;
  const pictureFillSyntax = blipFill && (context.pictureMarkupSource?.(blipFill) ?? blipFill);
  return Object.freeze(compact({
    type: 'image',
    ...identity,
    ...appearance,
    locks: parseDrawingLocks(node),
    ...transform,
    relationshipId: display?.relationshipId ?? posterRelationshipId,
    resourceId,
    geometry: readDrawingShapeGeometry(properties, transform.bounds.width, transform.bounds.height, 'rect'),
    externalSource: sources.link?.targetMode === 'External' ? sources.link.target : undefined,
    mimeType: display?.mimeType,
    pictureSources: sources,
    pictureFillMarkup: pictureFillSyntax && Object.freeze({
      syntax: freezePptxTextMarkup(pictureFillSyntax),
      relationships: Object.freeze(allRelationshipAttributes(pictureFillSyntax).flatMap(id => context.relationshipMap.get(id) ?? [])),
    }),
    ...physicalSize,
    ...pictureSettings(rawBlip, rawProperties, context),
    crop: Object.freeze({
      left: percentage(attribute(crop, 'l'), 0),
      top: percentage(attribute(crop, 't'), 0),
      right: percentage(attribute(crop, 'r'), 0),
      bottom: percentage(attribute(crop, 'b'), 0),
    }),
    fillMode: tile ? 'tile' : 'stretch',
    tile: tile && Object.freeze({
      scaleX: percentage(attribute(tile,'sx'),100), scaleY: percentage(attribute(tile,'sy'),100),
      offsetX: number(attribute(tile,'tx'),0), offsetY: number(attribute(tile,'ty'),0),
      alignment: attribute(tile,'algn') ?? 'tl', flip: attribute(tile,'flip') ?? 'none',
    }),
    ...projectPptxPictureEffectMarkup(effects.map(({ value }) => value)),
    pictureEffectMarkup,
    ...readObject3d(properties, context.theme, node),
    canEditPictureEffects: Boolean(properties && !firstChild(properties,'effectDag')),
    placeholder: parsePlaceholder(node, context),
  }));
}

function pictureSettings(blip, properties, context) {
  if (!blip) return {};
  const a = blip.name.namespaceUri;
  const extensions = parent => elementChildren(firstChild(parent, 'extLst'), 'ext')
    .filter(item => item.name.namespaceUri === a);
  const local = extensions(blip)
    .filter(node => attribute(node, 'uri')?.toUpperCase() === '{28A0092B-C50C-407E-A947-70E740481C1C}')
    .flatMap(node => elementChildren(node, 'useLocalDpi'))
    .find(item => item.name.namespaceUri === OOXML_NAMESPACE.drawing2010);
  const attribution = [...extensions(blip), ...extensions(properties)]
    .flatMap(node => elementChildren(node, 'picAttrSrcUrl'))
    .find(item => item.name.namespaceUri === 'http://schemas.microsoft.com/office/drawing/2016/11/main');
  const relationshipId = relationshipAttribute(attribution, 'id');
  let pictureAttribution;
  if (relationshipId) {
    // Resolve only package bytes. A page address is inert attribution data.
    const relation = context.relationshipMap.get(relationshipId);
    const partPath = relation?.targetMode === 'Internal' ? relation.resolvedTarget : undefined;
    const data = partPath && context.entries.get(partPath);
    let address = relation?.targetMode === 'External' ? relation.target : undefined;
    if (data && data.byteLength <= 16384) {
      const text = Buffer.from(data).toString('utf8').trim();
      if (text.startsWith('<')) {
        try { address = elementText(parseOoxmlXml(text, partPath)).trim(); } catch { /* Keep the original relation. */ }
      } else address = text;
    }
    pictureAttribution = Object.freeze(compact({ relationshipId, targetMode: relation?.targetMode, partPath,
      address: /^https?:\/\/[^\s<>]+$/iu.test(address ?? '') ? address : undefined }));
  }
  return compact({ pictureAttribution, compressionState: attribute(blip, 'cstate'),
    useLocalDpi: local && optionalBoolean(attribute(local, 'val') ?? 'true') });
}

// Photo-layer corrections are already baked into the display rendition.
// Keep their source positions separate from the live effects on a:blip.
function photoCorrections(layer) {
  const effects = [];
  const ns = OOXML_NAMESPACE.drawing2010;
  for (const [index, step] of elementChildren(layer, 'imgEffect').filter(node => node.name.namespaceUri === ns).entries()) {
    const [op, extra] = elementChildren(step);
    if (extra || op?.name.namespaceUri !== ns || op.name.localName !== 'brightnessContrast') continue;
    const percent = key => {
      const value = op.attributes.find(attr => !attr.name.namespaceUri && attr.name.localName === key)?.value;
      if (value === undefined) return 0;
      if (/^[+-]?\d+$/u.test(value) && Math.abs(Number(value)) <= 100000) return Number(value) / 1000;
    };
    const brightness = percent('bright'), contrast = percent('contrast');
    if (brightness !== undefined && contrast !== undefined) {
      effects.push(Object.freeze({ index, kind: 'brightnessContrast', brightness, contrast }));
    }
  }
  return effects.length ? Object.freeze(effects) : undefined;
}

function pictureSources(blip, context) {
  const read = (relationshipId, expectedMime, layer) => {
    if (!relationshipId) return undefined;
    const relationship = context.relationshipMap.get(relationshipId);
    const rule = pptxRelationshipRules.get(relationship?.type);
    const photo = layer && rule?.role === 'hdphoto' && relationship.targetMode === 'Internal';
    if (!photo && rule?.role !== 'image') return Object.freeze({ relationshipId });
    const part = relationship.targetMode === 'Internal' ? relationship.resolvedTarget : undefined;
    const bytes = part && context.entries.get(part);
    const mimeType = bytes ? ooxmlContentTypeForPart(context.packageModel.contentTypes, part) ?? mimeTypeForPath(part) : undefined;
    const usable = bytes && (photo ? mimeType === rule.media
      : !expectedMime || mimeType === expectedMime && isPptxSvg(bytes));
    const resourceId = usable ? context.addResource(part, mimeType) : undefined;
    return Object.freeze(compact({ relationshipId, target: relationship.target, targetMode: relationship.targetMode,
      ...(part && !bytes ? { missingPart: part } : {}), resourceId, mimeType, byteLength: bytes?.byteLength,
      corrections: layer && usable ? photoCorrections(layer) : undefined }));
  };
  const extension = (uri, namespace, name) => {
    const list = elementChildren(blip, 'extLst').find(node => node.name.namespaceUri === blip.name.namespaceUri);
    const container = elementChildren(list, 'ext').find(node =>
      node.name.namespaceUri === blip.name.namespaceUri && attribute(node, 'uri')?.replace(/[{}]/gu, '').toUpperCase() === uri.replace(/[{}]/gu, ''));
    return elementChildren(container, name).find(node => node.name.namespaceUri === namespace);
  };
  const svg = extension(PPTX_SVG_EXTENSION_URI, OOXML_NAMESPACE.drawingSvg, 'svgBlip');
  const photo = extension(PPTX_PHOTO_EXTENSION_URI, OOXML_NAMESPACE.drawing2010, 'imgProps');
  const [layer, extra] = elementChildren(photo, 'imgLayer').filter(node => node.name.namespaceUri === OOXML_NAMESPACE.drawing2010);
  const embedded = read(relationshipAttribute(blip, 'embed'));
  const link = read(relationshipAttribute(blip, 'link'));
  const vector = read(relationshipAttribute(svg, 'embed'), PPTX_SVG_MIME);
  const vectorLink = read(relationshipAttribute(svg, 'link'), PPTX_SVG_MIME);
  const [source, duplicate] = layer?.attributes.filter(({ name }) => name.localName === 'embed'
    && [OOXML_NAMESPACE.relationshipAttributes, OOXML_NAMESPACE.strictRelationshipAttributes].includes(name.namespaceUri)) ?? [];
  // Retain the presence of an ambiguous layer so compression cannot discard it.
  const original = extra || duplicate ? Object.freeze({ ambiguous: true }) : read(source?.value, undefined, layer);
  return Object.freeze(compact({ embedded, link, vector, vectorLink, original,
    fallbackResourceId: (vector || vectorLink) && embedded?.resourceId }));
}

function parsePictureEffects(blip, theme) {
  const color = parent => {
    const parsed = parseColorNode(elementChildren(parent).find(isColorNode), theme);
    return Object.freeze(parsed);
  };
  return elementChildren(blip).flatMap(node => {
    if (node.name.namespaceUri !== blip.name.namespaceUri) return [];
    const percent = (key, fallback = 0) => percentage(attribute(node, key), fallback);
    const kind = node.name.localName;
    let parsed;
    switch (kind) {
      case 'alphaModFix': parsed = { amount: percent('amt', 100) }; break;
      case 'lum': parsed = { brightness: percent('bright'), contrast: percent('contrast') }; break;
      case 'clrChange': parsed = { useAlpha: optionalBoolean(attribute(node, 'useA')) ?? true,
        from: color(firstChild(node, 'clrFrom')), to: color(firstChild(node, 'clrTo')) }; break;
      case 'clrRepl': parsed = { to: color(node) }; break;
      case 'duotone': parsed = { colors: Object.freeze(elementChildren(node).filter(isColorNode)
        .map(child => Object.freeze(parseColorNode(child, theme)))) }; break;
      case 'grayscl': parsed = {}; break;
      case 'biLevel': parsed = { threshold: percent('thresh') }; break;
      case 'hsl': parsed = { hue: angle(attribute(node, 'hue')) ?? 0, saturation: percent('sat'), luminance: percent('lum') }; break;
      case 'tint': parsed = { hue: angle(attribute(node, 'hue')) ?? 0, amount: percent('amt') }; break;
      case 'fillOverlay': parsed = { blend: attribute(node, 'blend'), fill: parseFill(node, theme) }; break;
      default: return [];
    }
    return [{ node, value: Object.freeze(compact({ kind, ...parsed })) }];
  });
}

// Rebinding a poster is safe only when this frame is the only user of
// that local relationship. A second slide may share the PNG itself.
function localReferenceCount(context, id) {
  if (!context.localReferences) {
    const counts = new Map();
    function visit(node) {
      for (const attr of node.attributes ?? []) {
        if (/\/relationships$/u.test(attr.name.namespaceUri)) counts.set(attr.value, (counts.get(attr.value) ?? 0) + 1);
      }
      for (const child of elementChildren(node)) visit(child);
    }
    visit(context.shapeTree);
    context.localReferences = counts;
  }
  return context.localReferences.get(id);
}

// A producer can put a VML OLE reference in mc:Choice and its DrawingML thumbnail
// in the equivalent fallback. Retain the selected object as authoritative.
// A fallback may supply only a static local image and never grant edit access.
function alternateOlePicture(graphicData, ole, context) {
  const raw = context.pictureMarkupSource?.(graphicData);
  const id = relationshipAttribute(ole, 'id');
  if (!raw || raw === graphicData || !id) return;
  const mc = OOXML_NAMESPACE.markupCompatibility;
  const p = ole.name.namespaceUri;
  const unique = (parent, name, ns) => {
    const matches = elementChildren(parent, name).filter(child => child.name.namespaceUri === ns);
    return matches.length === 1 ? matches[0] : undefined;
  };
  const alt = unique(raw, 'AlternateContent', mc);
  if (!alt || elementChildren(raw, 'oleObj').length) return;
  const primary = unique(unique(alt, 'Choice', mc), 'oleObj', p);
  const backup = unique(unique(alt, 'Fallback', mc), 'oleObj', p);
  const matches = obj => obj && relationshipAttribute(obj, 'id') === id
    && ['name','progId','showAsIcon'].every(key => attribute(obj, key) === attribute(ole, key))
    && ['embed','link'].every(key => !!unique(obj, key, p) === !!unique(ole, key, p));
  if (!matches(primary) || !matches(backup)) return;
  const pic = unique(backup, 'pic', p);
  if (!pic) return;
  const blip = unique(unique(pic, 'blipFill', p), 'blip', graphicData.name.namespaceUri);
  if (!blip || relationshipAttribute(blip, 'link')) return;
  const relationship = context.relationshipMap.get(relationshipAttribute(blip, 'embed'));
  if (relationship?.targetMode !== 'Internal' || !relationship.type.endsWith('/image')
    || !context.entries.has(relationship.resolvedTarget)) return;
  return pic;
}

function parseGraphicFrame(node, context) {
  const identity = parseIdentity(node, context);
  const childrenIn = (parent, localName, namespace) => elementChildren(parent, localName)
    .find(child => child.name.namespaceUri === namespace);
  const strict = node.name.namespaceUri === OOXML_NAMESPACE.strictPresentationml;
  const drawingNamespace = strict ? OOXML_NAMESPACE.strictDrawingml : OOXML_NAMESPACE.drawingml;
  const graphic = childrenIn(node, 'graphic', drawingNamespace);
  const graphicData = childrenIn(graphic, 'graphicData', drawingNamespace);
  const uri = attribute(graphicData, 'uri') ?? '';
  const placeholder = parsePlaceholder(node, context);
  const common = { ...identity, locks: parseDrawingLocks(node), ...parseTransform(node), graphicUri: uri,
    blackWhiteMode: attribute(node, 'bwMode') ?? 'auto',
    ...(placeholder ? { placeholder } : {}) };
  const picNs = strict ? OOXML_NAMESPACE.strictPicture : OOXML_NAMESPACE.picture;
  const nativePic = uri === picNs && childrenIn(graphicData, 'pic', picNs);
  if (nativePic) {
    const raw = context.pictureMarkupSource?.(nativePic) ?? nativePic;
    const marker = 'http://schemas.microsoft.com/office/drawing/2010/picture';
    const style = childrenIn(raw, 'style', marker);
    const list = childrenIn(raw, 'extLst', marker);
    const references = style && Object.freeze(Object.fromEntries(['lnRef','fillRef','effectRef','fontRef']
      .map(name=>[name,attribute(childrenIn(style,name,drawingNamespace),'idx')])));
    const fallback = pictureSources(childrenIn(childrenIn(nativePic,'blipFill',picNs),'blip',drawingNamespace),context).embedded;
    return Object.freeze(compact({ ...common,type:'image',resourceId:fallback?.resourceId,
      relationshipId:fallback?.relationshipId,mimeType:fallback?.mimeType,
      graphicPicture:Object.freeze(compact({ references,
        extensionUris:list && Object.freeze(elementChildren(list,'ext').filter(item=>item.name.namespaceUri===drawingNamespace)
          .map(item=>attribute(item,'uri'))),
      })),
    }));
  }
  const ole = elementChildren(graphicData).find(child => child.name.localName === 'oleObj'
    && child.name.namespaceUri === node.name.namespaceUri);
  if (ole) {
    const relationshipId = relationshipAttribute(ole, 'id');
    const relationship = relationshipId && context.relationshipMap.get(relationshipId);
    const objectSource = relationship && /\/(?:oleObject|package)$/u.test(relationship.type) ? relationship : undefined;
    const partPath = objectSource?.targetMode === 'Internal' ? objectSource.resolvedTarget : undefined;
    const bytes = partPath ? context.entries.get(partPath) : undefined;
    const linked = firstChild(ole, 'link');
    const nativePicture = firstChild(ole, 'pic');
    const picture = nativePicture ?? alternateOlePicture(graphicData, ole, context);
    const fallback = picture ? parsePicture(picture, context) : undefined;
    let workbookAst;
    if (nativePicture && !linked && bytes && /\.xlsx$/iu.test(partPath) && /\/package$/u.test(objectSource.type)
        && attribute(ole, 'progId') === 'Excel.Sheet.12' && !optionalBoolean(attribute(ole, 'showAsIcon'))
        && ooxmlContentTypeForPart(context.packageModel.contentTypes, partPath) === 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
        && fallback?.mimeType === 'image/png' && fallback.pictureSources?.embedded && !fallback.pictureSources.vector
        && !fallback.pictureSources.link && !fallback.pictureSources.vectorLink
        && localReferenceCount(context, relationshipId) === 1 && localReferenceCount(context, fallback.relationshipId) === 1
        && context.packageModel.relationshipSets.flatMap(set => set.relationships.filter(r => r.resolvedTarget === partPath)).length === 1) {
      try { workbookAst = parseEmbeddedWorkbook(bytes); }
      catch { /* Unrecognized, malformed or oversized packages remain opaque attachments. */ }
    }
    return Object.freeze({
      type: 'embedded-object', ...common, ...(workbookAst ? { workbookAst } : {}),
      embeddedObject: Object.freeze(compact({
        kind: linked ? 'linked' : 'embedded',
        ...(workbookAst && !workbookAst.signed ? { editableWorkbook: true } : {}),
        name: attribute(ole, 'name'),
        programId: attribute(ole, 'progId'),
        shapeIdentifier: attribute(ole, 'spid'),
        showAsIcon: optionalBoolean(attribute(ole, 'showAsIcon')),
        automaticUpdate: linked ? optionalBoolean(attribute(linked, 'updateAutomatic')) : undefined,
        thumbnailWidth: optionalInteger(attribute(ole, 'imgW')),
        thumbnailHeight: optionalInteger(attribute(ole, 'imgH')),
        relationshipId, sourceRelationshipType: objectSource?.type,
        sourcePartPath: partPath,
        externalTarget: objectSource?.targetMode === 'External' ? objectSource.target : undefined,
        mimeType: partPath && ooxmlContentTypeForPart(context.packageModel.contentTypes, partPath),
        byteLength: bytes?.byteLength,
        fallback,
      })),
    });
  }
  const tableNamespace = strict ? 'http://purl.oclc.org/ooxml/drawingml/table' : 'http://schemas.openxmlformats.org/drawingml/2006/table';
  const tableNode = uri === tableNamespace || uri === 'http://schemas.openxmlformats.org/drawingml/2006/table'
    ? childrenIn(graphicData, 'tbl', drawingNamespace) : undefined;
  if (tableNode) {
    const table = parseTable(tableNode, context.theme, identity.id, context.relationshipMap, context.addResource, context);
    return Object.freeze({ type: 'table', ...common, ...table });
  }
  const model = elementChildren(graphicData).find(child => child.name.namespaceUri === pptxModel3dNamespace && child.name.localName === 'model3d');
  if (model && uri === pptxModel3dNamespace) {
    const native = describePptxModel3d(model, { entries: context.entries, relationshipMap: context.relationshipMap,
      contentTypes: context.packageModel.contentTypes, addResource: context.addResource, relationshipNamespace: node.name.namespaceUri === OOXML_NAMESPACE.strictPresentationml
        ? OOXML_NAMESPACE.strictRelationshipAttributes : OOXML_NAMESPACE.relationshipAttributes });
    return Object.freeze({ ...common, type: 'image', resourceId: native.raster?.resourceId, mimeType: native.raster?.mimeType });
  }
  const chartNamespace = strict ? OOXML_NAMESPACE.strictChart : OOXML_NAMESPACE.chart;
  const chartReference = uri === chartExtensionNamespace ? childrenIn(graphicData, 'chart', chartExtensionNamespace)
    : uri === chartNamespace || uri === OOXML_NAMESPACE.chart ? childrenIn(graphicData, 'chart', chartNamespace) : undefined;
  if (chartReference) {
    const relationshipId = relationshipAttribute(chartReference, 'id');
    const relationship = relationshipId ? context.relationshipMap.get(relationshipId) : undefined;
    const extended = uri === chartExtensionNamespace;
    const linked = extended && linkedPptxChartExtension(context.entries, context.packageModel, relationship);
    const partPath = extended ? linked?.partPath : relationship?.targetMode === 'Internal' ? relationship.resolvedTarget : undefined;
    const chart = !partPath || !context.entries.has(partPath) ? emptyChart()
      : linked ? { ...linked, ...readPptxChartStyleParts(context.entries, context.packageModel, partPath) }
      : parseChart(context.entries, partPath, context.packageModel, context.theme, context.chartWorkbooks);
    const overlay=chart.userShapes?.partPath;
    if(overlay){
      const source=rootElement(parseOoxmlXml(readArchiveText(context.entries,overlay),overlay));
      common.drawingExtensions=drawingParts(drawingPartSites(source,true),common.drawingExtensions,overlay);
    }
    return Object.freeze(compact({ type: 'chart', ...common, relationshipId, partPath, ...chart }));
  }
  const diagram = uri.endsWith('/diagram') ? parsePptxDiagram(graphicData, context,
    (tree, relationshipMap) => projectDiagramDrawing(tree, relationshipMap, context),node=>parseColorNode(node,context.theme).color) : undefined;
  if (uri===drawingNamespace) {
    const source=context.pictureMarkupSource?.(graphicData)??graphicData;
    const parts=drawingPartSites(source);
    common.drawingExtensions=drawingParts(parts,common.drawingExtensions);
  }
  const relationshipIds = allRelationshipAttributes(graphicData);
  return Object.freeze({
    type: uri.includes('diagram') ? 'diagram' : 'graphic',
    ...common,
    ...diagram,
    relationshipIds: Object.freeze(relationshipIds),
    text: elementText(graphicData).trim(),
  });
}

export function projectPptxDiagramDrawingMarkup(markup, context) {
  return projectPptxDiagramMarkup(markup, (tree, relationships) => projectDiagramDrawing(tree, relationships, context),node=>parseColorNode(node,context.theme).color);
}

function projectDiagramDrawing(tree, relationshipMap, context) {
  return elementChildren(tree).flatMap(child => parseShapeTreeNode(child, { ...context, relationshipMap, captureTextBody: undefined }));
}

function parseGroup(node, context) {
  const identity = parseIdentity(node, context);
  const primary=sourcePptxAlternative(node);
  const zoom=primary&&parsePptxZoom(primary);
  const groupProperties = firstChild(node, 'grpSpPr');
  const children = elementChildren(node).flatMap((child) => parseShapeTreeNode(child, context));
  const childTransform = firstDescendant(groupProperties, 'xfrm');
  const childOffset = firstChild(childTransform, 'chOff');
  const childExtent = firstChild(childTransform, 'chExt');
  return Object.freeze({
    type: 'group',
    ...identity,
    locks: parseDrawingLocks(node),
    ...parseTransform(node),
    ...projectPptxDrawingFormat(groupProperties, undefined, context, { group: true }),
    childBounds: Object.freeze({
      x: parsePptxCoordinate(attribute(childOffset, 'x')) ?? 0,
      y: parsePptxCoordinate(attribute(childOffset, 'y')) ?? 0,
      width: number(attribute(childExtent, 'cx'), 0),
      height: number(attribute(childExtent, 'cy'), 0),
    }),
    ...(zoom?{zoom}:{}),
    children: Object.freeze(zoom?attachSummaryItems(zoom,children):children),
  });
}

function parseConnector(node, context) {
  const identity = parseIdentity(node, context);
  const shapeProperties = firstChild(node, 'spPr');
  const nonVisual = firstDescendant(node, 'cNvCxnSpPr');
  const start = firstChild(nonVisual, 'stCxn');
  const end = firstChild(nonVisual, 'endCxn');
  const transform = parseTransform(node);
  return Object.freeze({
    type: 'connector',
    ...identity,
    locks: parseDrawingLocks(node),
    ...transform,
    geometry: readDrawingShapeGeometry(shapeProperties, transform.bounds.width, transform.bounds.height, 'line'),
    ...projectPptxDrawingFormat(shapeProperties, firstChild(node, 'style'), context, { picture: true }),
    startConnection: start ? Object.freeze({ shapeId: attribute(start, 'id') ?? '', index: integer(attribute(start, 'idx'), 0) }) : undefined,
    endConnection: end ? Object.freeze({ shapeId: attribute(end, 'id') ?? '', index: integer(attribute(end, 'idx'), 0) }) : undefined,
  });
}

function parseContentPart(node, context) {
  const relationshipId = relationshipAttribute(node, 'id');
  const relationship = relationshipId ? context.relationshipMap.get(relationshipId) : undefined;
  const partPath = relationship?.targetMode === 'Internal' ? relationship.resolvedTarget : undefined;
  const sourceIdentity = parseIdentity(node, context);
  const p14 = OOXML_NAMESPACE.powerpoint2010;
  const modern = name => elementChildren(node, name).find(child => child.name.namespaceUri === p14);
  const nonvisual = modern('nvContentPartPr');
  const extensions = modern('extLst');
  const contentPart = Object.freeze(compact({
    nonVisualId: attribute(firstChild(nonvisual, 'cNvPr'), 'id'),
    bwMode: node.attributes.find(item => item.name.namespaceUri === p14 && item.name.localName === 'bwMode')?.value,
    extensionUris: extensions && Object.freeze(elementChildren(extensions,'ext').filter(item =>
      item.name.namespaceUri === node.name.namespaceUri).map(item => attribute(item,'uri')).filter(Boolean)),
    relationshipType: relationship?.type,
    targetMode: relationship?.targetMode,
    contentType: partPath && ooxmlContentTypeForPart(context.packageModel.contentTypes, partPath),
  }));
  const identity = { ...sourceIdentity, ...parseTransform(node), contentPart,
    id: sourceIdentity.id || relationshipId || '', name: sourceIdentity.name || 'Content part' };
  if (partPath && context.entries.has(partPath)
    && ooxmlContentTypeForPart(context.packageModel.contentTypes, partPath) === 'application/inkml+xml') {
    let ink;
    try {
      const document=parseOoxmlXml(readArchiveText(context.entries, partPath),partPath);
      ink=parseInkMl(document,partPath);
      const syntax=rootElement(document);
      if(ink&&syntax)identity.drawingExtensions=drawingParts(inkContextSites(syntax),identity.drawingExtensions,partPath,syntax);
    } catch { /* Preserve unrenderable ink source in the package. */ }
    return Object.freeze(compact({ ...identity, type: 'ink', relationshipId, partPath, ink }));
  }
  return Object.freeze(compact({
    type: 'content-part',
    ...identity,
    relationshipId,
    partPath,
    externalSource: relationship?.targetMode === 'External' ? relationship.target : undefined,
  }));
}

function parseIdentity(node, context) {
  const container = DRAWING_LOCK_PATHS[node?.name?.localName]?.[0];
  const properties = container ? firstChild(firstChild(node, container), 'cNvPr') : firstDescendant(node, 'cNvPr');
  const drawing = node.name.namespaceUri === OOXML_NAMESPACE.strictPresentationml ? OOXML_NAMESPACE.strictDrawingml : OOXML_NAMESPACE.drawingml;
  return compact({
    id: attribute(properties, 'id') ?? '',
    diagramModelId: node.name.namespaceUri === diagramDrawingNamespace ? attribute(node, 'modelId') : undefined,
    name: attribute(properties, 'name') ?? '',
    title: attribute(properties, 'title'),
    description: attribute(properties, 'descr'),
    hidden: optionalBoolean(attribute(properties, 'hidden')),
    drawingExtensions: readDrawingExtensions(node, context.pictureMarkupSource,
      paint => projectPptxDrawingFormat(paint, undefined, context)),
    modificationId: readPptxDrawingModificationId(node, context.pictureMarkupSource),
    designMetadata:drawingDesign(context.pictureMarkupSource?.(node)??node),
    drawingCreationId: readPptxDrawingId(properties && (context.pictureMarkupSource?.(properties) ?? properties), drawing),
    decorative: readPptxDecorativeObject(properties, drawing),
    clickAction: parsePptxDrawingAction(elementChildren(properties, 'hlinkClick').find(node => node.name.namespaceUri === drawing), context),
    hoverAction: parsePptxDrawingAction(elementChildren(properties, 'hlinkHover').find(node => node.name.namespaceUri === drawing), context),
  });
}

const DRAWING_LOCK_PATHS = Object.freeze({
  sp: Object.freeze(['nvSpPr', 'cNvSpPr', 'spLocks']),
  pic: Object.freeze(['nvPicPr', 'cNvPicPr', 'picLocks']),
  graphicFrame: Object.freeze(['nvGraphicFramePr', 'cNvGraphicFramePr', 'graphicFrameLocks']),
  grpSp: Object.freeze(['nvGrpSpPr', 'cNvGrpSpPr', 'grpSpLocks']),
  cxnSp: Object.freeze(['nvCxnSpPr', 'cNvCxnSpPr', 'cxnSpLocks']),
});
const DRAWING_LOCK_ATTRIBUTES = Object.freeze([
  'noAdjustHandles', 'noChangeArrowheads', 'noChangeAspect', 'noChangeShapeType', 'noCrop',
  'noDrilldown', 'noEditPoints', 'noGrp', 'noMove', 'noResize', 'noRot', 'noSelect',
  'noTextEdit', 'noUngrp',
]);

function parseDrawingLocks(node) {
  const path = DRAWING_LOCK_PATHS[node?.name?.localName];
  const container = path ? firstChild(firstChild(node, path[0]), path[1]) : undefined;
  const locks = container ? firstChild(container, path[2]) : undefined;
  return Object.freeze(compact(Object.fromEntries(DRAWING_LOCK_ATTRIBUTES.map((name) => [
    name,
    optionalBoolean(attribute(locks, name)),
  ]))));
}

function drawingNvPr(node) {
  const container = DRAWING_LOCK_PATHS[node.name.localName]?.[0];
  if (!container) return;
  const ns = node.name.namespaceUri;
  const properties = elementChildren(node, container).find(child => child.name.namespaceUri === ns);
  return elementChildren(properties, 'nvPr').find(child => child.name.namespaceUri === ns);
}

// MS-PPTX §2.22. The extension refines the placeholder. Keep the original
// type and idx as the key for template matching, including unknown types.
function extendedPlaceholderType(placeholder) {
  const ns = placeholder.name.namespaceUri;
  const ext = 'http://schemas.microsoft.com/office/powerpoint/2023/02/main';
  const children = (node, localName, namespace) =>
    elementChildren(node, localName).filter(child => child.name.namespaceUri === namespace);
  const definitions = children(placeholder, 'extLst', ns)
    .flatMap(list => children(list, 'ext', ns))
    .flatMap(extension => children(extension, 'phTypeExt', ext));
  if (!definitions.length) return;
  const types = elementChildren(definitions[0]);
  const choices = elementChildren(types[0]);
  if (definitions.length !== 1 || types.length !== 1 || types[0].name.namespaceUri !== ext
      || types[0].name.localName !== 'type' || choices.length !== 1 || choices[0].name.namespaceUri !== ext
      || !['cameo', 'unknown'].includes(choices[0].name.localName) || elementChildren(choices[0]).length) {
    return { extensionIssue: 'invalid-placeholder-type' };
  }
  return { extendedType: choices[0].name.localName };
}

function parsePlaceholder(node, context) {
  const nvPr = drawingNvPr(node);
  const placeholder = elementChildren(nvPr, 'ph').find(child => child.name.namespaceUri === node.name.namespaceUri);
  if (!placeholder) return undefined;
  return Object.freeze(compact({
    ...extendedPlaceholderType(context.pictureMarkupSource?.(placeholder) ?? placeholder),
    type: attribute(placeholder, 'type') ?? 'obj',
    index: optionalInteger(attribute(placeholder, 'idx')),
    size: attribute(placeholder, 'sz'),
    orientation: attribute(placeholder, 'orient'),
    customPrompt: optionalBoolean(attribute(placeholder, 'hasCustomPrompt')),
  }));
}

function parseTransform(node) {
  const transform = firstChild(node, 'xfrm')
    ?? firstChild(firstChild(node, 'spPr') ?? firstChild(node, 'grpSpPr'), 'xfrm');
  if (!transform) return { bounds: DEFAULT_BOUNDS, rotation: 0, flipHorizontal: false, flipVertical: false, transformExplicit: false };
  const offset = firstChild(transform, 'off');
  const extent = firstChild(transform, 'ext');
  return {
    bounds: Object.freeze({
      x: parsePptxCoordinate(attribute(offset, 'x')) ?? 0,
      y: parsePptxCoordinate(attribute(offset, 'y')) ?? 0,
      width: number(attribute(extent, 'cx'), 0),
      height: number(attribute(extent, 'cy'), 0),
    }),
    rotation: angle(attribute(transform, 'rot')) ?? 0,
    flipHorizontal: boolean(attribute(transform, 'flipH'), false),
    flipVertical: boolean(attribute(transform, 'flipV'), false),
    transformExplicit: true,
  };
}

function parseFill(container, theme, context) {
  if (!container) return undefined;
  if (firstChild(container, 'noFill')) return Object.freeze({ kind: 'none' });
  const solid = firstChild(container, 'solidFill');
  if (solid) return Object.freeze({ kind: 'solid', ...parseTablePaintColor(elementChildren(solid)[0], theme, context?.tablePaint) });
  const gradient = firstChild(container, 'gradFill');
  if (gradient) {
    const path = firstChild(gradient, 'path');
    const linear = firstChild(gradient, 'lin');
    const stops = firstChild(gradient, 'gsLst');
    return Object.freeze({
      kind: 'gradient',
      rotateWithShape: boolean(attribute(gradient, 'rotWithShape'), true),
      flip: attribute(gradient, 'flip'),
      stops: Object.freeze(stops ? elementChildren(stops, 'gs').map((stop) => Object.freeze({
        position: percentage(attribute(stop, 'pos'), 0),
        ...parseTablePaintColor(elementChildren(stop)[0], theme, context?.tablePaint, true),
      })) : [Object.freeze({ position: 0, color: '#000000' }), Object.freeze({ position: 100, color: '#ffffff' })]),
      angle: linear ? angle(attribute(linear, 'ang') ?? '0') : undefined,
      scaled: linear ? boolean(attribute(linear, 'scaled'), true) : undefined,
      path: path ? Object.freeze({
        type: attribute(path, 'path') ?? 'shape', bounds: parseRelativeRectangle(firstChild(path, 'fillToRect'), 50),
      }) : undefined,
      tileBounds: parseRelativeRectangle(firstChild(gradient, 'tileRect')),
    });
  }
  const pattern = firstChild(container, 'pattFill');
  if (pattern) return Object.freeze({
    kind: 'pattern', preset: attribute(pattern, 'prst') ?? '',
    foreground: parseTablePaintColor(elementChildren(firstChild(pattern, 'fgClr'))[0], theme, context?.tablePaint),
    background: parseTablePaintColor(elementChildren(firstChild(pattern, 'bgClr'))[0], theme, context?.tablePaint),
  });
  const blip = firstChild(container, 'blipFill');
  if (blip) {
    const source = firstChild(blip, 'blip');
    const relationshipId = relationshipAttribute(source, 'embed') ?? relationshipAttribute(source, 'link');
    const relationship = context?.relationshipMap?.get(relationshipId);
    const partPath = relationship?.targetMode === 'Internal' ? relationship.resolvedTarget : undefined;
    const bytes = partPath ? context.entries.get(partPath) : undefined;
    const mime = partPath ? ooxmlContentTypeForPart(context.packageModel.contentTypes, partPath) ?? mimeTypeForPath(partPath) : undefined;
    const resourceId = bytes ? context.addResource(partPath, mime) : undefined;
    const size = bytes && mime ? pptxNaturalPictureSize(bytes, mime) : undefined;
    const tile = firstChild(blip, 'tile');
    const opacity = elementChildren(source,'alphaModFix').filter(item => item.name.namespaceUri === source.name.namespaceUri);
    return Object.freeze(compact({
      kind: 'image', relationshipId, resourceId, partPath, ...size,
      externalSource: relationship?.targetMode === 'External' ? relationship.target : undefined,
      mode: tile ? 'tile' : 'stretch',
      dpi: optionalInteger(attribute(blip, 'dpi')),
      rotateWithShape: optionalBoolean(attribute(blip, 'rotWithShape')),
      ...(context?.tablePaint ? compact({
        compression:attribute(source, 'cstate'),
        embeddedRelationshipId:relationshipAttribute(source, 'embed'),
        linkedRelationshipId:relationshipAttribute(source, 'link'),
        blipEffects: elementChildren(source).length ? Object.freeze(elementChildren(source).map(tablePaintMarkup)) : undefined,
      }) : {}),
      ...(!context?.tablePaint && opacity.length ? {
        transparency: round(100 - opacity.reduce((a,node)=>a * percentage(attribute(node,'amt'),100)/100,100)),
        ...(opacity.length > 1 ? {layeredOpacity:true} : {}),
      } : {}),
      sourceBounds: parseRelativeRectangle(firstChild(blip, 'srcRect')),
      stretchBounds: parseRelativeRectangle(firstChild(firstChild(blip, 'stretch'), 'fillRect')),
      tile: tile ? Object.freeze(compact({
        scaleX: percentage(attribute(tile, 'sx'), 100),
        scaleY: percentage(attribute(tile, 'sy'), 100),
        offsetX: number(attribute(tile, 'tx'), 0),
        offsetY: number(attribute(tile, 'ty'), 0),
        alignment: attribute(tile, 'algn'),
        flip: attribute(tile, 'flip'),
      })) : undefined,
    }));
  }
  if (firstChild(container, 'grpFill')) return Object.freeze({ kind: 'group' });
  return undefined;
}

function parseRelativeRectangle(node, fallback = 0) {
  if (!node) return undefined;
  return Object.freeze(Object.fromEntries(['l', 't', 'r', 'b'].map(field => [field, percentage(attribute(node, field), fallback)])));
}

function parseLine(shapeProperties, theme, localName = 'ln', context = undefined) {
  const line = firstChild(shapeProperties, localName);
  if (!line) return undefined;
  const dash = firstChild(line, 'prstDash');
  const customDash = firstChild(line, 'custDash');
  const join = elementChildren(line).find(child => ['round', 'bevel', 'miter'].includes(child.name.localName));
  return Object.freeze(compact({
    width: emuPoints(attribute(line, 'w')) ?? 0,
    // Cell borders keep their declared fields for the table style cascade.
    alignment: attribute(line, 'algn') ?? (context?.tablePaint ? undefined : 'ctr'),
    cap: attribute(line, 'cap'),
    compound: attribute(line, 'cmpd'),
    dash: attribute(dash, 'val'),
    dashPattern: customDash ? Object.freeze(elementChildren(customDash, 'ds').map(stop => Object.freeze({
      dash: percentage(attribute(stop, 'd'), 0),
      gap: percentage(attribute(stop, 'sp'), 0),
    }))) : undefined,
    join: join?.name.localName,
    miterLimit: join?.name.localName === 'miter' ? percentage(attribute(join, 'lim'), 800) : undefined,
    ...parseFill(line, theme, context),
    headEnd: parseLineEnd(firstChild(line, 'headEnd')),
    tailEnd: parseLineEnd(firstChild(line, 'tailEnd')),
  }));
}

function parseLineEnd(node) {
  if (!node) return undefined;
  return Object.freeze({ type: attribute(node, 'type') ?? 'none',
    width: attribute(node, 'w') ?? 'med', length: attribute(node, 'len') ?? 'med' });
}

function readObject3d(properties, theme, owner) {
  const effectRef = firstChild(firstChild(owner,'style'),'effectRef');
  const styleIndex = integer(attribute(effectRef,'idx'),0);
  const nativeScene = firstChild(properties, 'scene3d');
  const nativeFormat = firstChild(properties, 'sp3d');
  return compact({
    appearance3d: parseDrawing3d(properties, theme, styleIndex),
    drawing3dMarkup: properties && (nativeScene || nativeFormat || styleIndex) ? Object.freeze(compact({
      scene: nativeScene && freezePptxTextMarkup(sourcePptxDrawing3dMarkup(nativeScene)),
      format: nativeFormat && freezePptxTextMarkup(sourcePptxDrawing3dMarkup(nativeFormat)),
      ...(styleIndex ? { styleIndex } : {}),
    })) : undefined,
  });
}

export function parseDrawing3d(properties, theme, styleIndex = 0) {
  const inherited = styleIndex ? theme?.effectStyles?.[styleIndex-1]?.appearance3d : undefined;
  const nativeScene = firstChild(properties,'scene3d');
  const nativeFormat = firstChild(properties,'sp3d');
  if (!nativeScene && !nativeFormat) return inherited;

  const rotation = target => {
    const node = firstChild(target,'rot');
    return node && Object.freeze(compact({
      latitude:angle(attribute(node,'lat')), longitude:angle(attribute(node,'lon')), revolution:angle(attribute(node,'rev')),
    }));
  };
  const camera = firstChild(nativeScene,'camera');
  const light = firstChild(nativeScene,'lightRig');
  const plane = firstChild(nativeScene,'backdrop');
  const tuple = (item, keys) => item && Object.freeze(compact(Object.fromEntries(keys.map(key => [
    key,optionalNumber(attribute(item,key)),
  ]))));
  const bevel = node => node && Object.freeze(compact({
    preset:attribute(node,'prst') ?? 'circle',
    width:emuPoints(attribute(node,'w')) ?? 6, height:emuPoints(attribute(node,'h')) ?? 6,
  }));
  const paint = name => {
    const node = firstChild(nativeFormat,name);
    return node && Object.freeze(parseColorNode(elementChildren(node).find(isColorNode),theme));
  };
  const scene = nativeScene ? Object.freeze(compact({
    camera:camera && Object.freeze(compact({
      preset:attribute(camera,'prst'), fieldOfView:angle(attribute(camera,'fov')),
      zoom:percentage(attribute(camera,'zoom'),100), rotation:rotation(camera),
    })),
    light:light && Object.freeze(compact({
      rig:attribute(light,'rig'), direction:attribute(light,'dir'), rotation:rotation(light),
    })),
    backdrop:plane && Object.freeze(compact({
      anchor:tuple(firstChild(plane,'anchor'),['x','y','z']),
      normal:tuple(firstChild(plane,'norm'),['dx','dy','dz']),
      up:tuple(firstChild(plane,'up'),['dx','dy','dz']),
    })),
  })) : inherited?.scene;
  const format = nativeFormat ? Object.freeze(compact({
    depth:emuPoints(attribute(nativeFormat,'z')) ?? 0,
    extrusion:emuPoints(attribute(nativeFormat,'extrusionH')) ?? 0,
    contourWidth:emuPoints(attribute(nativeFormat,'contourW')) ?? 0,
    material:attribute(nativeFormat,'prstMaterial') ?? 'warmMatte',
    bevelTop:bevel(firstChild(nativeFormat,'bevelT')), bevelBottom:bevel(firstChild(nativeFormat,'bevelB')),
    extrusionColor:paint('extrusionClr'), contourColor:paint('contourClr'),
  })) : inherited?.format;
  return Object.freeze(compact({ scene,format }));
}

function parseEffects(shapeProperties, theme) {
  const list = firstChild(shapeProperties, 'effectLst');
  if (!list) return Object.freeze([]);
  return Object.freeze(elementChildren(list).map((effect) => Object.freeze(compact({
    type: effect.name.localName,
    radius: emuPoints(attribute(effect, ['softEdge','glow','blur'].includes(effect.name.localName) ? 'rad' : 'blurRad'))
      ?? (effect.name.localName === 'blur' ? 0 : undefined),
    grow: effect.name.localName === 'blur' ? boolean(attribute(effect, 'grow'), true) : undefined,
    distance: emuPoints(attribute(effect, 'dist')),
    direction: angle(attribute(effect, 'dir')),
    ...(effect.name.localName === 'reflection' ? {
      fadeDirection:angle(attribute(effect,'fadeDir')),
      startOpacity:percentage(attribute(effect,'stA'),100), endOpacity:percentage(attribute(effect,'endA'),0),
      startPosition:percentage(attribute(effect,'stPos'),0), endPosition:percentage(attribute(effect,'endPos'),100),
      scaleX:percentage(attribute(effect,'sx'),100), scaleY:percentage(attribute(effect,'sy'),100),
    } : {}),
    ...parseColorNode(elementChildren(effect).find(isColorNode), theme),
  }))));
}

export { parseColorNode as parsePptxColorNode };

function parseColorNode(node, theme) {
  if (!node) return {};
  let raw;
  switch (node.name.localName) {
    case 'srgbClr': raw = normalizeHex(attribute(node, 'val')); break;
    case 'schemeClr': {
      const scheme = attribute(node, 'val');
      raw = scheme === 'phClr' ? theme?.placeholderColor?.color
        : theme?.colors?.[(theme?.colorMap ?? PPTX_STANDARD_COLOR_MAP)[scheme] ?? scheme];
      break;
    }
    case 'sysClr': raw = normalizeHex(attribute(node, 'lastClr')) ?? normalizeHex(attribute(node, 'val')); break;
    case 'prstClr': raw = presetColor(attribute(node, 'val')); break;
    case 'scrgbClr': raw = rgbFromScRgb(node); break;
    case 'hslClr': raw = rgbFromHsl(node); break;
    default: raw = undefined;
  }
  const parentTransparency = attribute(node, 'val') === 'phClr' ? theme?.placeholderColor?.transparency : undefined;
  const alpha = parentTransparency === undefined ? parseAlpha(node)
    : (parseAlpha(node) ?? 100) * (100 - parentTransparency) / 100;
  const transforms = elementChildren(node).flatMap(transform => {
    const type = transform.name.localName;
    return transform.name.namespaceUri === node.name.namespaceUri && ['tint', 'shade', 'lum', 'lumMod', 'lumOff'].includes(type)
      ? [Object.freeze({ type, amount: percentage(attribute(transform, 'val'), 0) / 100 })] : [];
  });
  const scheme = node.name.localName === 'schemeClr' ? attribute(node, 'val') : undefined;
  return compact({
    color: applyColorTransforms(raw, transforms),
    scheme,
    ...(scheme && transforms.length ? { schemeTransforms: Object.freeze(transforms) } : {}),
    transparency: alpha === undefined ? undefined : round(100 - alpha),
  });
}

function parseTablePaintColor(node, theme, rich, alwaysRecord) {
  const result = parseColorNode(node, theme);
  if (!node || !rich) return result;
  if (!alwaysRecord && node.name.localName === 'srgbClr' && !elementChildren(node).length) return result;
  return Object.freeze({ ...result, colorSource:tablePaintMarkup(node) });
}

/** Theme changes resolve authored scheme references again without altering their native values. */
function schemeBase(theme, scheme) {
  return theme?.colors?.[(theme?.colorMap ?? PPTX_STANDARD_COLOR_MAP)[scheme] ?? scheme];
}

export function projectPptxSchemeColors(value, theme, placeholder = undefined) {
  if (!value || typeof value !== 'object') return value;
  if (Array.isArray(value)) {
    const next = value.map(item => projectPptxSchemeColors(item, theme, placeholder));
    return next.some((item, index) => item !== value[index]) ? Object.freeze(next) : value;
  }
  if (Object.getPrototypeOf(value) !== Object.prototype) return value;
  const next = {};
  let changed = false;
  const references = value.styleInheritance?.colorReferences ?? value.colorReferences;
  for (const [key, child] of Object.entries(value)) {
    const binding = references?.[key];
    const base = binding?.role ? schemeBase(theme, binding.role) : undefined;
    const inherited = base ? applyColorTransforms(base, binding.transforms ?? []) : placeholder;
    next[key] = projectPptxSchemeColors(child, theme, inherited);
    changed ||= next[key] !== child;
  }
  const scheme = value.scheme;
  if (typeof scheme === 'string') {
    const base = scheme === 'phClr' ? placeholder : schemeBase(theme, scheme);
    if (base) {
      next.color = applyColorTransforms(base, value.schemeTransforms ?? []);
      changed ||= next.color !== value.color;
    }
  }
  return changed ? Object.freeze(next) : value;
}


function parseAlpha(node) {
  let alpha;
  for (const transform of elementChildren(node)) {
    if (transform.name.namespaceUri !== node.name.namespaceUri) continue;
    const type = transform.name.localName;
    const amount = percentage(attribute(transform,'val'),type==='alphaOff'?0:100);
    if (type === 'alpha') alpha = amount;
    else if (type === 'alphaMod') alpha = (alpha ?? 100) * amount / 100;
    else if (type === 'alphaOff') alpha = (alpha ?? 100) + amount;
    else continue;
    alpha = Math.max(0,Math.min(100,alpha));
  }
  return alpha;
}

function applyColorTransforms(color, transforms) {
  if (!color) return undefined;
  let [red, green, blue] = hexChannels(color);
  for (const { type, amount } of transforms) {
    if (type === 'tint') {
      red += (255 - red) * amount; green += (255 - green) * amount; blue += (255 - blue) * amount;
    } else if (type === 'shade') {
      red *= amount; green *= amount; blue *= amount;
    } else if (type === 'lum' || type === 'lumMod' || type === 'lumOff') {
      // At constant hue and saturation the chroma is proportional to
      // min(L,1-L). Apply DrawingML luminance transforms in author order.
      const l = (Math.min(red,green,blue) + Math.max(red,green,blue)) / 2;
      const next = Math.max(0,Math.min(255,type==='lum' ? amount*255 : type==='lumMod' ? l*amount : l+255*amount));
      const span = Math.min(l,255-l);
      const factor = span > 0 ? Math.min(next,255-next) / span : 0;
      red=next+(red-l)*factor; green=next+(green-l)*factor; blue=next+(blue-l)*factor;
    }
  }
  return `#${[red, green, blue].map((channel) => Math.round(Math.max(0, Math.min(255, channel))).toString(16).padStart(2, '0')).join('').toUpperCase()}`;
}

function parseParagraph(paragraph, theme, index, relationshipMap, addResource, inherited = [], sourceContext) {
  const properties = firstChild(paragraph, 'pPr');
  const cascades = [properties, ...inherited];
  const value = name => cascades.map(node => attribute(node, name)).find(item => item !== undefined);
  const childProperty = name => cascades.map(node => firstChild(node, name)).find(Boolean);
  // The direct paragraph is followed by a level and a fallback for each layer.
  // An absent layout style may not promote the master into the layout slot.
  const layers = ['textBody', 'layout', 'master', 'masterStyle', 'presentation'];
  // buFontTx explicitly resumes following text, even over a level whose
  // marker has its own symbol font. The bullet kind cascades independently.
  const markerStyle=cascades.find(node=>firstChild(node,'buFont')||firstChild(node,'buFontTx'));
  const markerFamily=attribute(firstChild(markerStyle,'buFont'),'typeface');
  const runDefaults = cascades.flatMap((parent, offset) => {
    const node = firstChild(parent, 'defRPr');
    if (!node) return [];
    const source = !offset ? 'paragraph' : layers[Math.floor((offset - 1) / 2)]
      + (offset % 2 ? '.level' + (integer(attribute(properties, 'lvl'), 0) + 1) : '.default');
    return [{ style: parseTextCharacterProperties(node, theme, relationshipMap, sourceContext), source }];
  });
  const defaults = runDefaults.length ? pptxTextCascade(runDefaults.reverse(), theme?.fonts) : undefined;
  const runs = [];
  let mathOrdinal = 0;
  for (const child of elementChildren(paragraph)) {
    if (child.name.localName === 'r' || child.name.localName === 'fld') runs.push(parseRun(child, theme, runs.length, relationshipMap, sourceContext));
    else if (child.name.localName === 'br') runs.push(Object.freeze({
      ...(firstChild(child,'rPr')?parseTextCharacterProperties(firstChild(child,'rPr'),theme,relationshipMap,sourceContext):{}),
      id: `break:${runs.length}`, text: '\n', break: true,
    }));
    else {
      const equation = pptxOfficeMathRoot(child);
      if (!equation) continue;
      const ordinal = mathOrdinal++;
      const id = `paragraph:${index}:math:${ordinal}`;
      const text = officeMathLinearSource(equation) ?? elementText(equation);
      runs.push(Object.freeze({ id, text, math: Object.freeze({
        id, ordinal, display: equation.name.localName === 'oMathPara' ? 'block' : 'inline', ast: projectPptxOfficeMath(equation),
      }) }));
    }
  }
  const text = runs.map(({ text }) => text).join('');
  return Object.freeze(compact({
    id: `paragraph:${index}`,
    text,
    runs: Object.freeze(runs),
    alignment: normalizedEnum(value('algn'), {
      l: 'left', ctr: 'center', r: 'right', just: 'justify', justLow: 'justify-low', dist: 'distributed', thaiDist: 'thai-distributed',
    }) ?? 'left',
    level: integer(attribute(properties, 'lvl'), 0),
    marginLeft: emuPoints(value('marL')),
    marginRight: emuPoints(value('marR')),
    indent: emuPoints(value('indent')),
    defaultTabSize: emuPoints(value('defTabSz')),
    rightToLeft: optionalBoolean(value('rtl')),
    fontAlignment: attribute(properties, 'fontAlgn'),
    eastAsianLineBreak: optionalBoolean(value('eaLnBrk')),
    latinLineBreak: optionalBoolean(value('latinLnBrk')),
    hangingPunctuation: optionalBoolean(value('hangingPunct')),
    tabStops: parseTabStops(childProperty('tabLst')),
    defaultRunProperties: defaults?.values,
    defaultRunSources: inherited.length > 2 || defaults?.values.fontRoles &&
      Object.entries(defaults.sources).some(([key, source]) => key.startsWith('fontRoles.') && source !== 'paragraph')
      ? defaults?.sources : undefined,
    endParagraphRunProperties: firstChild(paragraph, 'endParaRPr')
      ? parseTextCharacterProperties(firstChild(paragraph, 'endParaRPr'), theme, relationshipMap, sourceContext)
      : undefined,
    bullet: cascades.map(node => parseBullet(node, relationshipMap, addResource)).find(Boolean),
    bulletFont:markerFamily,
    bulletFontInherited:markerFamily&&markerStyle!==properties?true:undefined,
    bulletFontFollowsText:properties&&firstChild(properties,'buFontTx')?true:undefined,
    lineSpacing: parseTextSpacing(childProperty('lnSpc')),
    spaceBefore: parseTextSpacing(childProperty('spcBef')),
    spaceAfter: parseTextSpacing(childProperty('spcAft')),
  }));
}

function parseTabStops(tabList) {
  if (!tabList) return undefined;
  return Object.freeze(elementChildren(tabList, 'tab').map((tab) => Object.freeze(compact({
    position: emuPoints(attribute(tab, 'pos')),
    alignment: normalizedEnum(attribute(tab, 'algn'), {
      l: 'left', ctr: 'center', r: 'right', dec: 'decimal',
    }),
  }))));
}

function parseRun(run, theme, index, relationshipMap, sourceContext) {
  const properties = firstChild(run, 'rPr');
  const text = firstChild(run, 't') ? elementText(firstChild(run, 't')) : elementText(run);
  return Object.freeze(compact({
    id: attribute(run, 'id') ?? `run:${index}`,
    text,
    fieldType: run.name.localName === 'fld' ? attribute(run, 'type') : undefined,
    fieldId: run.name.localName === 'fld' ? attribute(run, 'id') : undefined,
    ...parseTextCharacterProperties(properties, theme, relationshipMap, sourceContext),
  }));
}

function parseTextCharacterProperties(properties, theme, relationshipMap, sourceContext) {
  const fill = parseFill(properties, theme, sourceContext);
  const highlight = parseColorNode(elementChildren(firstChild(properties, 'highlight'))[0], theme);
  const actionContext = { ...sourceContext, relationshipMap };
  const clickAction = parsePptxDrawingAction(firstChild(properties, 'hlinkClick'), actionContext);
  const hoverAction = parsePptxDrawingAction(firstChild(properties, 'hlinkMouseOver'), actionContext);
  const fontRoles = compact({
    latin: attribute(firstChild(properties, 'latin'), 'typeface'),
    eastAsian: attribute(firstChild(properties, 'ea'), 'typeface'),
    complexScript: attribute(firstChild(properties, 'cs'), 'typeface'),
    symbol: attribute(firstChild(properties, 'sym'), 'typeface'),
  });
  const fontFamily = fontRoles.latin ?? fontRoles.eastAsian ?? fontRoles.complexScript;
  const direction = firstChild(properties, 'rtl');
  return Object.freeze(compact({
    language: attribute(properties, 'lang'),
    alternativeLanguage: attribute(properties, 'altLang'),
    noProof: optionalBoolean(attribute(properties, 'noProof')),
    rightToLeft: direction ? boolean(attribute(direction, 'val'), true) : undefined,
    fontFamily,
    fontRoles: Object.keys(fontRoles).length ? Object.freeze(fontRoles) : undefined,
    resolvedFontFamily: theme?.fonts?.[THEME_FONT_KEYS[fontFamily]] || undefined,
    fontSize: hundredthPoints(attribute(properties, 'sz')),
    bold: optionalBoolean(attribute(properties, 'b')),
    italic: optionalBoolean(attribute(properties, 'i')),
    underline: normalizedEnum(attribute(properties, 'u'), { none: 'none', sng: 'single', dbl: 'double', heavy: 'heavy' }),
    strike: attribute(properties, 'strike'),
    baseline: optionalNumber(attribute(properties, 'baseline')) === undefined ? undefined : optionalNumber(attribute(properties, 'baseline')) / 1000,
    capitalization: attribute(properties, 'cap'),
    spacing: hundredthPoints(attribute(properties, 'spc')),
    kerning: hundredthPoints(attribute(properties, 'kern')),
    color: fill?.color,
    transparency: fill?.transparency,
    textPaint: fill,
    textOutline: parseLine(properties, theme),
    textEffects: firstChild(properties, 'effectLst') ? parseEffects(properties, theme) : undefined,
    highlight: highlight.color,
    hyperlink: clickAction?.kind === 'external' || clickAction?.kind === 'slide' ? Object.freeze({
      kind: clickAction.kind === 'slide' ? 'internal' : 'external',
      relationshipId: clickAction.relationshipId,
      target: clickAction.target,
    }) : undefined,
    action: clickAction?.rawAction,
    tooltip: clickAction?.tooltip,
    clickAction,
    hoverAction,
  }));
}

function parseBullet(properties, relationshipMap, addResource) {
  if (!properties) return undefined;
  if (firstChild(properties, 'buNone')) return Object.freeze({ kind: 'none' });
  const character = firstChild(properties, 'buChar');
  if (character) return Object.freeze({ kind: 'character', character: attribute(character, 'char') ?? '•' });
  const automatic = firstChild(properties, 'buAutoNum');
  if (automatic) return Object.freeze(compact({ kind: 'number', type: attribute(automatic, 'type') ?? '',
    startAt: integer(attribute(automatic, 'startAt'), 1), explicitStart: optionalInteger(attribute(automatic, 'startAt')) }));
  const picture = firstChild(properties, 'buBlip');
  if (picture) {
    const relationshipId = relationshipAttribute(firstDescendant(picture, 'blip'), 'embed');
    const relationship = relationshipId ? relationshipMap.get(relationshipId) : undefined;
    const resourceId = relationship?.targetMode === 'Internal' && relationship.resolvedTarget
      ? addResource(relationship.resolvedTarget)
      : undefined;
    return Object.freeze(compact({
      kind: 'picture', relationshipId, resourceId,
      mimeType: resourceId ? mimeTypeForPath(resourceId) : undefined,
      externalSource: relationship?.targetMode === 'External' ? relationship.target : undefined,
    }));
  }
  return undefined;
}

function parseTextSpacing(node) {
  if (!node) return undefined;
  const points = firstChild(node, 'spcPts');
  const percentNode = firstChild(node, 'spcPct');
  if (points) return Object.freeze({ kind: 'points', value: hundredthPoints(attribute(points, 'val')) ?? 0 });
  if (percentNode) return Object.freeze({ kind: 'percent', value: number(attribute(percentNode, 'val'), 0) / 1000 });
  return undefined;
}

function parseTable(table, theme, shapeId, relationshipMap, addResource, sourceContext) {
  const properties = firstChild(table, 'tblPr');
  const tableTheme = tableReferenceTheme(theme);
  const tableContext = { ...sourceContext, tablePaint:true };
  const inlineStyle = firstChild(properties, 'tableStyle');
  const grid = firstChild(table, 'tblGrid');
  const columns = elementChildren(grid, 'gridCol').map((column, index) => Object.freeze(compact({
    id: `${shapeId}:column:${index}`, index, width: number(attribute(column, 'w'), 0),
    ...readPptxTableTrack(column, 'column'),
  })));
  const rows = elementChildren(table, 'tr').map((row, rowIndex) => Object.freeze(compact({
    id: `${shapeId}:row:${rowIndex}`,
    index: rowIndex,
    height: number(attribute(row, 'h'), 0),
    ...readPptxTableTrack(row, 'row'),
    cells: Object.freeze(elementChildren(row, 'tc').map((cell, columnIndex) => {
      const textBody = parsePptxTextBody(firstChild(cell, 'txBody'), theme, relationshipMap, addResource, sourceContext);
      const cellProperties = firstChild(cell, 'tcPr');
      const borders = Object.fromEntries(Object.entries(PPTX_TABLE_CELL_LINES).flatMap(([side, localName]) => {
        const line = parseLine(cellProperties, tableTheme, localName, tableContext);
        return line ? [[side, line]] : [];
      }));
      return Object.freeze(compact({
        id: `${shapeId}:cell:${rowIndex}:${columnIndex}`,
        row: rowIndex,
        column: columnIndex,
        text: textBody.text,
        textBody,
        rowSpan: integer(attribute(cell, 'rowSpan'), 1),
        columnSpan: integer(attribute(cell, 'gridSpan'), 1),
        horizontalMerge: optionalBoolean(attribute(cell, 'hMerge')),
        verticalMerge: optionalBoolean(attribute(cell, 'vMerge')),
        marginLeft: emuPoints(attribute(cellProperties, 'marL')),
        marginRight: emuPoints(attribute(cellProperties, 'marR')),
        marginTop: emuPoints(attribute(cellProperties, 'marT')),
        marginBottom: emuPoints(attribute(cellProperties, 'marB')),
        verticalAlignment: normalizedEnum(attribute(cellProperties, 'anchor'), {
          t: 'top', ctr: 'middle', b: 'bottom', just: 'justified', dist: 'distributed',
        }),
        textDirection: normalizedEnum(attribute(cellProperties, 'vert'), {
          horz: 'horizontal', vert: 'vertical', vert270: 'vertical270', eaVert: 'eastAsianVertical',
          mongolianVert: 'mongolianVertical', wordArtVert: 'wordArtVertical', wordArtVertRtl: 'wordArtVerticalRtl',
        }),
        fill: parseFill(cellProperties, tableTheme, tableContext),
        borders: Object.keys(borders).length ? Object.freeze(borders) : undefined,
      }));
    })),
  })));
  return {
    rows: Object.freeze(rows),
    columns: Object.freeze(columns),
    styleId: elementText(firstChild(properties, 'tableStyleId')).trim() || undefined,
    inlineTableStyle: inlineStyle ? parseTableStyleRegions(inlineStyle, theme, tableContext) : undefined,
    ...compact({
      tableFill: parseFill(properties, tableTheme, tableContext),
      tableEffects: firstChild(properties, 'effectLst') ? parseEffects(properties, tableTheme) : undefined,
      tableEffectGraph: tablePaintMarkup(firstChild(properties, 'effectDag')),
    }),
    firstRow: boolean(attribute(properties, 'firstRow'), false),
    firstColumn: boolean(attribute(properties, 'firstCol'), false),
    lastRow: boolean(attribute(properties, 'lastRow'), false),
    lastColumn: boolean(attribute(properties, 'lastCol'), false),
    bandedRows: boolean(attribute(properties, 'bandRow'), false),
    bandedColumns: boolean(attribute(properties, 'bandCol'), false),
    rightToLeft: boolean(attribute(properties, 'rtl'), false),
  };
}

function parseChart(entries, partPath, packageModel, theme, chartWorkbooks) {
  const document = parseOoxmlXml(readArchiveText(entries, partPath), partPath);
  const root = rootElement(document);
  const styles = packageModel ? readPptxChartStyleParts(entries, packageModel, partPath) : {};
  if (root?.name.namespaceUri === chartExtensionNamespace) return emptyChart();
  const plotArea = firstDescendant(root, 'plotArea');
  const plotsSource = elementChildren(plotArea).filter(({ name }) => /Chart$/u.test(name.localName));
  const chartNode = plotsSource[0];
  const chartType = chartTypeName(chartNode?.name.localName);
  const workbook = chartWorkbook(root, packageModel ? pptxRelationshipsFor(packageModel, partPath) : []);
  const seriesFor = (plot) => Object.freeze(pptxChartSeriesNodes(plot).map((seriesNode, index) => {
    const sources = readPptxChartSeriesSources(seriesNode, plot.name.namespaceUri);
    const labelExtensions = readPptxSeriesLabels(seriesNode,plot.name.namespaceUri);
    return Object.freeze({
    index: integer(attribute(firstChild(seriesNode, 'idx'), 'val'), index),
    order: integer(attribute(firstChild(seriesNode, 'order'), 'val'), index),
    name: chartText(firstChild(seriesNode, 'tx')),
    categories: Object.freeze(chartValues(firstChild(seriesNode,'cat') ?? firstChild(seriesNode,'xVal')).map(String)),
    values: Object.freeze(chartValues(firstChild(seriesNode,'val') ?? firstChild(seriesNode,'yVal')).map(value=>numericOrText(value))),
    ...(firstChild(seriesNode,'xVal') ? { xValues:Object.freeze(chartValues(firstChild(seriesNode,'xVal')).map(value=>numericOrText(value))) } : {}),
    bubbleSizes: Object.freeze(chartValues(firstChild(seriesNode, 'bubbleSize')).map((value) => numericOrText(value))),
    nameFormula: sources.name?.formula?.trim() || undefined,
    categoryFormula: (sources.categories ?? sources.xValues)?.formula?.trim() || undefined,
    valueFormula: (sources.values ?? sources.yValues)?.formula?.trim() || undefined,
    ...(sources.bubbleSizes?.formula ? { bubbleFormula: sources.bubbleSizes.formula.trim() } : {}),
    sources, ...(labelExtensions ? {labelExtensions} : {}),
    });
  }));
  const series = seriesFor(chartNode);
  const chartFields = bindChartPivotFields(Object.freeze(scanChartExtensions(root).map(item=>item.field)),
    workbook?.kind==='embedded' ? entries.get(workbook.partPath) : undefined);
  const plots = plotsSource.map((plot, index) => {
    const list = index === 0 ? series : seriesFor(plot);
    const editableValues = plotsSource.length > 1 && plot.name.namespaceUri === plotArea.name.namespaceUri
      && list.length && !pptxChartFilterIssue(plot) && !pptxFilteredSeriesIndices(plot)?.length
      && new Set(list.map(item=>item.index)).size === list.length
      && list.every(item=>{
        const cache = item.sources.values?.cache;
        const points = cache?.levels[0];
        return item.sources.values?.kind === 'numLit' && cache?.kind==='numLit' && cache.count===item.values.length
          && points?.length && cache.levels.length===1 && new Set(points.map(point=>point.index)).size===points.length
          && points.every(point=>Number.isFinite(item.values[point.index]) && Number(point.value)===item.values[point.index]);
      });
    return Object.freeze({
      type: chartTypeName(plot.name.localName),
      ...(attribute(firstChild(plot,'barDir'),'val') === 'bar' ? { direction:'bar' } : {}),
      axisIds: Object.freeze(elementChildren(plot, 'axId').map(node => attribute(node, 'val')).filter(Boolean)),
      series: list, ...(editableValues ? {editableValues:true} : {}),
    });
  });
  const axes = readPptxChartAxes(plotArea);
  const userShapes = packageModel && root && readPptxChartUserShapes(entries, packageModel, partPath, root);
  const titleNode = firstChild(firstChild(root, 'chart'), 'title');
  const titleFormula = elementText(firstDescendant(firstChild(firstChild(titleNode, 'tx'), 'strRef'), 'f')).trim() || undefined;
  const compatibility = packageModel && readPptxTransitionalChartProperties(entries, packageModel, partPath, root);
  const editableWorkbook = workbook?.kind === 'embedded' && /\.xlsx$/iu.test(workbook.partPath) && entries.has(workbook.partPath)
    && series.every(item => item.categoryFormula && item.valueFormula && [item.nameFormula, item.categoryFormula, item.valueFormula, item.bubbleFormula]
      .filter(Boolean).every(formula => {
        const range = sheetRange(formula);
        return range?.sheet && (range.end.row === range.start.row || range.end.column === range.start.column);
      }));
  let workbookAst;
  if (editableWorkbook) {
    try {
      workbookAst = chartWorkbooks?.get(workbook.partPath);
      if (!workbookAst) {
        workbookAst = parseEmbeddedWorkbook(entries.get(workbook.partPath));
        chartWorkbooks?.set(workbook.partPath, workbookAst);
      }
    }
    catch { /* A broken or unsupported child must not prevent viewing the chart cache. */ }
  }
  const chartAppearance = readPptxChartAppearance(root,plotArea,node => parseColorNode(node,theme));
  const filterIssue = plotsSource.length === 1 ? chartAppearance?.filterIssue ?? pptxChartFilterIssue(chartNode) : undefined;
  const filterable = !chartAppearance && plotsSource.length === 1 && canFilterPptxChartSeries(chartNode);
  const hiddenSeries = !chartAppearance && plotsSource.length === 1 && pptxFilteredSeriesIndices(chartNode);
  // Combined plots and the other chart families have no column/line editor.
  // Capture their native series colors separately, keyed by the stable c:idx.
  const paints = {};
  if (!chartAppearance) for (const plot of plotsSource) {
    for (const [position,ser] of pptxChartSeriesNodes(plot).entries()) {
      const properties = firstChild(ser,'spPr');
      const solid = firstChild(properties,'solidFill') ?? firstChild(firstChild(properties,'ln'),'solidFill');
      const color = parseColorNode(elementChildren(solid)[0],theme);
      const index = integer(attribute(firstChild(ser,'idx'),'val'),position);
      if (color.color || color.scheme) paints[index] = Object.freeze(color);
    }
  }
  return Object.freeze({
    chartType,
    plotOptions: readNativePlotOptions(chartNode),
    ...(chartFields.length ? { chartFields } : {}),
    displayBlanksAs: attribute(firstChild(firstChild(root, 'chart'), 'dispBlanksAs'), 'val'),
    ...(plots[0]?.direction === 'bar' ? { direction:'bar' } : {}),
    ...(workbookAst ? { workbookAst } : {}),
    chartAppearance,
    ...(!chartAppearance && (filterable || hiddenSeries?.length || filterIssue) ? { seriesFilter:Object.freeze({
      ...(filterIssue ? {filterIssue} : {}),
      canFilterSeries:filterable, ...(hiddenSeries?.length ? { hiddenSeries:Object.freeze(hiddenSeries) } : {}),
    }) } : {}),
    ...(Object.keys(paints).length ? { seriesPaints:Object.freeze(paints) } : {}),
    ...styles,
    ...(compatibility ? { compatibility } : {}),
    ...(axes.length ? { axes } : {}),
    ...(userShapes ? { userShapes } : {}),
    ...(plots.length > 1 ? { plots: Object.freeze(plots) } :
      plots[0]?.axisIds.length ? { plotAxisIds: plots[0].axisIds } : {}),
    canChangeChartType: !filterIssue && Boolean(editablePptxPlotType(plotArea)),
    title: chartText(titleNode),
    ...(titleFormula ? { titleFormula } : {}),
    ...(workbook ? { sourceWorkbook: workbook } : {}),
    editableData: !filterIssue && plots.length === 1 && (!workbook || !!workbookAst && !workbookAst.signed)
      && ['bar', 'bar-3d', 'line', 'line-3d', 'pie', 'pie-3d', 'doughnut', 'area', 'area-3d', 'radar', 'stock', 'surface', 'surface-3d', 'of-pie', 'scatter', 'bubble'].includes(chartType),
    series,
  });
}

function emptyChart() {
  return Object.freeze({ chartType: 'unknown', title: '', series: Object.freeze([]) });
}

function chartText(node) {
  if (!node) return '';
  const values = elementDescendants(node, 'v').map(elementText).filter(Boolean);
  return values[0] ?? elementDescendants(node, 't').map(elementText).join('');
}

function readNativePlotOptions(plot) {
  const value = name => attribute(firstChild(plot, name), 'val');
  const options = {};
  for (const key of ['grouping', 'radarStyle']) if (value(key)) options[key] = value(key);
  const marker = firstChild(firstChild(plot, 'ser'), 'marker');
  if (plot?.name.localName === 'lineChart' && marker) options.marker = attribute(firstChild(marker, 'symbol'), 'val');
  for (const [key, local] of [['firstSliceAngle','firstSliceAng'],['holeSize','holeSize'],['bubbleScale','bubbleScale']]) {
    const raw = value(local);
    if (raw && Number.isFinite(Number(raw.replace(/%$/u, '')))) options[key] = Number(raw.replace(/%$/u, ''));
  }
  if (['pieChart','doughnutChart'].includes(plot?.name.localName)) {
    options.showLabels = ['1','true'].includes(attribute(firstChild(firstChild(plot, 'dLbls'), 'showVal'), 'val'));
  }
  const bands = elementChildren(firstChild(plot, 'bandFmts'), 'bandFmt')
    .map(band => attribute(firstDescendant(band, 'srgbClr'), 'val')).filter(Boolean);
  if (bands.length) options.bandColors = Object.freeze(bands);
  return Object.freeze(options);
}

function chartValues(node) {
  if (!node) return [];
  // In a hierarchical category cache the first level contains the point
  // labels. Ancestor groups belong in sources.categories.cache.levels,
  // never interleaved with the labels used to pair points and values.
  const multi = firstChild(firstChild(node, 'multiLvlStrRef'), 'multiLvlStrCache');
  const level = multi ? firstChild(multi, 'lvl') : node;
  if (!level) return [];
  const points = elementDescendants(level, 'pt').sort((left, right) => integer(attribute(left, 'idx'), 0) - integer(attribute(right, 'idx'), 0));
  // Sparse caches omit c:pt. Bound allocations and retain the original point indices.
  const cache = multi ?? firstDescendant(node, 'numCache') ?? firstChild(node, 'numLit');
  const count = integer(attribute(firstChild(cache, 'ptCount'), 'val'), 0);
  if (count > points.length && count <= 1_048_576 && count <= points.length * 256 + 4096) {
    const values = Array(count).fill('');
    for (const point of points) {
      const idx = integer(attribute(point, 'idx'), -1);
      if (idx >= 0 && idx < count) values[idx] = elementText(firstDescendant(point, 'v'));
    }
    return values;
  }
  if (points.length > 0) return points.map((point) => elementText(firstDescendant(point, 'v')));
  return elementDescendants(level, 'v').map(elementText);
}

function chartTypeName(localName = '') {
  return ({
    barChart: 'bar', bar3DChart: 'bar-3d', lineChart: 'line', line3DChart: 'line-3d',
    pieChart: 'pie', pie3DChart: 'pie-3d', doughnutChart: 'doughnut', areaChart: 'area',
    area3DChart: 'area-3d', scatterChart: 'scatter', bubbleChart: 'bubble', radarChart: 'radar',
    stockChart: 'stock', surfaceChart: 'surface', surface3DChart: 'surface-3d', ofPieChart: 'of-pie',
  })[localName] ?? (localName.replace(/Chart$/u, '') || 'unknown');
}

function emptyTheme() {
  return Object.freeze({ name: '', colors: Object.freeze({}), fonts: Object.freeze({}) });
}

function allRelationshipAttributes(node) {
  const ids = [];
  for (const element of [node, ...allDescendants(node)]) {
    for (const item of element?.attributes ?? []) {
      if (item.value && item.name.namespaceUri.includes('/relationships')) ids.push(item.value);
    }
  }
  return [...new Set(ids)];
}

function relationshipAttribute(node, localName) {
  return node?.attributes.find((item) => item.name.localName === localName && item.name.namespaceUri.includes('/relationships'))?.value;
}

function attribute(node, localName) {
  return node?.attributes.find((item) => item.name.localName === localName)?.value;
}

function rootElement(document) {
  return document?.children.find(({ kind }) => kind === 'element');
}

function elementChildren(node, localName) {
  const children = node?.children?.filter(({ kind }) => kind === 'element') ?? [];
  return localName ? children.filter(({ name }) => name.localName === localName) : children;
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

function elementDescendants(node, localName) {
  return allDescendants(node).filter(({ name }) => name.localName === localName);
}

function allDescendants(node) {
  return elementChildren(node).flatMap((child) => [child, ...allDescendants(child)]);
}

function elementText(node) {
  if (!node) return '';
  return node.children.map((child) => child.kind === 'text' || child.kind === 'cdata' ? child.value : child.kind === 'element' ? elementText(child) : '').join('');
}

function isColorNode(node) {
  return ['srgbClr', 'schemeClr', 'sysClr', 'prstClr', 'scrgbClr', 'hslClr'].includes(node.name.localName);
}

function normalizeHex(value) {
  if (!/^[0-9A-Fa-f]{6}$/u.test(value ?? '')) return undefined;
  return `#${value.toUpperCase()}`;
}

function presetColor(value) {
  const colors = { black: '#000000', white: '#FFFFFF', red: '#FF0000', green: '#008000', blue: '#0000FF', yellow: '#FFFF00', gray: '#808080', grey: '#808080', transparent: '#000000' };
  return colors[value ?? ''];
}

function rgbFromScRgb(node) {
  const channel = (name) => Math.round(Math.max(0, Math.min(100_000, number(attribute(node, name), 0))) / 100_000 * 255);
  return `#${['r', 'g', 'b'].map((name) => channel(name).toString(16).padStart(2, '0')).join('').toUpperCase()}`;
}

function rgbFromHsl(node) {
  const hue = number(attribute(node, 'hue'), 0) / 60_000;
  const saturation = percentage(attribute(node, 'sat'), 0);
  const lightness = percentage(attribute(node, 'lum'), 0);
  const [red, green, blue] = hslToRgb(hue, saturation, lightness);
  return `#${[red, green, blue].map((channel) => channel.toString(16).padStart(2, '0')).join('').toUpperCase()}`;
}

function hslToRgb(hueDegrees, saturationPercent, lightnessPercent) {
  const h = ((hueDegrees % 360) + 360) % 360 / 360;
  const s = Math.max(0, Math.min(1, saturationPercent / 100));
  const l = Math.max(0, Math.min(1, lightnessPercent / 100));
  if (s === 0) return [l, l, l].map((value) => Math.round(value * 255));
  const q = l < 0.5 ? l * (1 + s) : l + s - l * s;
  const p = 2 * l - q;
  const channel = (offset) => {
    let t = h + offset;
    if (t < 0) t += 1;
    if (t > 1) t -= 1;
    if (t < 1 / 6) return p + (q - p) * 6 * t;
    if (t < 1 / 2) return q;
    if (t < 2 / 3) return p + (q - p) * (2 / 3 - t) * 6;
    return p;
  };
  return [channel(1 / 3), channel(0), channel(-1 / 3)].map((value) => Math.round(value * 255));
}

function hexChannels(value) {
  return [value.slice(1, 3), value.slice(3, 5), value.slice(5, 7)].map((channel) => Number.parseInt(channel, 16));
}

function mimeTypeForPath(partPath) {
  const extension = partPath.slice(partPath.lastIndexOf('.') + 1).toLowerCase();
  return ({
    png: 'image/png', jpg: 'image/jpeg', jpeg: 'image/jpeg', gif: 'image/gif', svg: 'image/svg+xml',
    bmp: 'image/bmp', tif: 'image/tiff', tiff: 'image/tiff', emf: 'image/emf', wmf: 'image/wmf',
    mp4: 'video/mp4', m4v: 'video/mp4', webm: 'video/webm', ogv: 'video/ogg',
    mp3: 'audio/mpeg', m4a: 'audio/mp4', wav: 'audio/wav', oga: 'audio/ogg', ogg: 'audio/ogg',
  })[extension] ?? 'application/octet-stream';
}

function compact(value) {
  return Object.fromEntries(Object.entries(value).filter(([, item]) => item !== undefined));
}

function normalizedEnum(value, map) {
  return value === undefined ? undefined : map[value] ?? value;
}

function numericOrText(value) {
  const candidate = Number(value);
  return value.trim() !== '' && Number.isFinite(candidate) ? candidate : value;
}

function optionalNumber(value) {
  if (value === undefined) return undefined;
  const candidate = Number(value);
  return Number.isFinite(candidate) ? candidate : undefined;
}

function number(value, fallback) {
  return optionalNumber(value) ?? fallback;
}

function optionalInteger(value) {
  const candidate = optionalNumber(value);
  return candidate !== undefined && Number.isSafeInteger(candidate) ? candidate : undefined;
}

function integer(value, fallback) {
  return optionalInteger(value) ?? fallback;
}

function boolean(value, fallback) {
  if (value === undefined) return fallback;
  return value === '1' || value === 'true' || value === 'on';
}

function optionalBoolean(value) {
  return value === undefined ? undefined : boolean(value, false);
}

function angle(value) {
  const candidate = optionalNumber(value);
  return candidate === undefined ? undefined : round(candidate / 60_000, 6);
}

function emuPoints(value) {
  const candidate = parsePptxCoordinate(value);
  return candidate === undefined ? undefined : round(candidate / 12_700, 4);
}

function hundredthPoints(value) {
  const candidate = optionalNumber(value);
  return candidate === undefined ? undefined : round(candidate / 100, 4);
}

function percentage(value, fallback) {
  if (typeof value === 'string' && /^[+-]?(?:\d+(?:\.\d*)?|\.\d+)%$/u.test(value)) return Number(value.slice(0, -1));
  const candidate = optionalNumber(value);
  return candidate === undefined ? fallback : round(candidate / 1000, 4);
}

function round(value, digits = 4) {
  const factor = 10 ** digits;
  return Math.round(value * factor) / factor;
}
