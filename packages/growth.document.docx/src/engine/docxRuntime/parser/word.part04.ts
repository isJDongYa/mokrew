// @ts-nocheck
import { cjkListCounter } from '@mokrew/document/docx/pagination';
import { officeChild, wordOpenType } from './wordOfficeFeatures.js';
import { internalDocxTarget } from '../opc/internalTarget.js';
import { chartExChoiceSupport } from './wordChartEx.js';
import { chartExNamespace } from '../wordChartDrawing.js';
import { cacheNamespace } from '../fieldCache.js';
import { readWordVmlAnchor, readWordVmlBorders, wordVmlWrap } from './wordVmlAnchor.js';
import { wordBoolean, wordDecimal, wordHex, wordMeasure, wordTextScale } from './wordSchemaValues.js';
// Ported from Echo Ink Studio echoink.growth.document.docx/src/docxRuntime/preview/word.part04.mjs
import { resolveWordThemeColor } from './wordTheme.js';
import { OOXML_NAMESPACE, SUPPORTED_DOCX_NAMESPACES, childOoxmlElements, classifyOoxmlName, findOoxmlElements, firstOoxmlElement, getOoxmlAttribute, parseOoxmlXml, processMarkupCompatibility, } from '@mokrew/document/opc/ooxml/index';
import { parseWordAltChunkSource } from './wordAltChunk.js';
import { parseWordDocumentSettings, parseWordFontTable, parseWordWebSettings, wordInfrastructureAst, } from './wordInfrastructure.js';
import { parseWordExtensions } from './wordExtension.js';
import { parseRelationships, resolveOfficeDocumentPart, } from '@mokrew/document/opc/projection/xml';
import { parseWordChartContent, parseWordDiagramContent, } from './wordDrawing.js';
import { stableWordNodeId, syntheticWordParagraphId } from '../wordIdentifiers.js';
import { parseWordCustomXmlStores, resolveWordCustomXmlBinding, summarizeWordCustomXmlStore, wordCustomXmlSelectionValue, } from './customXmlBinding.js';
import { DEFAULT_PAGE_LAYOUT, wordNamespaces, INKML_NAMESPACE, parseWordContent, parseWordGlossary, parseRevisionSummaries, deduplicateWordStructuralRevisionSummaries, collapseWordMoveRevisionSummaries, collapseWordMoveRevisionSide, parseWordMovePairMetadata, revisionSummaryType, revisionSummaryText, wordToggleEnabled, parseStyles, parseStylePropertySet, optionalStyleProperty, mergeStylePropertySets, mergeStylePropertyElements, stylePropertyElementIdentity, resolveLinkedStyle, parseLatentStyles, latentStyleSummary, optionalOnOffAttribute, wordBooleanValue, styleToggleSummary, optionalNumberSummary, parseTableStyle, mergeTableStyle, mergeTableSurface, mergeTableCellSurface, parseNumbering, parseNumberingLevel, parseWordBlocks, parseAltChunk, parseParagraph } from './word.part01.js';
import { parseInlineNodes, parseOfficeMathElement, parseRun, wordDynamicBlockKind, parseWordPositionalTab, parseWordRuby, parseRunImages, parseWordInkContent, parseInkElement, parseInkTraceSamples, inkTracePoints, xmlId, finiteNumber, parseTable, parseTableSurface, parseTableRowSurface, parseTableCellSurface, parseTableLook, tableConditionalStyles } from './word.part02.js';
import { parseTableWidth, tableMeasurePoints, parseTableBorders, parseShading, parseCellMargins, twipPoints, ooxmlColor, onOffElement, parseWordBody, mergeInheritedStoryReferences, parseStoryReferences, editableWordStoryPrefix, editableWordStoryText, parseComments, parseCommentTasks, parseCommentTaskEvent, TASK_EVENT_TYPE_BY_ELEMENT, resolveUndoneTaskEventIds, parseTaskUser, taskUserKey, taskCommentDurableId, normalizeCommentDurableId, signedDecimalCommentIdToHex, boundedInteger, parseNotes, parseNoteSpecialStories, registerNoteReferences, noteBodyText, registerContentControl, contentControlType, directChildByLocalName, onOffAnyAttribute, registerBookmarks, registerCommentRanges, registerFields, walkComplexFieldNodes, classifyFieldInstruction, onOffAttribute, parseParagraphProperties, parseTabStops, mergeParagraphFormats, mergeTabStops } from './word.part03.js';

import { docxXmlPartLocations } from '../ast/xmlPart.js';

function parseRunProperties(node, themeFonts) {
    if (!node)
        return {};
    const font = directWordChild(node, 'rFonts');
    const language = directWordChild(node, 'lang');
    const fontReferences = wordFormattingAttributes(font, ['ascii', 'hAnsi', 'eastAsia', 'cs', 'asciiTheme', 'hAnsiTheme', 'eastAsiaTheme', 'cstheme', 'hint']);
    const asciiFont = resolveThemeTypeface(fontReferences?.asciiTheme, themeFonts, 'latin') ?? fontReferences?.ascii;
    const highAnsiFont = resolveThemeTypeface(fontReferences?.hAnsiTheme, themeFonts, 'latin') ?? fontReferences?.hAnsi;
    const eastAsiaFont = resolveThemeTypeface(fontReferences?.eastAsiaTheme, themeFonts, 'eastAsia') ?? fontReferences?.eastAsia;
    const complexScriptFont = resolveThemeTypeface(fontReferences?.cstheme, themeFonts, 'complexScript') ?? fontReferences?.cs;
    const fontFamily = asciiFont ?? highAnsiFont ?? eastAsiaFont;
    const fontSize = halfPoints(wordAttribute(directWordChild(node, 'sz'), 'val'));
    const complexScriptFontSize = halfPoints(wordAttribute(directWordChild(node, 'szCs'), 'val'));
    const kerning = halfPoints(wordAttribute(directWordChild(node, 'kern'), 'val'));
    const characterSpacing = points(wordAttribute(directWordChild(node, 'spacing'), 'val'));
    const scaling = wordTextScale(wordAttribute(directWordChild(node, 'w'), 'val'), node.name.namespaceUri);
    const position = wordMeasure(wordAttribute(directWordChild(node, 'position'), 'val'), 2, { signed: true });
    const colorElement = directWordChild(node, 'color');
    const themeColor = wordAttribute(colorElement, 'themeColor');
    const themeTint = wordAttribute(colorElement, 'themeTint');
    const themeShade = wordAttribute(colorElement, 'themeShade');
    const color = hexColor(resolveWordThemeColor(themeFonts?.themePalette, themeColor, themeTint, themeShade))
        ?? hexColor(wordAttribute(colorElement, 'val'));
    const highlightName = wordAttribute(directWordChild(node, 'highlight'), 'val');
    const highlight = highlightName === 'none' ? null : highlightColor(highlightName);
    const shadingElement = directWordChild(node, 'shd');
    const shading = parseShading(shadingElement);
    const borderElement = directWordChild(node, 'bdr');
    const borderStyle = wordAttribute(borderElement, 'val');
    const borderSize = numberAttribute(borderElement, 'sz');
    const border = borderStyle && { style: borderStyle, ...optional('width', borderSize === undefined ? undefined : borderSize / 8),
        ...optional('space', numberAttribute(borderElement, 'space')), ...optional('color', hexColor(wordAttribute(borderElement, 'color'))),
        ...wordFormattingAttributes(borderElement, ['themeColor', 'themeTint', 'themeShade', 'shadow', 'frame']) };
    const verticalAlign = wordAttribute(directWordChild(node, 'vertAlign'), 'val');
    const glyphFill = glyphEffectColor(word2010Child(node, 'textFill'));
    const outline = word2010Child(node, 'textOutline');
    const outlineColor = glyphEffectColor(outline);
    const emu = Number(getOoxmlAttribute(outline, OOXML_NAMESPACE.word2010, 'w'));
    const width = Number.isFinite(emu) && emu > 0 ? emu / 12_700 : 0;
    const eastAsianLayoutElement = directWordChild(node, 'eastAsianLayout');
    const eastAsianLayout = parseEastAsianLayout(eastAsianLayoutElement);
    const capitalization = runCapitalization(node);
    const strike = directWordChild(node, 'strike');
    const doubleStrike = directWordChild(node, 'dstrike');
    return {
        ...onOffProperty(directWordChild(node, 'b'), 'bold'),
        ...onOffProperty(directWordChild(node, 'i'), 'italic'),
        ...onOffProperty(directWordChild(node, 'bCs'), 'complexBold'),
        ...onOffProperty(directWordChild(node, 'iCs'), 'complexItalic'),
        ...underlineProperty(directWordChild(node, 'u')),
        ...onOffProperty(strike ?? doubleStrike, 'strike'),
        ...onOffProperty(doubleStrike, 'doubleStrike'),
        ...optional('emphasis', wordAttribute(directWordChild(node, 'em'), 'val')),
        ...(capitalization ? { capitalization } : {}),
        ...onOffProperty(directWordChild(node, 'outline'), 'outline'),
        ...onOffProperty(directWordChild(node, 'shadow'), 'shadow'),
        ...onOffProperty(directWordChild(node, 'emboss'), 'emboss'),
        ...onOffProperty(directWordChild(node, 'imprint'), 'imprint'),
        ...onOffProperty(directWordChild(node, 'vanish'), 'hidden'),
        ...onOffProperty(directWordChild(node, 'webHidden'), 'webHidden'),
        ...onOffProperty(directWordChild(node, 'noProof'), 'noProof'),
        ...optional('fontFamily', fontFamily),
        ...optional('fontReferences', fontReferences),
        ...optional('fontHint', fontReferences?.hint),
        ...optional('asciiFont', asciiFont),
        ...optional('highAnsiFont', highAnsiFont),
        ...optional('eastAsiaFont', eastAsiaFont),
        ...optional('complexScriptFont', complexScriptFont),
        ...optional('language', wordAttribute(language, 'val')),
        ...optional('eastAsiaLanguage', wordAttribute(language, 'eastAsia')),
        ...optional('bidiLanguage', wordAttribute(language, 'bidi')),
        ...onOffProperty(directWordChild(node, 'rtl'), 'rightToLeft'),
        ...onOffProperty(directWordChild(node, 'cs'), 'complexScript'),
        ...onOffProperty(directWordChild(node, 'snapToGrid'), 'snapToGrid'),
        ...(eastAsianLayout ? { eastAsianLayout } : {}),
        ...(fontSize !== undefined ? { fontSize } : {}),
        ...(complexScriptFontSize !== undefined ? { complexScriptFontSize } : {}),
        ...(kerning !== undefined ? { kerning } : {}),
        ...(characterSpacing !== undefined ? { characterSpacing } : {}),
        ...optional('fitGroup',wordAttribute(directWordChild(node,'fitText'),'id')),
        ...optional('fitWidth', points(wordAttribute(directWordChild(node, 'fitText'), 'val'))),
        ...(scaling !== undefined ? { scaling } : {}),
        ...(position !== undefined ? { position } : {}),
        ...optional('color', color),
        ...optional('themeColor', themeColor),
        ...optional('themeTint', themeTint),
        ...optional('themeShade', themeShade),
        ...optional('highlight', highlight),
        ...optional('highlightName', highlightName),
        ...(shading ? { shading: { ...shading, ...wordFormattingAttributes(shadingElement, ['themeColor', 'themeTint', 'themeShade', 'themeFill', 'themeFillTint', 'themeFillShade']) } } : {}),
        ...(border ? { border } : {}),
        ...optional('glyphFill', glyphFill),
        ...wordOpenType(node),
        ...optional('glyphShadow',glyphEffect(word2010Child(node,'shadow'))),
        ...optional('glyphGlow',glyphEffect(word2010Child(node,'glow'))),
        ...optional('glyphReflection',glyphEffect(word2010Child(node,'reflection'))),
        ...(word2010Child(node,'props3d')?{glyphDepth:true}:{}),
        ...optional('glyphOutline', outlineColor && outlineColor !== 'none' ? { ...(typeof outlineColor==='object'?outlineColor:{color:outlineColor}), width } : outlineColor),
        ...(['superscript', 'subscript', 'baseline'].includes(verticalAlign) ? { verticalAlign } : {}),
    };
}

function wordFormattingAttributes(node, names) {
    const attributes = Object.fromEntries(names.flatMap(name => {
        const value = wordAttribute(node, name);
        return value === undefined ? [] : [[name, value]];
    }));
    return Object.keys(attributes).length ? attributes : undefined;
}

function word2010Child(parent, name) {
    return parent && childOoxmlElements(parent).find(child => child.name.namespaceUri === OOXML_NAMESPACE.word2010 && child.name.localName === name);
}

function glyphNumber(node, name, scale, fallback=0) {
    const raw=Number(getOoxmlAttribute(node,OOXML_NAMESPACE.word2010,name));
    return Number.isFinite(raw) ? raw/scale : fallback;
}

function glyphEffect(node) {
    if (!node) return;
    const distance=glyphNumber(node,'dist',12700);
    if (node.name.localName==='reflection') return {
        distance,alpha:glyphNumber(node,'stA',100000,1),extent:glyphNumber(node,'endPos',100000,1),
    };
    const paint=word2010Child(node,'srgbClr');
    const color=hexColor(getOoxmlAttribute(paint,OOXML_NAMESPACE.word2010,'val'));
    if (!color) return true;
    const alpha=glyphNumber(word2010Child(paint,'alpha'),'val',100000,1);
    return node.name.localName==='glow' ? {color,radius:glyphNumber(node,'rad',12700),alpha}
        : {color,direction:glyphNumber(node,'dir',60000),distance,blur:glyphNumber(node,'blurRad',12700),alpha};
}

function glyphEffectColor(effect) {
    if (word2010Child(effect, 'noFill')) return 'none';
    const gradient = word2010Child(effect,'gradFill');
    const angle=glyphNumber(word2010Child(gradient,'lin'),'ang',60000,90);
    const list = word2010Child(gradient,'gsLst');
    const stops = list ? childOoxmlElements(list) : [];
    const first = word2010Child(stops[0]??word2010Child(effect,'solidFill'),'srgbClr');
    const read = node=>node&&hexColor(getOoxmlAttribute(node,OOXML_NAMESPACE.word2010,'val'));
    const color=read(first),endColor=read(word2010Child(stops.at(-1),'srgbClr'));
    const alpha=Number(getOoxmlAttribute(word2010Child(first,'alpha'),OOXML_NAMESPACE.word2010,'val'));
    const transparency=Number.isFinite(alpha)?Math.min(100,Math.max(0,100-alpha/1000)):0;
    return color && (endColor||transparency) ? {color,...(endColor?{endColor,...(angle!==90?{angle}:{})}:{}),transparency} : color;
}

function runCapitalization(node) {
    const smallCaps = directWordChild(node, 'smallCaps');
    const caps = directWordChild(node, 'caps');
    if (smallCaps && wordToggleEnabled(smallCaps))
        return 'small-caps';
    if (caps)
        return wordToggleEnabled(caps) ? 'uppercase' : 'none';
    if (smallCaps)
        return 'none';
    return undefined;
}

function parseEastAsianLayout(element) {
    if (!element)
        return undefined;
    const id = numberAttribute(element, 'id');
    const bracketsValue = wordAttribute(element, 'combineBrackets');
    const brackets = bracketsValue === 'none' || bracketsValue === 'round'
        || bracketsValue === 'square' || bracketsValue === 'angle' || bracketsValue === 'curly'
        ? bracketsValue
        : undefined;
    const value = {
        ...(id !== undefined ? { id } : {}),
        ...optionalOnOffAttribute(element, 'combine', 'combine'),
        ...(brackets ? { combineBrackets: brackets } : {}),
        ...optionalOnOffAttribute(element, 'vert', 'vertical'),
        ...optionalOnOffAttribute(element, 'vertCompress', 'verticalCompress'),
    };
    return Object.keys(value).length > 0 ? value : {};
}

function parseThemeFonts(document) {
    if (!document)
        return { major: { scripts: new Map() }, minor: { scripts: new Map() } };
    const fontScheme = findOoxmlElements(document, OOXML_NAMESPACE.drawingml, 'fontScheme')[0]
        ?? findOoxmlElements(document, OOXML_NAMESPACE.strictDrawingml, 'fontScheme')[0];
    const namespaceUri = fontScheme?.name.namespaceUri ?? OOXML_NAMESPACE.drawingml;
    return {
        major: parseThemeFontCollection(fontScheme ? firstOoxmlElement(fontScheme, namespaceUri, 'majorFont') : undefined),
        minor: parseThemeFontCollection(fontScheme ? firstOoxmlElement(fontScheme, namespaceUri, 'minorFont') : undefined),
    };
}

function parseThemeFontCollection(element) {
    const scripts = new Map();
    if (!element)
        return { scripts };
    const namespaceUri = element.name.namespaceUri;
    for (const font of childOoxmlElements(element, namespaceUri, 'font')) {
        const script = getOoxmlAttribute(font, undefined, 'script');
        const typeface = getOoxmlAttribute(font, undefined, 'typeface');
        if (script && typeface)
            scripts.set(script, typeface);
    }
    return {
        ...optional('latin', getOoxmlAttribute(firstOoxmlElement(element, namespaceUri, 'latin'), undefined, 'typeface')),
        ...optional('eastAsia', getOoxmlAttribute(firstOoxmlElement(element, namespaceUri, 'ea'), undefined, 'typeface')),
        ...optional('complexScript', getOoxmlAttribute(firstOoxmlElement(element, namespaceUri, 'cs'), undefined, 'typeface')),
        scripts,
    };
}

function resolveThemeTypeface(value, theme, category) {
    if (!value)
        return undefined;
    const collection = value.toLowerCase().startsWith('major') ? theme.major : theme.minor;
    if (category === 'eastAsia') {
        return collection.eastAsia || collection.scripts.get('Hans') || collection.scripts.get('Hant');
    }
    if (category === 'complexScript') {
        return collection.complexScript || collection.scripts.get('Arab') || collection.scripts.get('Hebr');
    }
    return collection.latin;
}

function parsePageLayout(section, relationships, context) {
    const size = directWordChild(section, 'pgSz');
    const margins = directWordChild(section, 'pgMar');
    const columns = directWordChild(section, 'cols');
    const numbering = directWordChild(section, 'pgNumType');
    const lineNumbering = directWordChild(section, 'lnNumType');
    const pageBorders = directWordChild(section, 'pgBorders');
    const grid = directWordChild(section, 'docGrid');
    const manuscriptAttr = key => grid && getOoxmlAttribute(grid, OOXML_NAMESPACE.mokrewWordIdentifiers, 'manuscript_' + key);
    const manuscriptRows = Number(manuscriptAttr('rows')), manuscriptColumns = Number(manuscriptAttr('columns'));
    const manuscript = grid && wordAttribute(grid, 'type') === 'linesAndChars'
        && [manuscriptRows,manuscriptColumns].every(n => Number.isInteger(n) && n >= 1 && n <= 100)
        && /^[0-9a-f]{6}$/iu.test(manuscriptAttr('color'))
        && ['portrait','landscape'].includes(manuscriptAttr('previousOrientation'))
        && ['lrTb','tbRl','tbRlV','btLr','tbLrV','lrTbV'].includes(manuscriptAttr('previousDirection'))
        ? {rows:manuscriptRows, columns:manuscriptColumns, color:manuscriptAttr('color'),
           previousOrientation:manuscriptAttr('previousOrientation'), previousDirection:manuscriptAttr('previousDirection')}
        : undefined;
    const textDirection = wordAttribute(directWordChild(section, 'textDirection'), 'val');
    const verticalAlignment = wordAttribute(directWordChild(section, 'vAlign'), 'val');
    const rightToLeftGutter = directWordChild(section, 'rtlGutter');
    const pageNumberStart = numberAttribute(numbering, 'start');
    const pageNumberFormat = wordAttribute(numbering, 'fmt');
    const pageChapterStyle = numberAttribute(numbering, 'chapStyle');
    const pageChapterSeparator = wordAttribute(numbering, 'chapSep');
    const sectionType = wordAttribute(directWordChild(section, 'type'), 'val');
    const width = unsignedPoints(wordAttribute(size, 'w')) ?? DEFAULT_PAGE_LAYOUT.width;
    const height = unsignedPoints(wordAttribute(size, 'h')) ?? DEFAULT_PAGE_LAYOUT.height;
    const orientationValue = wordAttribute(size, 'orient');
    const columnCount = wordDecimal(wordAttribute(columns, 'num'));
    const columnSeparator = wordAttribute(columns, 'sep');
    const customColumns = columns && wordBoolean(wordAttribute(columns, 'equalWidth'), columns.name.namespaceUri) === false
        ? directWordChildren(columns, 'col').map(column => ({
            ...optional('width', points(wordAttribute(column, 'w'))),
            ...optional('spacing', points(wordAttribute(column, 'space'))),
        })) : [];
    return {
        ...optional('footnoteColumns', wordDecimal(wordAttribute(officeChild(section, OOXML_NAMESPACE.word2012, 'footnoteColumns'), 'val'))),
        width: roundPoint(width),
        height: roundPoint(height),
        orientation: orientationValue === 'landscape' || orientationValue === 'portrait'
            ? orientationValue : width > height ? 'landscape' : 'portrait',
        margins: {
            top: roundPoint(points(wordAttribute(margins, 'top')) ?? DEFAULT_PAGE_LAYOUT.margins.top),
            right: roundPoint(unsignedPoints(wordAttribute(margins, 'right')) ?? DEFAULT_PAGE_LAYOUT.margins.right),
            bottom: roundPoint(points(wordAttribute(margins, 'bottom')) ?? DEFAULT_PAGE_LAYOUT.margins.bottom),
            left: roundPoint(unsignedPoints(wordAttribute(margins, 'left')) ?? DEFAULT_PAGE_LAYOUT.margins.left),
        },
        gutter: roundPoint(unsignedPoints(wordAttribute(margins, 'gutter')) ?? DEFAULT_PAGE_LAYOUT.gutter),
        ...onOffProperty(rightToLeftGutter, 'rightToLeftGutter'),
        headerDistance: roundPoint(unsignedPoints(wordAttribute(margins, 'header')) ?? DEFAULT_PAGE_LAYOUT.headerDistance),
        footerDistance: roundPoint(unsignedPoints(wordAttribute(margins, 'footer')) ?? DEFAULT_PAGE_LAYOUT.footerDistance),
        columns: {
            count: customColumns.length || (Number.isSafeInteger(columnCount) && columnCount >= 1 ? columnCount : DEFAULT_PAGE_LAYOUT.columns.count),
            spacing: roundPoint(points(wordAttribute(columns, 'space')) ?? DEFAULT_PAGE_LAYOUT.columns.spacing),
            separator: wordBoolean(columnSeparator, columns?.name.namespaceUri) === true,
            ...(customColumns.length ? { equalWidth: false, items: customColumns } : {}),
        },
        sectionStart: sectionType === 'continuous' || sectionType === 'evenPage' || sectionType === 'oddPage'
            ? sectionType
            : 'nextPage',
        ...(Number.isSafeInteger(pageNumberStart) && pageNumberStart >= 0 ? { pageNumberStart } : {}),
        ...(pageNumberFormat ? { pageNumberFormat } : {}),
        ...(Number.isSafeInteger(pageChapterStyle) ? {pageChapterStyle} : {}),
        ...(pageChapterSeparator ? {pageChapterSeparator} : {}),
        ...(verticalAlignment ? { verticalAlignment } : {}),
        ...(textDirection ? { textDirection } : {}),
        ...(grid ? { grid: {
                type: wordAttribute(grid, 'type') ?? 'default',
                ...optional('linePitch', points(wordAttribute(grid, 'linePitch'))),
                ...optional('characterSpace', numberAttribute(grid, 'charSpace')),
                ...optional('manuscript', manuscript),
            } } : {}),
        ...(pageBorders ? { pageBorders: {
                display: wordAttribute(pageBorders, 'display') ?? 'allPages',
                offsetFrom: wordAttribute(pageBorders, 'offsetFrom') ?? 'text',
                zOrder: wordAttribute(pageBorders, 'zOrder') ?? 'front',
                edges: Object.fromEntries(['top', 'left', 'bottom', 'right'].flatMap(side => {
                    const edge = directWordChild(pageBorders, side);
                    const style = wordAttribute(edge, 'val');
                    const width = numberAttribute(edge, 'sz');
                    return style ? [[side, {
                        style,
                        ...optional('color', wordAttribute(edge, 'color')),
                        ...optional('themeColor', wordAttribute(edge, 'themeColor')),
                        ...optional('space', numberAttribute(edge, 'space')),
                        ...optional('size', width === undefined ? undefined : width / 8),
                        ...optional('sizeValue', width),
                        ...optionalOnOffAttribute(edge, 'shadow', 'shadow'),
                        ...optionalOnOffAttribute(edge, 'frame', 'frame'),
                        ...wordPageBorderImages(edge, side, relationships, context),
                    }]] : [];
                })),
            } } : {}),
        ...(lineNumbering ? { lineNumbering: {
                ...optional('countBy', numberAttribute(lineNumbering, 'countBy')),
                ...optional('start', numberAttribute(lineNumbering, 'start')),
                ...optional('distance', points(wordAttribute(lineNumbering, 'distance'))),
                restart: wordAttribute(lineNumbering, 'restart') ?? 'newPage',
            } } : {}),
    };
}

function wordPageBorderImages(edge, side, relationships, context) {
    const names = side === 'top' ? ['id', 'topLeft', 'topRight']
        : side === 'bottom' ? ['id', 'bottomLeft', 'bottomRight'] : ['id'];
    return Object.fromEntries(names.flatMap(name => {
        const id = relationshipAttribute(edge, name);
        if (!id) return [];
        const match = relationships?.get(id);
        const target = internalDocxTarget(match);
        const resourceId = target && match.type.endsWith('/image')
            && context?.pkg.hasPart(target) ? context.addResource(target) : undefined;
        return [[name === 'id' ? 'image' : name, { id, ...optional('resourceId', resourceId) }]];
    }));
}

function nextListMarker(context, numberingId, level, heading) {
    const definition = context.numbering.get(numberingId)?.get(level);
    if (!definition)
        return undefined;
    const counters = context.listCounters.get(numberingId) ?? [];
    for (let deeperLevel = level + 1; deeperLevel < counters.length; deeperLevel += 1) {
        const restartAfter = context.numbering.get(numberingId)?.get(deeperLevel)?.restartAfterLevel;
        if (restartAfter !== null && level <= (restartAfter ?? deeperLevel - 1)) counters[deeperLevel] = undefined;
    }
    counters[level] = (counters[level] ?? definition.start - 1) + 1;
    context.listCounters.set(numberingId, counters);
    if (definition.picture) {
        return {
            ...definition.picture,
            repetitions: Math.max(1, Array.from(definition.levelText).length),
        };
    }
    if (definition.format === 'none') return undefined;
    let chapterNumber;
    const text = definition.format === 'bullet' ? definition.levelText : definition.levelText.replace(/%([1-9])/gu, (_match, number) => {
        const referencedLevel = Number(number) - 1;
        if (referencedLevel > level) return '';
        const referencedDefinition = context.numbering.get(numberingId)?.get(referencedLevel);
        const value = counters[referencedLevel] ?? referencedDefinition?.start ?? 0;
        // A list started at a nested level may display a parent before its own
        // first paragraph. That displayed prefix consumes the parent start value.
        if (referencedLevel < level && referencedDefinition) counters[referencedLevel] ??= value;
        const numberText = definition.legal ? String(value) : formatListCounter(value, referencedDefinition?.format ?? 'decimal', referencedDefinition?.customFormat);
        // A chapter references the counter itself, not the literal prefix and
        // suffix authored around its level token (e.g. «Chapter %1.»).
        if (heading && referencedLevel === level) chapterNumber = numberText;
        return numberText;
    });
    if (!text) return undefined;
    // Build each context from the numbering definitions, including ancestors
    // omitted by a level's display pattern. Keep punctuation and numeral styles.
    const referenceNumbers = [];
    if (definition.format !== 'bullet') {
        const parts = [];
        for (let index = 0; index <= level; index++) {
            const style = context.numbering.get(numberingId)?.get(index);
            if (!style || style.format === 'none' || style.format === 'bullet') continue;
            const pattern = style.levelText;
            const token = '%' + (index + 1);
            const start = pattern.indexOf(token);
            if (start < 0) continue;
            const prefix = pattern.slice(0, start);
            const local = /%[1-9]/u.test(prefix) ? pattern.slice(start) : pattern;
            const value = counters[index] ?? style.start ?? 0;
            const formatted = definition.legal || style.legal ? String(value) : formatListCounter(value, style.format, style.customFormat);
            const previous = parts.at(-1);
            if (previous && /%[1-9]/u.test(prefix)) {
                const joiner = prefix.split(/%[1-9]/u).at(-1);
                previous.text = previous.text.replace(/[.、。:：)）-]+$/u, '') + joiner;
            }
            parts.push({ index, text: local.replaceAll(token, formatted) });
        }
        for (let first = 0; first <= level; first++) {
            const label = parts.filter(part => part.index >= first).map(part => part.text).join('');
            referenceNumbers.push((label || text).replace(/[.。]$/u, ''));
        }
    }
    return {
        kind: 'text',
        text,
        ...(referenceNumbers.length ? { referenceNumbers } : {}),
        ...optional('chapterNumber', chapterNumber),
        numberFormat: definition.format,
        fieldCounters: counters.slice(),
        ...optional('customNumberFormat', definition.customFormat),
        ...(definition.textStyle ? { textStyle: definition.textStyle } : {}),
    };
}

function formatListCounter(value, format, customFormat) {
    if (format === 'custom' && customFormat)
        return customListCounter(value, customFormat);
    if (format === 'upperRoman')
        return romanNumeral(value);
    if (format === 'lowerRoman')
        return romanNumeral(value).toLowerCase();
    if (format === 'upperLetter')
        return alphabeticCounter(value);
    if (format === 'lowerLetter')
        return alphabeticCounter(value).toLowerCase();
    if (format === 'decimalZero')
        return String(value).padStart(2, '0');
    if (format === 'decimalFullWidth' || format === 'decimalFullWidth2')
        return substituteListDigits(value, '０１２３４５６７８９');
    if (format === 'ideographDigital' || format === 'taiwaneseDigital')
        return substituteListDigits(value, '〇一二三四五六七八九');
    if (['chineseCounting', 'chineseCountingThousand', 'chineseLegalSimplified', 'taiwaneseCounting',
        'taiwaneseCountingThousand', 'ideographLegalTraditional', 'japaneseCounting'].includes(format))
        return cjkListCounter(value, format);
    if (format === 'decimalEnclosedCircle' && value >= 1 && value <= 20) return String.fromCodePoint(0x245f + value);
    if (format === 'decimalEnclosedCircleChinese' && value >= 1 && value <= 10) return String.fromCodePoint(0x245f + value);
    if (format === 'decimalEnclosedParen' && value >= 1 && value <= 20) return String.fromCodePoint(0x2473 + value);
    if (format === 'decimalEnclosedFullstop' && value >= 1 && value <= 20) return String.fromCodePoint(0x2487 + value);
    return String(value);
}

function substituteListDigits(value, digits) {
    return String(value).replace(/\d/gu, digit => digits[Number(digit)]);
}

function customListCounter(value, format) {
    const entries = format.split(',').map((entry) => entry.trim())
        .filter((entry) => entry && entry !== '...' && entry !== '…');
    if (entries.length === 0 || !Number.isSafeInteger(value) || value <= 0)
        return String(value);
    const numeric = entries.map((entry) => /^0*\d+$/u.test(entry) ? Number(entry) : Number.NaN);
    if (numeric.every(Number.isFinite) && numeric.every((entry, index) => entry === index + 1)) {
        return String(value).padStart(entries[0].length, '0');
    }
    const index = (value - 1) % entries.length;
    const repetitions = Math.floor((value - 1) / entries.length) + 1;
    const entry = entries[index];
    return entry.length * repetitions <= 4096 ? entry.repeat(repetitions) : String(value);
}

function alphabeticCounter(value) {
    if (!Number.isSafeInteger(value) || value <= 0)
        return String(value);
    let remaining = value;
    let output = '';
    while (remaining > 0) {
        remaining -= 1;
        output = String.fromCharCode(65 + (remaining % 26)) + output;
        remaining = Math.floor(remaining / 26);
    }
    return output;
}

function romanNumeral(value) {
    if (!Number.isSafeInteger(value) || value <= 0 || value >= 4_000)
        return String(value);
    const numerals = [
        [1_000, 'M'], [900, 'CM'], [500, 'D'], [400, 'CD'], [100, 'C'], [90, 'XC'],
        [50, 'L'], [40, 'XL'], [10, 'X'], [9, 'IX'], [5, 'V'], [4, 'IV'], [1, 'I'],
    ];
    let remaining = value;
    let output = '';
    for (const [unit, numeral] of numerals) {
        while (remaining >= unit) {
            output += numeral;
            remaining -= unit;
        }
    }
    return output;
}

function parsePart(pkg, partPath, families, compatibility = {}) {
    const { sourceNodes, ...callbacks } = compatibility;
    const part = pkg.readXmlPart?.(partPath);
    const locations = part ? docxXmlPartLocations(part) : sourceNodes && new WeakMap();
    const document = part?.tree ?? readPartXml();
    function readPartXml() {
        const source = pkg.readText(partPath);
        if (!source) throw new Error(`DOCX XML part is missing: ${partPath}`);
        return parseOoxmlXml(source, partPath, { locations });
    }
    const ordinals = sourceNodes && new WeakMap();
    const indices = { p: 0, tbl: 0, tr: 0, tc: 0 };
    for (const element of allElements(document)) {
        const family = classifyOoxmlName(element.name).family;
        families[family] = (families[family] ?? 0) + 1;
        const name = element.name.localName;
        if (ordinals && Object.hasOwn(indices, name) && isWord(element, name)) ordinals.set(element, indices[name]++);
    }
    try {
        const visit = pkg.namespaceAudit?.visitPart(partPath);
        return processMarkupCompatibility(document, new Set([...SUPPORTED_DOCX_NAMESPACES,cacheNamespace,chartExNamespace]), { ...callbacks, validateOrder: true,
            supportsChoice: chartExChoiceSupport(pkg, partPath),
            onAlternate(decision, node) {
                if (node.children.some(child => (child.kind === 'text' || child.kind === 'cdata') && child.value.trim()))
                    throw new Error('MCE AlternateContent cannot contain text outside a Choice or Fallback');
                callbacks.onAlternate?.(decision, node);
            },
            onElement(source, projected) {
                // Valid Choice and Fallback wrappers are consumed by the selector.
                if (source.name.namespaceUri === OOXML_NAMESPACE.markupCompatibility
                    && (source.name.localName === 'Choice' || source.name.localName === 'Fallback'))
                    throw new Error('MCE ' + source.name.localName + ' must be a direct child of AlternateContent');
                visit?.(projected);
                sourceNodes?.set(projected, { span: locations?.get(source), index: ordinals.get(source), source });
            },
        });
    } catch (error) {
        throw new Error(`${partPath}: ${error.message}`, { cause: error });
    }
}

function rootElement(document, localName) {
    const root = document.children.find((node) => node.kind === 'element' && node.name.localName === localName);
    if (!root)
        throw new Error(`DOCX XML root is missing: ${localName}`);
    return root;
}

function relatedPart(relationships, suffix, pkg, fallback) {
    const relation = [...relationships.values()].find((relationship) => relationship.type.endsWith(suffix));
    if (relation?.targetMode === 'External') return undefined;
    const target = internalDocxTarget(relation);
    if (target && pkg.hasPart(target))
        return target;
    return pkg.hasPart(fallback) ? fallback : undefined;
}

function directWordChild(parent, localName) {
    return parent?.children.find((node) => node.kind === 'element' && isWord(node, localName));
}

function directWordChildren(parent, localName) {
    return parent?.children.filter((node) => node.kind === 'element' && isWord(node, localName)) ?? [];
}

function descendantsByLocalName(parent, localName) {
    const output = [];
    for (const child of parent.children) {
        if (child.kind !== 'element')
            continue;
        if (child.name.localName === localName)
            output.push(child);
        output.push(...descendantsByLocalName(child, localName));
    }
    return output;
}

function lastWordDescendant(parent, localName) {
    return descendantsByLocalName(parent, localName).filter((element) => wordNamespaces.has(element.name.namespaceUri)).at(-1);
}

function allElements(parent) {
    return parent.children.flatMap((node) => node.kind === 'element' ? [node, ...allElements(node)] : []);
}

function isWord(element, localName) {
    return wordNamespaces.has(element.name.namespaceUri) && element.name.localName === localName;
}

function wordAttribute(element, localName) {
    if (!element)
        return undefined;
    return element.attributes.find(({ name }) => name.localName === localName && (wordNamespaces.has(name.namespaceUri) || name.namespaceUri === ''))?.value;
}

function relationshipAttribute(element, localName) {
    return element?.attributes.find(({ name }) => name.localName === localName && (name.namespaceUri === OOXML_NAMESPACE.relationshipAttributes
        || name.namespaceUri === OOXML_NAMESPACE.strictRelationshipAttributes))?.value;
}

function numberAttribute(element, localName) {
    const value = wordAttribute(element, localName) ?? getOoxmlAttribute(element, undefined, localName);
    const parsed = value === undefined ? Number.NaN : Number(value);
    return Number.isFinite(parsed) ? parsed : undefined;
}

function elementText(element) {
    return element.children.map((node) => node.kind === 'text' || node.kind === 'cdata' ? node.value : node.kind === 'element' ? elementText(node) : '').join('');
}

function visibleText(element) {
    return descendantsByLocalName(element, 't').concat(descendantsByLocalName(element, 'delText')).map(elementText).join('');
}

function descendantTextByLocalName(element, localName) {
    return descendantsByLocalName(element, localName).map(elementText).join('');
}

function blockText(blocks) {
    return blocks.flatMap((block) => block.type === 'paragraph'
        ? [block.text]
        : block.type === 'table'
            ? block.rows.flatMap((row) => row.cells.flatMap((cell) => [blockText(cell.blocks)]))
            : block.type === 'drawing' && block.text
                ? [block.text]
                : []).join('\n');
}

function paragraphIdentifier(paragraph, index) {
    const nativeId = getOoxmlAttribute(paragraph, OOXML_NAMESPACE.word2010, 'paraId');
    return `word:para:${nativeId ?? syntheticWordParagraphId(index)}`;
}

function revisionKind(element) {
    if (!wordNamespaces.has(element.name.namespaceUri))
        return undefined;
    if (element.name.localName === 'ins')
        return 'insert';
    if (element.name.localName === 'del')
        return 'delete';
    if (element.name.localName === 'moveFrom')
        return 'move-from';
    if (element.name.localName === 'moveTo')
        return 'move-to';
    return undefined;
}

function mergeInline(runs, images, value) {
    runs.push(...value.runs);
    images.push(...value.images);
}

function wordDrawingWrap(container) {
    if (!container)
        return undefined;
    if (descendantsByLocalName(container, 'wrapSquare').length > 0)
        return 'square';
    if (descendantsByLocalName(container, 'wrapTight').length > 0)
        return 'tight';
    if (descendantsByLocalName(container, 'wrapThrough').length > 0)
        return 'through';
    if (descendantsByLocalName(container, 'wrapTopAndBottom').length > 0)
        return 'top-bottom';
    if (descendantsByLocalName(container, 'wrapNone').length > 0)
        return 'none';
    return undefined;
}

function drawingPositionOffset(container, localName) {
    if (!container)
        return undefined;
    const position = descendantsByLocalName(container, localName)[0];
    const offset = position ? descendantsByLocalName(position, 'posOffset')[0] : undefined;
    return emuPoints(offset ? elementText(offset) : undefined);
}

function drawingRotation(container) {
    const transform = descendantsByLocalName(container, 'xfrm')[0];
    const value = getOoxmlAttribute(transform, undefined, 'rot');
    const parsed = value === undefined ? Number.NaN : Number(value);
    return Number.isFinite(parsed) ? parsed / 60_000 : undefined;
}

function elementAttribute(element, ...localNames) {
    for (const localName of localNames) {
        const value = getOoxmlAttribute(element, undefined, localName);
        if (value !== undefined)
            return value;
    }
    return undefined;
}

const vmlDrawableNames = new Set([
    'arc', 'curve', 'group', 'line', 'oval', 'polyline', 'rect', 'roundrect', 'shape',
]);

function isVmlDrawable(element) {
    return vmlDrawableNames.has(element.name.localName);
}

function directVmlChildren(parent, localName) {
    return parent.children.filter((node) => node.kind === 'element'
        && node.name.namespaceUri === OOXML_NAMESPACE.vml
        && (localName === undefined || node.name.localName === localName));
}

function topLevelVmlDrawables(parent) {
    const output = [];
    for (const child of parent.children) {
        if (child.kind !== 'element')
            continue;
        if (child.name.namespaceUri === OOXML_NAMESPACE.vml && isVmlDrawable(child)) {
            output.push(child);
            continue;
        }
        output.push(...topLevelVmlDrawables(child));
    }
    return output;
}

function parseVmlDrawingSurface(shape, coordinateSpace, parentDrawingId) {
    const style = parseVmlStyle(getOoxmlAttribute(shape, undefined, 'style'));
    const placement = vmlPlacement(style);
    const shapeId = getOoxmlAttribute(shape, undefined, 'id');
    const textBox = directVmlChildren(shape, 'textbox')[0];
    const story = textBox && directWordChild(textBox, 'txbxContent');
    const group = shape.name.localName === 'group';
    const shapeType = getOoxmlAttribute(shape, '', 'type');
    // MS-ODRAW MSOSPT. An explicit Office preset can describe the contour
    // even when the part contains no corresponding shapetype definition.
    const preset = shape.name.localName === 'shape' && !getOoxmlAttribute(shape, '', 'path')
        ? getOoxmlAttribute(shape, OOXML_NAMESPACE.officeVml, 'spt') : undefined;
    const basic = preset === '1' ? 'rect' : preset === '2' ? 'roundrect' : preset === '3' ? 'oval' : undefined;
    const fill = directVmlChildren(shape, 'fill')[0];
    const stroke = directVmlChildren(shape, 'stroke')[0];
    const textPath = directVmlChildren(shape, 'textpath')[0];
    const coordinateOrigin = vmlCoordinatePair(getOoxmlAttribute(shape, undefined, 'coordorigin'));
    const coordinateSizePair = vmlCoordinatePair(getOoxmlAttribute(shape, undefined, 'coordsize'));
    const points = shape.name.localName === 'polyline'
        ? vmlCoordinatePairs(getOoxmlAttribute(shape, undefined, 'points'))
        : shape.name.localName === 'line'
            ? [
                vmlLineEndpoint(getOoxmlAttribute(shape, undefined, 'from')),
                vmlLineEndpoint(getOoxmlAttribute(shape, undefined, 'to')),
            ].filter((value) => Boolean(value))
            : undefined;
    if (shape.name.localName === 'line' && points?.length === 2 && !coordinateSpace) {
        const [a,b] = points;
        if (!style.has('width')) style.set('width', Math.abs(a.x-b.x)+'pt');
        if (!style.has('height')) style.set('height', Math.abs(a.y-b.y)+'pt');
        if (!style.has('margin-left') && !style.has('left')) style.set('left', Math.min(a.x,b.x)+'pt');
        if (!style.has('margin-top') && !style.has('top')) style.set('top', Math.min(a.y,b.y)+'pt');
    }
    const width = vmlLayoutLength(style.get('width'), 'horizontal', coordinateSpace);
    const height = vmlLayoutLength(style.get('height'), 'vertical', coordinateSpace);
    const curve = shape.name.localName === 'curve' ? vmlCurve(shape) : undefined;
    const flip = new Set((style.get('flip') ?? '').toLowerCase().split(/[\s,]+/u));
    const ownCoordinateSpace = group && width !== undefined && height !== undefined
        ? vmlCoordinateSpace(shape, width, height)
        : undefined;
    const children = group
        ? directVmlChildren(shape).filter(isVmlDrawable)
            .map((child) => parseVmlDrawingSurface(child, ownCoordinateSpace, shapeId))
        : undefined;
    return {
        type: 'drawing',
        id: '',
        drawingKind: group ? 'canvas' : textBox ? 'text-box' : 'shape',
        compatibilityMode: 'vml',
        placement,
        ...optional('legacyBorders', readWordVmlBorders(shape)),
        ...optional('anchor', !coordinateSpace && placement === 'floating' ? readWordVmlAnchor(shape, style, vmlLengthPoints) : undefined),
        ...optional('shapeId', shapeId),
        ...optional('drawingId', shapeId),
        ...optional('parentDrawingId', parentDrawingId),
        ...optional('name', getOoxmlAttribute(shape, undefined, 'title') ?? shapeId),
        ...optional('width', width),
        ...optional('height', height),
        ...optional('horizontalOffset', vmlLayoutLength(style.get('margin-left') ?? style.get('left'), 'horizontal', coordinateSpace)),
        ...optional('verticalOffset', vmlLayoutLength(style.get('margin-top') ?? style.get('top'), 'vertical', coordinateSpace)),
        ...optional('rotation', numericStyleValue(style.get('rotation'))),
        ...optional('wrap', parseVmlWrap(shape)),
        ...optional('text', story ? visibleText(story) || undefined : undefined),
        geometry: group ? 'group' : basic ?? shapeType ?? shape.name.localName,
        ...optional('shapeType', basic ? shapeType : undefined),
        ...optional('coordinateOrigin', coordinateOrigin),
        ...optional('coordinateSize', coordinateSizePair
            ? { width: coordinateSizePair.x, height: coordinateSizePair.y }
            : undefined),
        ...optional('path', getOoxmlAttribute(shape, undefined, 'path')),
        ...(points && points.length >= 2 ? { points } : {}),
        ...optional('curve', curve),
        ...optional('filled', vmlBoolean(getOoxmlAttribute(shape, undefined, 'filled'))),
        ...optional('stroked', vmlBoolean(getOoxmlAttribute(shape, undefined, 'stroked'))),
        ...optional('fillColor', vmlColor(getOoxmlAttribute(shape, undefined, 'fillcolor')
            ?? getOoxmlAttribute(fill, undefined, 'color'))),
        ...optional('strokeColor', vmlColor(getOoxmlAttribute(shape, undefined, 'strokecolor')
            ?? getOoxmlAttribute(stroke, undefined, 'color'))),
        ...optional('strokeWidth', vmlLengthPoints(getOoxmlAttribute(shape, undefined, 'strokeweight'))),
        ...optional('fillOpacity', vmlOpacity(getOoxmlAttribute(fill, undefined, 'opacity'))),
        ...optional('strokeOpacity', vmlOpacity(getOoxmlAttribute(stroke, undefined, 'opacity'))),
        ...optional('dashStyle', getOoxmlAttribute(stroke, undefined, 'dashstyle')),
        ...optional('lineJoin', getOoxmlAttribute(stroke, undefined, 'joinstyle')),
        ...optional('startArrow', getOoxmlAttribute(stroke, undefined, 'startarrow')),
        ...optional('endArrow', getOoxmlAttribute(stroke, undefined, 'endarrow')),
        ...optional('textPath', getOoxmlAttribute(textPath, undefined, 'string')),
        ...optional('zIndex', integerStyleValue(style.get('z-index'))),
        flipHorizontal: flip.has('x') || flip.has('xy'),
        flipVertical: flip.has('y') || flip.has('xy'),
        ...optional('horizontalRelative', vmlHorizontalRelative(style.get('mso-position-horizontal-relative'))),
        ...optional('verticalRelative', vmlVerticalRelative(style.get('mso-position-vertical-relative'))),
        ...optional('verticalTextAlignment', vmlVerticalTextAlignment(style.get('v-text-anchor'))),
        ...optional('textDirection', vmlTextDirection(textBox)),
        ...optional('textInsets', vmlTextInsets(textBox)),
        ...(children ? { children } : {}),
    };
}

// A line can specify physical endpoint lengths, unlike unitless coordorigin/coordsize.
function vmlLineEndpoint(value) {
    const values = value?.trim().split(/[\s,]+/u).filter(Boolean).map(vmlLengthPoints);
    return values?.length === 2 && values.every(Number.isFinite)
        ? { x: values[0], y: values[1] }
        : undefined;
}

function vmlCoordinatePair(value) {
    const values = value?.trim().split(/[\s,]+/u).filter(Boolean).map(Number);
    return values?.length === 2 && values.every(Number.isFinite)
        ? { x: values[0], y: values[1] }
        : undefined;
}

function vmlCoordinatePairs(value) {
    const values = value?.trim().split(/[\s,]+/u).filter(Boolean).map(Number);
    if (!values || values.length < 4 || values.length % 2 !== 0 || values.some((entry) => !Number.isFinite(entry))) {
        return undefined;
    }
    return Array.from({ length: values.length / 2 }, (_, index) => ({
        x: values[index * 2],
        y: values[index * 2 + 1],
    }));
}

function vmlCurve(shape) {
    const from = vmlCoordinatePair(getOoxmlAttribute(shape, undefined, 'from'));
    const control1 = vmlCoordinatePair(getOoxmlAttribute(shape, undefined, 'control1'));
    const control2 = vmlCoordinatePair(getOoxmlAttribute(shape, undefined, 'control2'));
    const to = vmlCoordinatePair(getOoxmlAttribute(shape, undefined, 'to'));
    return from && control1 && control2 && to ? { from, control1, control2, to } : undefined;
}

function vmlBoolean(value) {
    if (value === undefined)
        return undefined;
    return !['0', 'f', 'false', 'off', 'no'].includes(value.trim().toLowerCase());
}

function vmlCoordinateSpace(shape, width, height) {
    const values = (getOoxmlAttribute(shape, undefined, 'coordsize') ?? '21600,21600')
        .split(',').map((value) => Number(value.trim()));
    return {
        width,
        height,
        coordinateWidth: Number.isFinite(values[0]) && values[0] > 0 ? values[0] : 21600,
        coordinateHeight: Number.isFinite(values[1]) && values[1] > 0 ? values[1] : 21600,
    };
}

function vmlLayoutLength(value, axis, coordinateSpace) {
    if (coordinateSpace && /^-?(?:\d+(?:\.\d*)?|\.\d+)$/u.test(value?.trim() ?? '')) {
        const coordinate = Number(value);
        const total = axis === 'horizontal' ? coordinateSpace.width : coordinateSpace.height;
        const extent = axis === 'horizontal'
            ? coordinateSpace.coordinateWidth
            : coordinateSpace.coordinateHeight;
        return roundPoint((coordinate / extent) * total);
    }
    return vmlLengthPoints(value);
}

function parseVmlWrap(shape) {
    return wordVmlWrap(shape, parseVmlStyle(getOoxmlAttribute(shape, undefined, 'style'))).wrap;
}

function vmlOpacity(value) {
    if (!value)
        return undefined;
    const normalized = value.trim().toLowerCase();
    const parsed = normalized.endsWith('%')
        ? Number(normalized.slice(0, -1)) / 100
        : normalized.endsWith('f')
            ? Number(normalized.slice(0, -1)) / 65536
            : Number(normalized);
    return Number.isFinite(parsed) ? Math.min(1, Math.max(0, parsed)) : undefined;
}

function integerStyleValue(value) {
    const parsed = Number(value);
    return Number.isSafeInteger(parsed) ? parsed : undefined;
}

function vmlHorizontalRelative(value) {
    const normalized = value?.toLowerCase();
    return normalized === 'char' || normalized === 'character' ? 'character'
        : normalized === 'column' ? 'column'
            : normalized === 'margin' ? 'margin'
                : normalized === 'page' ? 'page'
                    : normalized === 'text' ? 'text'
                        : undefined;
}

function vmlVerticalRelative(value) {
    const normalized = value?.toLowerCase();
    return normalized === 'line' ? 'line'
        : normalized === 'margin' ? 'margin'
            : normalized === 'page' ? 'page'
                : normalized === 'paragraph' ? 'paragraph'
                    : normalized === 'text' ? 'text'
                        : undefined;
}

function vmlVerticalTextAlignment(value) {
    const normalized = value?.toLowerCase();
    return normalized === 'bottom' || normalized === 'middle' || normalized === 'top'
        ? normalized
        : undefined;
}

function vmlTextDirection(textBox) {
    if (!textBox)
        return undefined;
    const style = parseVmlStyle(getOoxmlAttribute(textBox, undefined, 'style'));
    const flow = style.get('layout-flow')?.toLowerCase();
    const alternative = style.get('mso-layout-flow-alt')?.toLowerCase();
    if (flow === 'vertical-ideographic')
        return 'stacked';
    if (flow === 'vertical' && alternative === 'bottom-to-top')
        return 'vertical-270';
    if (flow === 'vertical')
        return 'vertical';
    return flow ? 'horizontal' : undefined;
}

function vmlTextInsets(textBox) {
    const values = getOoxmlAttribute(textBox, undefined, 'inset')?.split(',')
        .map((value) => vmlLengthPoints(value.trim()));
    if (!values || values.length !== 4 || values.some((value) => value === undefined))
        return undefined;
    return { left: values[0], top: values[1], right: values[2], bottom: values[3] };
}

function parseVmlStyle(value) {
    const output = new Map();
    for (const declaration of value?.split(';') ?? []) {
        const separator = declaration.indexOf(':');
        if (separator < 1)
            continue;
        const name = declaration.slice(0, separator).trim().toLowerCase();
        const propertyValue = declaration.slice(separator + 1).trim();
        if (name && propertyValue)
            output.set(name, propertyValue);
    }
    return output;
}

function vmlPlacement(style) {
    const position = style.get('position')?.toLowerCase();
    return position === 'absolute' || position === 'fixed' ? 'floating' : 'inline';
}

function vmlStyleLength(style, ...names) {
    for (const name of names) {
        const value = vmlLengthPoints(style.get(name));
        if (value !== undefined)
            return value;
    }
    return undefined;
}

function vmlLengthPoints(value) {
    const match = value?.trim().match(/^(-?(?:\d+(?:\.\d*)?|\.\d+))(emu|px|pt|pc|in|cm|mm)?$/iu);
    if (!match)
        return undefined;
    const amount = Number(match[1]);
    if (!Number.isFinite(amount))
        return undefined;
    const unit = match[2]?.toLowerCase() ?? 'pt';
    const factors = {
        pt: 1,
        pc: 12,
        in: 72,
        cm: 72 / 2.54,
        mm: 72 / 25.4,
        px: 72 / 96,
        emu: 1 / 12_700,
    };
    return roundPoint(amount * (factors[unit] ?? 1));
}

function numericStyleValue(value) {
    if (value === undefined)
        return undefined;
    const parsed = Number(value.trim().replace(/deg$/iu, ''));
    return Number.isFinite(parsed) ? parsed : undefined;
}

function vmlColor(value) {
    if (!value)
        return undefined;
    if (/^#[0-9a-f]{6}$/iu.test(value))
        return value.toUpperCase();
    if (/^#[0-9a-f]{3}$/iu.test(value)) {
        return `#${[...value.slice(1)].map((character) => character.repeat(2)).join('').toUpperCase()}`;
    }
    return value;
}

function symbolText(element) {
    return wordSymbol(element)?.character ?? '';
}

function wordSymbol(element) {
    const value = wordAttribute(element, 'char');
    if (!value || !/^[0-9a-f]{4}$/iu.test(value))
        return undefined;
    const codePoint = Number.parseInt(value, 16);
    if (codePoint >= 0xD800 && codePoint <= 0xDFFF)
        return undefined;
    return {
        codePoint,
        character: String.fromCodePoint(codePoint),
        fontFamily: wordAttribute(element, 'font')?.trim() || 'Symbol',
    };
}

function onOffValue(element) {
    if (!element)
        return undefined;
    const value = wordAttribute(element, 'val');
    return value === undefined ? true : wordBoolean(value, element.name.namespaceUri);
}

function onOffProperty(element, key) {
    return optional(key, onOffValue(element));
}

function underlineProperty(element) {
    if (!element)
        return {};
    const style = wordAttribute(element, 'val') ?? 'single';
    const underline = !['none', '0', 'false', 'off'].includes(style.toLowerCase());
    return { underline, underlineStyle: underline ? style : 'none', ...optional('underlineColor', hexColor(wordAttribute(element, 'color'))) };
}

function pointProperty(node, attribute, output) {
    const value = points(wordAttribute(node, attribute));
    return value === undefined ? {} : { [output]: value };
}

function points(value) {
    return wordMeasure(value, 20, { signed: true });
}

function unsignedPoints(value) {
    return wordMeasure(value, 20, { signed: false });
}

function halfPoints(value) {
    return wordMeasure(value, 2, { signed: false });
}

function emuPoints(value) {
    const parsed = value === undefined ? Number.NaN : Number(value);
    return Number.isFinite(parsed) ? roundPoint(parsed / 12_700) : undefined;
}

function roundPoint(value) {
    return Math.round(value * 10) / 10;
}

function hexColor(value) {
    const hex = wordHex(value, 3);
    return hex ? `#${hex.toUpperCase()}` : undefined;
}

function highlightColor(value, fill) {
    const colors = {
        yellow: '#FFFF00', green: '#00FF00', cyan: '#00FFFF', magenta: '#FF00FF',
        blue: '#0000FF', red: '#FF0000', white: '#FFFFFF', darkBlue: '#000080', darkCyan: '#008080',
        darkGreen: '#008000', darkMagenta: '#800080', darkRed: '#800000',
        darkYellow: '#808000', darkGray: '#808080', lightGray: '#C0C0C0', black: '#000000',
    };
    return value ? colors[value] : hexColor(fill);
}

function isStyleType(value) {
    return value === 'paragraph' || value === 'character' || value === 'table' || value === 'numbering';
}

function optional(key, value) {
    return value === undefined ? {} : { [key]: value };
}
export { parseRunProperties, runCapitalization, parseEastAsianLayout, parseThemeFonts, parseThemeFontCollection, resolveThemeTypeface, parsePageLayout, nextListMarker, formatListCounter, customListCounter, alphabeticCounter, romanNumeral, parsePart, rootElement, relatedPart, directWordChild, directWordChildren, descendantsByLocalName, lastWordDescendant, allElements, isWord, wordAttribute, relationshipAttribute, numberAttribute, elementText, visibleText, descendantTextByLocalName, blockText, paragraphIdentifier, revisionKind, mergeInline, wordDrawingWrap, drawingPositionOffset, drawingRotation, elementAttribute, vmlDrawableNames, isVmlDrawable, directVmlChildren, topLevelVmlDrawables, parseVmlDrawingSurface, vmlCoordinatePair, vmlCoordinatePairs, vmlCurve, vmlBoolean, vmlCoordinateSpace, vmlLayoutLength, parseVmlWrap, vmlOpacity, integerStyleValue, vmlHorizontalRelative, vmlVerticalRelative, vmlVerticalTextAlignment, vmlTextDirection, vmlTextInsets, parseVmlStyle, vmlPlacement, vmlStyleLength, vmlLengthPoints, numericStyleValue, vmlColor, symbolText, wordSymbol, onOffValue, onOffProperty, underlineProperty, pointProperty, points, halfPoints, emuPoints, roundPoint, hexColor, highlightColor, isStyleType, optional };
