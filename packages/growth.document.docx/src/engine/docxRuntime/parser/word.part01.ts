// @ts-nocheck
import { readFieldStamp } from '../fieldCache.js';
import { bindWordFormatSources } from '../ast/formatSources.js';
import { wordBoolean } from './wordSchemaValues.js';
import { parseWordThemePalette, resolveWordThemeColor } from './wordTheme.js';
import { registerWordPermissionRanges } from './wordPermissionRanges.js';
// Ported from Echo Ink Studio echoink.growth.document.docx/src/docxRuntime/preview/word.part01.mjs
import { collectWordContentsGroups, wordHeadingContentsOptions } from '../wordContentsGroups.js';
import { wordFieldAutoTextOptions } from '../wordInteractiveFields.js';
import { parseWordMailMergeSource } from '../wordMailMergeSource.js';
import { parseWordBibliography } from '../wordBibliography.js';
import { wordMathRoots } from '../wordMathStructure.js';
import { wordHardBreaks } from '../wordHardBreaks.js';
import { collectWordMoveRanges, completeWordMovePairs } from '../wordMoveRanges.js';
import { effectiveWordStyleParent, wordStyleInheritanceCycles } from '../styleInheritance.js';
import { OOXML_NAMESPACE, SUPPORTED_DOCX_NAMESPACES, childOoxmlElements, classifyOoxmlName, findOoxmlElements, firstOoxmlElement, getOoxmlAttribute, parseOoxmlXml, processMarkupCompatibility, } from '@mokrew/document/opc/ooxml/index';
import { parseWordAltChunkSource } from './wordAltChunk.js';
import { parseWordDocumentSettings, parseWordFontTable, parseWordNoteNumbering, parseWordWebSettings, wordInfrastructureAst, } from './wordInfrastructure.js';
import { readWordPeople } from './wordPeople.js';
import { parseWordExtensions } from './wordExtension.js';
import { parseRelationships, resolveOfficeDocumentPart, } from '@mokrew/document/opc/projection/xml';
import { parseWordChartContent, parseWordDiagramContent, } from './wordDrawing.js';
import { stableWordNodeId, syntheticWordParagraphId } from '../wordIdentifiers.js';
import { parseWordCustomXmlStores, resolveWordCustomXmlBinding, summarizeWordCustomXmlStore, wordCustomXmlSelectionValue, } from './customXmlBinding.js';
import { parseInlineNodes, parseOfficeMathElement, parseRun, wordDynamicBlockKind, parseWordPositionalTab, parseWordRuby, parseRunImages, parseWordInkContent, parseInkElement, parseInkTraceSamples, inkTracePoints, xmlId, finiteNumber, parseTable, parseTableSurface, parseTableRowSurface, parseTableCellSurface, parseTableLook, tableConditionalStyles } from './word.part02.js';
import { parseTableWidth, tableMeasurePoints, parseTableBorders, parseShading, parseCellMargins, twipPoints, ooxmlColor, onOffElement, parseWordBody, mergeInheritedStoryReferences, parseStoryReferences, editableWordStoryPrefix, editableWordStoryText, parseComments, parseCommentTasks, parseCommentTaskEvent, TASK_EVENT_TYPE_BY_ELEMENT, resolveUndoneTaskEventIds, parseTaskUser, taskUserKey, taskCommentDurableId, normalizeCommentDurableId, signedDecimalCommentIdToHex, boundedInteger, parseNotes, parseNoteSpecialStories, registerNoteReferences, noteBodyText, registerContentControl, contentControlType, directChildByLocalName, onOffAnyAttribute, registerBookmarks, registerCommentRanges, registerFields, walkComplexFieldNodes, classifyFieldInstruction, onOffAttribute, parseParagraphProperties, parseTabStops, mergeParagraphFormats, mergeTabStops } from './word.part03.js';
import { parseRunProperties, runCapitalization, parseEastAsianLayout, parseThemeFonts, parseThemeFontCollection, resolveThemeTypeface, parsePageLayout, nextListMarker, formatListCounter, customListCounter, alphabeticCounter, romanNumeral, parsePart, rootElement, relatedPart, directWordChild, directWordChildren, descendantsByLocalName, lastWordDescendant, allElements, isWord, wordAttribute, relationshipAttribute, numberAttribute, elementText, visibleText, descendantTextByLocalName, blockText, paragraphIdentifier, revisionKind, mergeInline, wordDrawingWrap, drawingPositionOffset, drawingRotation, elementAttribute, vmlDrawableNames, isVmlDrawable, directVmlChildren, topLevelVmlDrawables, parseVmlDrawingSurface, vmlCoordinatePair, vmlCoordinatePairs, vmlCurve, vmlBoolean, vmlCoordinateSpace, vmlLayoutLength, parseVmlWrap, vmlOpacity, integerStyleValue, vmlHorizontalRelative, vmlVerticalRelative, vmlVerticalTextAlignment, vmlTextDirection, vmlTextInsets, parseVmlStyle, vmlPlacement, vmlStyleLength, vmlLengthPoints, numericStyleValue, vmlColor, symbolText, wordSymbol, onOffValue, onOffProperty, underlineProperty, pointProperty, points, halfPoints, emuPoints, roundPoint, hexColor, highlightColor, isStyleType, optional } from './word.part04.js';

const DEFAULT_PAGE_LAYOUT = {
    width: 595.3,
    height: 841.9,
    orientation: 'portrait',
    margins: { top: 72, right: 72, bottom: 72, left: 72 },
    gutter: 0,
    headerDistance: 36,
    footerDistance: 36,
    columns: { count: 1, spacing: 36, separator: false },
    sectionStart: 'nextPage',
};

const wordNamespaces = new Set([
    OOXML_NAMESPACE.wordprocessingml,
    OOXML_NAMESPACE.strictWordprocessingml,
]);

const INKML_NAMESPACE = 'http://www.w3.org/2003/InkML';

import { readWordDatabaseInstruction, scanWordDatabaseFields } from '../wordDatabaseFields.js';

export function parseWordContent(pkg, addResource, documentPart = resolveOfficeDocumentPart(pkg, 'word/document.xml')) {
    const schemaFamilies = {};
    const alternateContent = [];
    const unrecognizedMarkup = new Map();
    const sourceNodes = new WeakMap();
    const document = parsePart(pkg, documentPart, schemaFamilies, {
        sourceNodes,
        onAlternate: choice => alternateContent.push(choice),
        onUnknown: (kind, name) => unrecognizedMarkup.set(`${kind}:${name.namespaceUri}:${name.localName}`,
            { kind, namespace: name.namespaceUri, localName: name.localName }),
    });
    const root = rootElement(document, 'document');
    if (![OOXML_NAMESPACE.strictWordprocessingml, OOXML_NAMESPACE.wordprocessingml].includes(root.name.namespaceUri)) {
        throw new Error(`DOCX main document has an invalid namespace: ${documentPart}`);
    }
    const documentFamily = root.name.namespaceUri === OOXML_NAMESPACE.strictWordprocessingml ? 'strict' : 'transitional';
    const body = directWordChild(root, 'body');
    if (!body)
        throw new Error(`DOCX body is missing: ${documentPart}`);
    const relationships = parseRelationships(pkg, documentPart);
    const settingsPart = relatedPart(relationships, '/settings', pkg, 'word/settings.xml');
    const settings = settingsPart ? parsePart(pkg, settingsPart, schemaFamilies) : undefined;
    const settingsRoot = settings ? rootElement(settings, 'settings') : undefined;
    const themePart = relatedPart(relationships, '/theme', pkg, 'word/theme/theme1.xml');
    const theme = themePart ? parsePart(pkg, themePart, schemaFamilies) : undefined;
    const themePalette = parseWordThemePalette(theme,directWordChild(settingsRoot,'clrSchemeMapping'));
    const themeFonts = { ...parseThemeFonts(theme), themePalette };
    const stylesPart = relatedPart(relationships, '/styles', pkg, 'word/styles.xml');
    const styleModel = parseStyles(stylesPart ? parsePart(pkg, stylesPart, schemaFamilies) : undefined, themeFonts, stylesPart);
    const numberingPart = relatedPart(relationships, '/numbering', pkg, 'word/numbering.xml');
    const numbering = parseNumbering(numberingPart ? parsePart(pkg, numberingPart, schemaFamilies) : undefined, numberingPart ? parseRelationships(pkg, numberingPart) : new Map(), addResource, themeFonts, numberingPart);
    const mathNamespace = root.name.namespaceUri === OOXML_NAMESPACE.strictWordprocessingml ? OOXML_NAMESPACE.strictMath : OOXML_NAMESPACE.math;
    const mathProperties = settingsRoot && firstOoxmlElement(settingsRoot, mathNamespace, 'mathPr');
    const documentSettings = settingsPart && settingsRoot
        ? parseWordDocumentSettings(settingsPart, settingsRoot, parseRelationships(pkg, settingsPart), pkg, addResource)
        : undefined;
    const mailMergeSource = parseWordMailMergeSource(pkg, settingsRoot, settingsPart, documentSettings?.mailMerge);
    const webSettingsPart = relatedPart(relationships, '/webSettings', pkg, 'word/webSettings.xml');
    const webSettingsDocument = webSettingsPart ? parsePart(pkg, webSettingsPart, schemaFamilies) : undefined;
    const webSettingsRoot = webSettingsDocument ? rootElement(webSettingsDocument, 'webSettings') : undefined;
    const webSettings = webSettingsPart && webSettingsRoot
        ? parseWordWebSettings(webSettingsPart, webSettingsRoot)
        : undefined;
    const fontTablePart = relatedPart(relationships, '/fontTable', pkg, 'word/fontTable.xml');
    const fontTableDocument = fontTablePart ? parsePart(pkg, fontTablePart, schemaFamilies) : undefined;
    const fontTableRoot = fontTableDocument ? rootElement(fontTableDocument, 'fonts') : undefined;
    const fonts = fontTablePart && fontTableRoot
        ? parseWordFontTable(fontTableRoot, parseRelationships(pkg, fontTablePart), pkg, addResource)
        : [];
    const customXmlStores = parseWordCustomXmlStores(pkg);
    const bibliography = parseWordBibliography(pkg, documentPart);
    const trackChanges = wordToggleEnabled(directWordChild(settingsRoot, 'trackRevisions'))
        || (documentSettings?.documentProtection?.enforcement === true && documentSettings.documentProtection.edit === 'trackedChanges');
    const evenAndOddHeaders = wordToggleEnabled(directWordChild(settingsRoot, 'evenAndOddHeaders'));
    const defaultTabStop = points(wordAttribute(directWordChild(settingsRoot, 'defaultTabStop'), 'val')) ?? 36;
    const noteNumbering = parseWordNoteNumbering(settingsRoot);
    const characterSpacingControlValue = wordAttribute(directWordChild(settingsRoot, 'characterSpacingControl'), 'val');
    const characterSpacingControl = characterSpacingControlValue === 'doNotCompress'
        || characterSpacingControlValue === 'compressPunctuation'
        || characterSpacingControlValue === 'compressPunctuationAndJapaneseKana'
        ? characterSpacingControlValue
        : undefined;
    const context = {
        paragraphIndex: 0,
        sourceNodes,
        nativeParagraphIds: new WeakMap(),
        tableIndex: 0,
        rowIndex: 0,
        cellIndex: 0,
        fieldIndex: 0,
        mathIndex: 0,
        drawingIndex: 0,
        documentPart,
        pkg,
        addResource,
        styles: styleModel.styles,
        defaultParagraphStyle: styleModel.defaultParagraphStyle,
        defaultParagraph: styleModel.defaultParagraph,
        defaultRun: styleModel.defaultRun,
        themeFonts,
        numbering: numbering.levelsByInstance,
        listCounters: new Map(),
        contentControls: [],
        hiddenFieldText: new WeakSet(),
        fieldResultNodes: new WeakMap(),
        simpleFieldNodes: new WeakMap(),
        emptyFieldBoundaries: new WeakMap(),
        contentControlIds: new Map(),
        customXmlStores,
        bookmarks: [],
        openBookmarks: new Map(),
        wordPermissions: new Map(),
        fields: [],
        outline: [],
        commentRanges: new Map(),
        noteReferences: new Map(),
        schemaFamilies,
    };
    const background = directWordChild(root, 'background');
    const backgroundFill = background && descendantsByLocalName(background, 'fill')
        .find(node => node.name.namespaceUri === OOXML_NAMESPACE.vml);
    const backgroundId = relationshipAttribute(backgroundFill, 'id')
        ?? getOoxmlAttribute(backgroundFill, OOXML_NAMESPACE.officeVml, 'relid');
    const backgroundTarget = backgroundId && relationships.get(backgroundId);
    const backgroundImage = backgroundTarget?.type.endsWith('/image') && backgroundTarget.targetMode !== 'External'
        ? addResource(backgroundTarget.target) : undefined;
    const parsedBody = parseWordBody(body, relationships, context);
    const blocks = parsedBody.blocks;
    const contentsTables = collectWordContentsGroups(body).flatMap(group => {
        const start = context.nativeParagraphIds.get(group.start);
        const paragraphs = group.paragraphs.map(node => context.nativeParagraphIds.get(node)).filter(Boolean);
        if (!start || paragraphs.length !== group.paragraphs.length) return [];
        const props = group.start.children.find(node=>node.name?.localName==='pPr');
        const tab = props?.children.find(node=>node.name?.localName==='tabs')?.children.find(node=>node.name?.localName==='tab');
        const leader = tab?.attributes.find(a=>a.name?.localName==='leader')?.value;
        // A TOC containing only a cached placeholder has no tab stop yet. Once
        // real page fields exist, the absence of a tab preserves inline labels.
        const hasLabels = descendantsByLocalName(group.start, 'fldSimple')
            .some(field => /^PAGEREF\s/iu.test(wordAttribute(field, 'instr') ?? ''));
        const alignRight = tab?.attributes.some(a=>a.name?.localName==='val' && a.value==='right') ?? !hasLabels;
        return [{ leader, alignRight, id: 'word:contents:' + start, startParagraphId: start, paragraphIds: paragraphs,
            instruction: group.instruction, locked: group.locked, headingOptions: wordHeadingContentsOptions(group.instruction) }];
    });
    const legacyNumberingRevisions = [];
    const revisions = parseRevisionSummaries(body, sourceNodes, legacyNumberingRevisions);
    const sections = parsedBody.sections;
    const comments = parseComments(pkg, relationships, context);
    const people = readWordPeople(pkg, relationships);
    const tasks = parseCommentTasks(pkg, relationships, comments, context);
    const footnotes = parseNotes(pkg, relationships, context, 'footnotes', 'footnote');
    const endnotes = parseNotes(pkg, relationships, context, 'endnotes', 'endnote');
    const noteSpecialStories = [
        ...parseNoteSpecialStories(pkg, relationships, context, 'footnotes', 'footnote'),
        ...parseNoteSpecialStories(pkg, relationships, context, 'endnotes', 'endnote'),
    ];
    const glossary = parseWordGlossary(pkg, relationships, context);
    const styles = [...styleModel.styles.values()].map(({ summary }) => summary);
    const autoTextFields = context.fields.filter(field => field.sourcePartPath === documentPart && field.interactive?.kind === 'autoTextList');
    if (autoTextFields.length) {
        const paragraphStyles = new Map();
        const readParagraphStyles = items => {
            for (const item of items) {
                if (item.type === 'paragraph') paragraphStyles.set(item.id, item.styleId);
                else if (item.type === 'table') for (const row of item.rows) {
                    for (const cell of row.cells) readParagraphStyles(cell.blocks);
                }
            }
        };
        readParagraphStyles(blocks);
        for (const field of autoTextFields) {
            const entry = field.interactive;
            entry.options = wordFieldAutoTextOptions(entry, paragraphStyles.get(field.paragraphId), glossary, styles)
                .map(({ id, name }) => ({ id, name }));
        }
    }
    const databaseFields = scanWordDatabaseFields(body).map((group, ordinal) => {
        const declaration = readWordDatabaseInstruction(group.instruction);
        return { id: 'word:database:' + ordinal, cache:readFieldStamp(group.flag), ordinal, instruction: group.instruction, locked: group.locked,
            ...(declaration ? { name: declaration.name } : {}) };
    });
    return {
        trackChanges,
        documentPart,
        ...(databaseFields.length ? { databaseFields } : {}),
        pageBackground: resolveWordThemeColor(themePalette, wordAttribute(background, 'themeColor'),
            wordAttribute(background, 'themeTint'), wordAttribute(background, 'themeShade')) ?? wordAttribute(background, 'color'),
        pageBackgroundTheme: wordAttribute(background, 'themeColor'),
        ...(backgroundImage ? { pageBackgroundImage: {
            resourceId: backgroundImage,
            tile: getOoxmlAttribute(backgroundFill, undefined, 'type') === 'tile',
        } } : {}),
        evenAndOddHeaders,
        defaultTabStop,
        defaultLanguage: { language: context.defaultRun.language, eastAsia: context.defaultRun.eastAsiaLanguage, bidi: context.defaultRun.bidiLanguage },
        themeFonts: Object.fromEntries(['major','minor'].map(name => {
            const font = themeFonts[name];
            return [name, { ...font, scripts: Object.fromEntries(font.scripts) }];
        })),
        themePalette,
        ...(characterSpacingControl ? { characterSpacingControl } : {}),
        revisions,
        ...(legacyNumberingRevisions.length ? { legacyNumberingRevisions } : {}),
        pageLayout: sections.at(-1)?.pageLayout ?? parsePageLayout(lastWordDescendant(body, 'sectPr'), relationships, context),
        blocks,
        styles,
        ...(styleModel.styleSheet ? { styleSheet: styleModel.styleSheet } : {}),
        ...(styleModel.latentStyles ? { latentStyles: styleModel.latentStyles } : {}),
        ...(numbering.summary ? { numbering: numbering.summary } : {}),
        sections,
        comments,
        ...(people ? { people } : {}),
        tasks,
        footnotes,
        endnotes,
        noteSpecialStories,
        ...(noteNumbering ? { noteNumbering } : {}),
        contentControls: context.contentControls,
        customXmlParts: customXmlStores.map(summarizeWordCustomXmlStore),
        bookmarks: context.bookmarks,
        editableRanges: [...context.wordPermissions.values()].filter(range => range.end && !range.duplicate),
        fields: context.fields,
        ...(contentsTables.length ? { contentsTables } : {}),
        ...(bibliography ? { bibliography } : {}),
        outline: context.outline,
        ...(documentSettings ? { settings: documentSettings } : {}),
        ...(mailMergeSource ? { mailMergeSource } : {}),
        ...(mathProperties ? { mathSettings: parseOfficeMathElement(mathProperties) } : {}),
        ...(webSettings ? { webSettings } : {}),
        fonts,
        ...(fontTableRoot ? { fontTableAst: wordInfrastructureAst(fontTableRoot) } : {}),
        glossary,
        extensions: parseWordExtensions(pkg),
        documentFamily,
        compatibility: { alternateContent, unrecognizedMarkup: [...unrecognizedMarkup.values()] },
        schemaFamilies,
    };
}

function parseWordGlossary(pkg, documentRelationships, context) {
    const partPath = relatedPart(documentRelationships, '/glossaryDocument', pkg, 'word/glossary/document.xml');
    if (!partPath)
        return [];
    const document = parsePart(pkg, partPath, context.schemaFamilies);
    const root = rootElement(document, 'glossaryDocument');
    const relationships = parseRelationships(pkg, partPath);
    const parts = directWordChild(root, 'docParts');
    return directWordChildren(parts, 'docPart').map((part, index) => {
        const properties = directWordChild(part, 'docPartPr');
        const category = directWordChild(properties, 'category');
        const body = directWordChild(part, 'docPartBody');
        return {
            id: `word:glossary:${index}`,
            partPath,
            name: wordAttribute(directWordChild(properties, 'name'), 'val') ?? `Glossary ${index + 1}`,
            ...optional('styleId', wordAttribute(directWordChild(properties, 'style'), 'val')),
            ...optional('gallery', wordAttribute(directWordChild(category, 'gallery'), 'val')),
            ...optional('category', wordAttribute(directWordChild(category, 'name'), 'val')),
            types: directWordChildren(directWordChild(properties, 'types'), 'type')
                .flatMap((element) => {
                const value = wordAttribute(element, 'val');
                return value ? [value] : [];
            }),
            behaviors: directWordChildren(directWordChild(properties, 'behaviors'), 'behavior')
                .flatMap((element) => {
                const value = wordAttribute(element, 'val');
                return value ? [value] : [];
            }),
            ...optional('description', wordAttribute(directWordChild(properties, 'description'), 'val')),
            ...optional('guid', wordAttribute(directWordChild(properties, 'guid'), 'val')),
            blocks: body ? parseWordBlocks(body.children, relationships, context, undefined, partPath) : [],
        };
    });
}

function parseRevisionSummaries(body, sourceNodes, legacyNumberingRevisions) {
    const output = [];
    const movePairs = parseWordMovePairMetadata(body);
    let paragraphIndex = 0;
    const visitRevisionNodes = (parent, currentParagraphId, previousParent) => {
        for (const child of parent.children) {
            if (child.kind !== 'element')
                continue;
            const paragraphId = isWord(child, 'p')
                ? paragraphIdentifier(child, sourceNodes?.get(child)?.index ?? paragraphIndex++)
                : currentParagraphId;
            if (legacyNumberingRevisions && isWord(child, 'numberingChange') && (isWord(parent, 'numPr') || isWord(parent, 'fldChar'))) {
                legacyNumberingRevisions.push({
                    kind: isWord(parent, 'numPr') ? 'paragraph' : 'field',
                    ...optional('id', wordAttribute(child, 'id')),
                    ...optional('author', wordAttribute(child, 'author')),
                    ...optional('date', wordAttribute(child, 'date')),
                    ...optional('original', wordAttribute(child, 'original')),
                    ...optional('paragraphId', paragraphId),
                });
            }
            const type = revisionSummaryType(child, parent, previousParent);
            const id = type ? wordAttribute(child, 'id') : undefined;
            if (type && id) {
                const text = revisionSummaryText(child);
                const previous = child.name.localName.endsWith('PrChange') && directWordChild(child, parent.name.localName);
                output.push({
                    id,
                    type,
                    ...optional('author', wordAttribute(child, 'author')),
                    ...optional('date', wordAttribute(child, 'date')),
                    ...optional('paragraphId', paragraphId),
                    ...(text ? { text } : {}),
                    ...(previous ? { previousProperties: wordInfrastructureAst(previous) } : {}),
                    ...(movePairs.get(id) ?? {}),
                });
            }
            visitRevisionNodes(child, paragraphId, parent);
        }
    };
    visitRevisionNodes(body);
    return deduplicateWordStructuralRevisionSummaries(collapseWordMoveRevisionSummaries(output));
}

function deduplicateWordStructuralRevisionSummaries(revisions) {
    const structural = new Set(['row-insert', 'row-delete', 'cell-insert', 'cell-delete']);
    const seen = new Set();
    return revisions.filter((revision) => {
        if (!structural.has(revision.type))
            return true;
        const key = `${revision.type}:${revision.id}`;
        if (seen.has(key))
            return false;
        seen.add(key);
        return true;
    });
}

function collapseWordMoveRevisionSummaries(revisions) {
    const output = [];
    const handledMoves = new Set();
    for (const revision of revisions) {
        if (!revision.moveName) {
            output.push(revision);
            continue;
        }
        if (handledMoves.has(revision.moveName))
            continue;
        handledMoves.add(revision.moveName);
        const members = revisions.filter(({ moveName }) => moveName === revision.moveName);
        const source = collapseWordMoveRevisionSide(members, 'move-from');
        const destination = collapseWordMoveRevisionSide(members, 'move-to');
        if (source && destination) {
            output.push({ ...source, pairedRevisionId: destination.id }, { ...destination, pairedRevisionId: source.id });
        }
        else {
            output.push(...members);
        }
    }
    return output;
}

function collapseWordMoveRevisionSide(revisions, type) {
    const members = revisions.filter((revision) => revision.type === type);
    if (members.length === 0)
        return undefined;
    const representative = members.find(({ text }) => Boolean(text)) ?? members[0];
    const byParagraph = new Map();
    for (const [index, member] of members.entries()) {
        if (!member.text)
            continue;
        const key = member.paragraphId ?? `revision:${index}`;
        byParagraph.set(key, `${byParagraph.get(key) ?? ''}${member.text}`);
    }
    const text = [...byParagraph.values()].join('\n');
    return {
        ...representative,
        type,
        moveMembers: members.map(({ id, author, paragraphId }) => ({ id, author, paragraphId })),
        ...(text ? { text } : {}),
    };
}

function parseWordMovePairMetadata(body) {
    const output = new Map();
    for (const group of completeWordMovePairs(collectWordMoveRanges(body))) {
        for (const range of group) {
            for (const id of range.revisionIds) output.set(id, { moveName: range.name });
        }
    }
    return output;
}

function revisionSummaryType(element, parent, previousParent) {
    if (!wordNamespaces.has(element.name.namespaceUri))
        return undefined;
    if (previousParent && isWord(previousParent, 'pPr') && isWord(parent, 'rPr')) {
        if (isWord(element, 'ins')) return 'paragraph-insert';
        if (isWord(element, 'del')) return 'paragraph-delete';
    }
    if (parent.kind === 'element' && isWord(parent, 'trPr')) {
        if (element.name.localName === 'ins')
            return 'row-insert';
        if (element.name.localName === 'del')
            return 'row-delete';
    }
    if (element.name.localName === 'cellIns')
        return 'cell-insert';
    if (element.name.localName === 'cellDel')
        return 'cell-delete';
    const types = {
        ins: 'insert',
        del: 'delete',
        moveFrom: 'move-from',
        moveTo: 'move-to',
        rPrChange: 'run-format',
        pPrChange: 'paragraph-format',
        tblPrChange: 'table-format',
        trPrChange: 'row-format',
        tcPrChange: 'cell-format',
        sectPrChange: 'section-format',
    };
    return types[element.name.localName];
}

function wordRevisionMarkers(properties, previousParent) {
    return (properties?.children ?? []).flatMap(marker => {
        if (marker.kind !== 'element') return [];
        const type = revisionSummaryType(marker, properties, previousParent);
        const id = type && wordAttribute(marker, 'id');
        return id ? [{ id, type, ...optional('author', wordAttribute(marker, 'author')) }] : [];
    });
}

function revisionSummaryText(element) {
    if (element.name.localName.endsWith('PrChange'))
        return '';
    return descendantsByLocalName(element, 't')
        .concat(descendantsByLocalName(element, 'delText'))
        .map(elementText)
        .join('');
}

function wordToggleEnabled(element) {
    if (!element)
        return false;
    const value = wordAttribute(element, 'val');
    return value === undefined || wordBoolean(value, element.name.namespaceUri) === true;
}

function parseStyles(document, themeFonts, partPath) {
    if (!document)
        return {
            styles: new Map(),
            defaultParagraphStyle: undefined,
            defaultParagraph: {},
            defaultRun: {},
        };
    const root = rootElement(document, 'styles');
    const latentStyles = parseLatentStyles(directWordChild(root, 'latentStyles'));
    const latentByName = new Map(latentStyles?.exceptions.map((exception) => [exception.name, exception]) ?? []);
    const defaults = directWordChild(root, 'docDefaults');
    const defaultProperties = parseStylePropertySet(defaults, true);
    const defaultParagraph = parseParagraphProperties(directWordChild(directWordChild(defaults, 'pPrDefault'), 'pPr'));
    const defaultRun = parseRunProperties(directWordChild(directWordChild(defaults, 'rPrDefault'), 'rPr'), themeFonts);
    const raw = new Map();
    const duplicates = new Set();
    let defaultParagraphStyleId;
    for (const style of directWordChildren(root, 'style')) {
        const id = wordAttribute(style, 'styleId');
        const type = wordAttribute(style, 'type');
        const defaultStyle = wordAttribute(style, 'default');
        const customStyle = wordAttribute(style, 'customStyle');
        if (!id || !isStyleType(type))
            continue;
        if (type === 'paragraph' && wordBooleanValue(defaultStyle)) {
            defaultParagraphStyleId = id;
        }
        const name = wordAttribute(directWordChild(style, 'name'), 'val') ?? id;
        const latent = latentByName.get(name) ?? latentByName.get(id);
        const outlineLevel = numberAttribute(directWordChild(directWordChild(style, 'pPr'), 'outlineLvl'), 'val');
        const directProperties = parseStylePropertySet(style);
        if (raw.has(id)) duplicates.add(id);
        raw.set(id, {
            summary: {
                id,
                type,
                name,
                ...(latent ? latentStyleSummary(latent) : {}),
                ...optional('basedOn', wordAttribute(directWordChild(style, 'basedOn'), 'val')),
                ...optional('next', wordAttribute(directWordChild(style, 'next'), 'val')),
                ...optional('link', wordAttribute(directWordChild(style, 'link'), 'val')),
                ...(outlineLevel !== undefined ? { outlineLevel } : {}),
                ...(defaultStyle === undefined ? {} : { default: wordBooleanValue(defaultStyle) }),
                ...(customStyle === undefined ? {} : { customStyle: wordBooleanValue(customStyle) }),
                ...styleToggleSummary(style, 'qFormat', 'quickFormat'),
                ...Object.assign({}, ...['autoRedefine', 'hidden', 'semiHidden', 'unhideWhenUsed', 'locked',
                    'personal', 'personalCompose', 'personalReply'].map(key => styleToggleSummary(style, key, key))),
                ...optionalNumberSummary('priority', numberAttribute(directWordChild(style, 'uiPriority'), 'val')),
            },
            paragraph: parseParagraphProperties(directWordChild(style, 'pPr')),
            run: parseRunProperties(directWordChild(style, 'rPr'), themeFonts),
            ...(type === 'table' ? { table: parseTableStyle(style, themeFonts) } : {}),
            directProperties,
            computedProperties: directProperties,
        });
    }
    const graph = new Map([...raw].map(([id, style]) => [id, style.summary]));
    // Retain malformed source nodes for round trips. Resolve the same final
    // declaration as before, but make every ambiguous or ignored edge visible.
    for (const [id, summary] of graph) {
        if (duplicates.has(id)) summary.duplicateId = true;
        const base = summary.basedOn;
        if (base !== undefined && !graph.has(base)) summary.missingParent = base;
        else if (base !== undefined && graph.get(base).type !== summary.type) summary.invalidParentType = base;
        if (summary.next !== undefined && graph.get(summary.next)?.type !== 'paragraph') summary.invalidNext = summary.next;
        const linkedType = summary.type === 'paragraph' ? 'character' : summary.type === 'character' ? 'paragraph' : undefined;
        if (summary.link !== undefined && (!linkedType || graph.get(summary.link)?.type !== linkedType))
            summary.invalidLink = summary.link;
    }
    const inheritanceCycles = wordStyleInheritanceCycles(graph);
    const cyclic = new Set(inheritanceCycles.flat());
    const parent = id => cyclic.has(id) ? undefined : effectiveWordStyleParent(graph, id);
    const resolved = new Map();
    for (const id of raw.keys()) {
        const unresolved = [];
        for (let current = id; current !== undefined && !resolved.has(current); current = parent(current)) unresolved.push(current);
        for (const current of unresolved.reverse()) {
            const own = raw.get(current);
            const base = resolved.get(parent(current));
            const outlineLevel = own.summary.outlineLevel ?? base?.summary.outlineLevel;
            resolved.set(current, {
                summary: { ...own.summary, ...optional('outlineLevel', outlineLevel), ...(cyclic.has(current) ? { inheritanceCycle: true } : {}) },
                paragraph: mergeParagraphFormats(base?.paragraph, own.paragraph),
                run: { ...(base?.run ?? {}), ...own.run },
                ...((base?.table || own.table) ? { table: mergeTableStyle(base?.table, own.table) } : {}),
                directProperties: own.directProperties,
                computedProperties: mergeStylePropertySets(defaultProperties, base?.computedProperties, own.directProperties),
            });
        }
    }
    const styleSheet = {
        partPath: partPath ?? 'word/styles.xml',
        ast: wordInfrastructureAst(root),
        documentDefaults: defaultProperties,
        ...(inheritanceCycles.length ? { inheritanceCycles } : {}),
        styles: [...raw.keys()].flatMap((id) => {
            const style = resolved.get(id);
            if (!style)
                return [];
            const type = style.summary.type;
            const linked = resolved.get(style.summary.link);
            const linkedType = type === 'paragraph' ? 'character' : type === 'character' ? 'paragraph' : undefined;
            const next = resolved.get(style.summary.next);
            return [{
                    ...style.summary,
                    ...(linked && linked.summary.type === linkedType ? { linkedStyle: {
                            id: linked.summary.id,
                            type: linked.summary.type,
                            name: linked.summary.name,
                        } } : {}),
                    ...(type === 'paragraph' ? { nextStyle: next?.summary.type === 'paragraph' ? next.summary.id : id } : {}),
                    direct: style.directProperties,
                    computed: style.computedProperties,
                    paragraphFormat: raw.get(id).paragraph,
                    runFormat: raw.get(id).run,
                }];
        }),
    };
    return {
        styles: resolved,
        defaultParagraphStyle: resolved.get(defaultParagraphStyleId ?? 'Normal'),
        defaultParagraph,
        defaultRun,
        ...(latentStyles ? { latentStyles } : {}),
        styleSheet,
    };
}

function parseStylePropertySet(source, documentDefaults = false) {
    if (!source)
        return {};
    const property = (name) => documentDefaults
        ? directWordChild(directWordChild(source, `${name}Default`), name)
        : directWordChild(source, name);
    const direct = {
        ...optionalStyleProperty('paragraph', property('pPr')),
        ...optionalStyleProperty('run', property('rPr')),
        ...optionalStyleProperty('table', property('tblPr')),
        ...optionalStyleProperty('row', property('trPr')),
        ...optionalStyleProperty('cell', property('tcPr')),
    };
    if (documentDefaults)
        return direct;
    const conditions = directWordChildren(source, 'tblStylePr').flatMap((condition) => {
        const type = wordAttribute(condition, 'type');
        if (!type)
            return [];
        const properties = parseStylePropertySet(condition);
        return [{ type, direct: properties, computed: properties }];
    });
    return conditions.length > 0 ? { ...direct, conditions } : direct;
}

function optionalStyleProperty(key, element) {
    return element ? { [key]: wordInfrastructureAst(element) } : {};
}

function mergeStylePropertySets(...sets) {
    const merged = {};
    const keys = ['paragraph', 'run', 'table', 'row', 'cell'];
    const conditions = new Map();
    for (const set of sets) {
        if (!set)
            continue;
        for (const key of keys) {
            const value = set[key];
            if (value)
                merged[key] = mergeStylePropertyElements(merged[key], value);
        }
        for (const condition of set.conditions ?? []) {
            const previous = conditions.get(condition.type);
            conditions.set(condition.type, {
                type: condition.type,
                direct: condition.direct,
                computed: mergeStylePropertySets(previous?.computed, condition.computed),
            });
        }
    }
    if (conditions.size > 0)
        merged.conditions = [...conditions.values()];
    return merged;
}

function mergeStylePropertyElements(inherited, own) {
    if (!inherited || inherited.namespaceUri !== own.namespaceUri || inherited.name !== own.name)
        return own;
    const attributes = new Map(inherited.attributes.map((attribute) => [
        `${attribute.namespaceUri}\u0000${attribute.name}`,
        attribute,
    ]));
    for (const attribute of own.attributes) {
        attributes.set(`${attribute.namespaceUri}\u0000${attribute.name}`, attribute);
    }
    const children = [...inherited.children];
    for (const child of own.children) {
        if (child.kind === 'text') {
            const firstText = children.findIndex((candidate) => candidate.kind === 'text');
            if (firstText >= 0)
                children[firstText] = child;
            else
                children.push(child);
            continue;
        }
        const identity = stylePropertyElementIdentity(child);
        const index = children.findIndex((candidate) => candidate.kind === 'element' && stylePropertyElementIdentity(candidate) === identity);
        const inheritedChild = index >= 0 ? children[index] : undefined;
        if (inheritedChild?.kind === 'element') {
            children[index] = mergeStylePropertyElements(inheritedChild, child);
        }
        else {
            children.push(child);
        }
    }
    return {
        kind: 'element',
        name: own.name,
        namespaceUri: own.namespaceUri,
        attributes: [...attributes.values()],
        children,
    };
}

function stylePropertyElementIdentity(element) {
    const discriminator = element.name === 'tab'
        ? element.attributes.find(({ name }) => name === 'pos')?.value
        : element.name === 'tblStylePr'
            ? element.attributes.find(({ name }) => name === 'type')?.value
            : undefined;
    return `${element.namespaceUri}\u0000${element.name}\u0000${discriminator ?? ''}`;
}

function resolveLinkedStyle(styles, id, expectedType) {
    const selected = styles.get(id);
    if (!selected)
        return undefined;
    if (selected.summary.type === expectedType)
        return selected;
    if (!['paragraph', 'character'].includes(selected.summary.type) || !['paragraph', 'character'].includes(expectedType)) return undefined;
    const linked = selected.summary.link ? styles.get(selected.summary.link) : undefined;
    return linked?.summary.type === expectedType ? linked : undefined;
}

function parseLatentStyles(element) {
    if (!element)
        return undefined;
    return {
        ...optionalNumberSummary('count', numberAttribute(element, 'count')),
        defaults: {
            ...optionalOnOffAttribute(element, 'defLockedState', 'locked'),
            ...optionalNumberSummary('priority', numberAttribute(element, 'defUIPriority')),
            ...optionalOnOffAttribute(element, 'defSemiHidden', 'semiHidden'),
            ...optionalOnOffAttribute(element, 'defUnhideWhenUsed', 'unhideWhenUsed'),
            ...optionalOnOffAttribute(element, 'defQFormat', 'quickFormat'),
        },
        exceptions: directWordChildren(element, 'lsdException').flatMap((exception) => {
            const name = wordAttribute(exception, 'name');
            if (!name)
                return [];
            return [{
                    name,
                    ...optionalOnOffAttribute(exception, 'locked', 'locked'),
                    ...optionalNumberSummary('priority', numberAttribute(exception, 'uiPriority')),
                    ...optionalOnOffAttribute(exception, 'semiHidden', 'semiHidden'),
                    ...optionalOnOffAttribute(exception, 'unhideWhenUsed', 'unhideWhenUsed'),
                    ...optionalOnOffAttribute(exception, 'qFormat', 'quickFormat'),
                }];
        }),
    };
}

function latentStyleSummary(latent) {
    const { name: _name, ...properties } = latent;
    return properties;
}

function optionalOnOffAttribute(element, attributeName, key) {
    return optional(key, wordBoolean(wordAttribute(element, attributeName), element?.name.namespaceUri));
}

function wordBooleanValue(value) {
    return value !== undefined && !['0', 'false', 'off'].includes(value.toLowerCase());
}

function styleToggleSummary(style, elementName, key) {
    const element = directWordChild(style, elementName);
    return element ? { [key]: wordToggleEnabled(element) } : {};
}

function optionalNumberSummary(key, value) {
    return value === undefined ? {} : { [key]: value };
}

function parseTableStyle(style, themeFonts) {
    const conditions = new Map();
    for (const conditional of directWordChildren(style, 'tblStylePr')) {
        const type = wordAttribute(conditional, 'type');
        if (!type)
            continue;
        conditions.set(type, {
            paragraph: parseParagraphProperties(directWordChild(conditional, 'pPr')),
            run: parseRunProperties(directWordChild(conditional, 'rPr'), themeFonts),
            table: parseTableSurface(directWordChild(conditional, 'tblPr')),
            row: parseTableRowSurface(directWordChild(conditional, 'trPr')),
            cell: parseTableCellSurface(directWordChild(conditional, 'tcPr')),
            conditions: new Map(),
        });
    }
    return {
        paragraph: parseParagraphProperties(directWordChild(style, 'pPr')),
        run: parseRunProperties(directWordChild(style, 'rPr'), themeFonts),
        table: parseTableSurface(directWordChild(style, 'tblPr')),
        row: parseTableRowSurface(directWordChild(style, 'trPr')),
        cell: parseTableCellSurface(directWordChild(style, 'tcPr')),
        conditions,
    };
}

function mergeTableStyle(base, own) {
    const conditions = new Map(base?.conditions ?? []);
    for (const [type, condition] of own?.conditions ?? []) {
        conditions.set(type, mergeTableStyle(conditions.get(type), condition));
    }
    return {
        paragraph: mergeParagraphFormats(base?.paragraph, own?.paragraph),
        run: { ...(base?.run ?? {}), ...(own?.run ?? {}) },
        table: mergeTableSurface(base?.table, own?.table),
        row: { ...(base?.row ?? {}), ...(own?.row ?? {}) },
        cell: mergeTableCellSurface(base?.cell, own?.cell),
        conditions,
    };
}

function mergeTableSurface(base, own) {
    return {
        ...(base ?? {}),
        ...(own ?? {}),
        ...((base?.borders || own?.borders) ? { borders: { ...(base?.borders ?? {}), ...(own?.borders ?? {}) } } : {}),
        ...((base?.cellMargins || own?.cellMargins) ? { cellMargins: { ...base?.cellMargins, ...own?.cellMargins } } : {}),
    };
}

function mergeTableCellSurface(base, own) {
    return {
        ...(base ?? {}),
        ...(own ?? {}),
        ...((base?.borders || own?.borders) ? { borders: { ...(base?.borders ?? {}), ...(own?.borders ?? {}) } } : {}),
        ...((base?.margins || own?.margins) ? { margins: { ...(base?.margins ?? {}), ...(own?.margins ?? {}) } } : {}),
    };
}

function parseNumbering(document, relationships, addResource, themeFonts, partPath) {
    const levelsByInstance = new Map();
    if (!document)
        return { levelsByInstance };
    const root = rootElement(document, 'numbering');
    const pictures = new Map();
    for (const picture of directWordChildren(root, 'numPicBullet')) {
        const id = wordAttribute(picture, 'numPicBulletId');
        const blip = descendantsByLocalName(picture, 'blip')[0];
        const imageData = descendantsByLocalName(picture, 'imagedata')[0];
        const relationshipId = relationshipAttribute(blip, 'embed')
            ?? relationshipAttribute(blip, 'link')
            ?? relationshipAttribute(imageData, 'id');
        const target = relationshipId ? relationships.get(relationshipId)?.target : undefined;
        const resourceId = target ? addResource(target) : '';
        if (!id || !resourceId)
            continue;
        const extent = descendantsByLocalName(picture, 'extent')
            .find((element) => getOoxmlAttribute(element, undefined, 'cx'));
        const shape = descendantsByLocalName(picture, 'shape')[0];
        const shapeStyle = parseVmlStyle(getOoxmlAttribute(shape, undefined, 'style'));
        const width = emuPoints(getOoxmlAttribute(extent, undefined, 'cx'))
            ?? vmlStyleLength(shapeStyle, 'width');
        const height = emuPoints(getOoxmlAttribute(extent, undefined, 'cy'))
            ?? vmlStyleLength(shapeStyle, 'height');
        pictures.set(id, {
            id,
            kind: 'picture',
            resourceId,
            ...(width !== undefined ? { width } : {}),
            ...(height !== undefined ? { height } : {}),
        });
    }
    const abstracts = new Map();
    for (const abstract of directWordChildren(root, 'abstractNum')) {
        const id = wordAttribute(abstract, 'abstractNumId');
        if (!id)
            continue;
        const levels = new Map();
        for (const level of directWordChildren(abstract, 'lvl')) {
            const index = numberingLevelIndex(level);
            if (index === undefined) continue;
            levels.set(index, parseNumberingLevel(level, index, pictures, themeFonts));
        }
        abstracts.set(id, { id, levels,
            ...optional('name', wordAttribute(directWordChild(abstract, 'name'), 'val')),
            ...optional('multiLevelType', wordAttribute(directWordChild(abstract, 'multiLevelType'), 'val')),
            ...optional('styleLink', wordAttribute(directWordChild(abstract, 'styleLink'), 'val')),
            ...optional('numberingStyleLink', wordAttribute(directWordChild(abstract, 'numStyleLink'), 'val')),
        });
    }
    const instances = [];
    for (const num of directWordChildren(root, 'num')) {
        const id = wordAttribute(num, 'numId');
        const abstractId = wordAttribute(directWordChild(num, 'abstractNumId'), 'val');
        const abstract = abstractId ? abstracts.get(abstractId) : undefined;
        if (!id || id === '0' || !abstractId)
            continue;
        const levels = new Map(abstract?.levels);
        const overrides = [];
        for (const override of directWordChildren(num, 'lvlOverride')) {
            const index = numberingLevelIndex(override);
            if (index === undefined) continue;
            const ownLevel = directWordChild(override, 'lvl');
            const level = ownLevel && parseNumberingLevel(ownLevel, index, pictures, themeFonts);
            const startOverride = numberAttribute(directWordChild(override, 'startOverride'), 'val');
            const base = level ?? levels.get(index);
            overrides.push({ index, ...optional('startOverride', startOverride), ...(level ? { level } : {}) });
            if (!base) continue;
            levels.set(index, {
                ...base,
                ...(startOverride !== undefined ? { start: startOverride } : {}),
            });
        }
        levelsByInstance.set(id, levels);
        instances.push({ id, abstractId, overrides, levels: [...levels.values()] });
    }
    return { levelsByInstance, summary: { partPath, pictures: [...pictures.values()], instances,
        abstracts: [...abstracts.values()].map(entry => ({ ...entry, levels: [...entry.levels.values()] })),
    } };
}

function numberingLevelIndex(node) {
    const level = numberAttribute(node, 'ilvl');
    return Number.isInteger(level) && level >= 0 && level <= 8 ? level : undefined;
}

function parseNumberingLevel(level, index, pictures, themeFonts) {
    const restart = numberAttribute(directWordChild(level, 'lvlRestart'), 'val');
    const numberFormat = directWordChild(level, 'numFmt');
    const pictureId = wordAttribute(directWordChild(level, 'lvlPicBulletId'), 'val');
    const picture = pictureId ? pictures.get(pictureId) : undefined;
    const textStyle = parseRunProperties(directWordChild(level, 'rPr'), themeFonts);
    const label = directWordChild(level, 'lvlText');
    const legacyLevel = directWordChild(level, 'legacy');
    const legacySpacing = wordAttribute(legacyLevel, 'legacySpace');
    const legacyIndents = wordAttribute(legacyLevel, 'legacyIndent');
    const legacy = legacyLevel ? {
        ...optionalOnOffAttribute(legacyLevel, 'legacy', 'enabled'),
        ...optional('space', legacySpacing), ...optional('spacePoints', points(legacySpacing)),
        ...optional('indent', legacyIndents), ...optional('indentPoints', points(legacyIndents)),
    } : undefined;
    return {
        index,
        format: wordAttribute(numberFormat, 'val') ?? 'decimal',
        ...optional('customFormat', wordAttribute(numberFormat, 'format')),
        ...optional('legacy', legacy),
        levelText: wordBooleanValue(wordAttribute(label, 'null')) ? '' : wordAttribute(label, 'val') ?? '',
        start: numberAttribute(directWordChild(level, 'start'), 'val') ?? 0,
        ...(restart === 0 || Number.isInteger(restart) && restart >= 1 && restart <= index
            ? { restartAfterLevel: restart === 0 ? null : restart - 1 } : {}),
        suffix: wordAttribute(directWordChild(level, 'suff'), 'val') ?? 'tab',
        ...optional('alignment', wordAttribute(directWordChild(level, 'lvlJc'), 'val')),
        ...optional('paragraphStyleId', wordAttribute(directWordChild(level, 'pStyle'), 'val')),
        ...(wordToggleEnabled(directWordChild(level, 'isLgl')) ? { legal: true } : {}),
        paragraphFormat: parseParagraphProperties(directWordChild(level, 'pPr')),
        ...(picture ? { picture } : {}),
        ...(Object.keys(textStyle).length > 0 ? { textStyle } : {}),
    };
}

function parseWordBlocks(nodes, relationships, context, tableTextStyle, sourcePartPath = context.documentPart, location = {}) {
    const blocks = [];
    for (const node of nodes) {
        if (node.kind !== 'element')
            continue;
        if (isWord(node, 'p'))
            blocks.push(...parseParagraph(node, relationships, context, tableTextStyle, sourcePartPath, location));
        else if (isWord(node, 'tbl'))
            blocks.push(parseTable(node, relationships, context, sourcePartPath, location));
        else if (isWord(node, 'altChunk')) {
            const chunk = parseAltChunk(node, relationships, context);
            if (chunk)
                blocks.push(chunk);
        }
        else if (isWord(node, 'sdt')) {
            const control = registerContentControl(node, context, sourcePartPath, location);
            const content = directWordChild(node, 'sdtContent');
            if (content) {
                if (control.type === 'repeating-section') {
                    const items = directWordChildren(content, 'sdt');
                    for (let itemIndex = 0; itemIndex < items.length; itemIndex += 1) {
                        blocks.push(...parseWordBlocks([items[itemIndex]], relationships, context, tableTextStyle, sourcePartPath, {
                            ...location,
                            parentContentControlId: control.contentControlId,
                            repeatingSectionParentId: control.contentControlId,
                            repeatingSectionItemIndex: itemIndex,
                        }));
                    }
                }
                else {
                    blocks.push(...parseWordBlocks(content.children, relationships, context, tableTextStyle, sourcePartPath, {
                        ...location, parentContentControlId: control.contentControlId,
                    }));
                }
            }
        }
        else if (['customXml', 'smartTag', 'ins', 'del', 'moveFrom', 'moveTo'].some((name) => isWord(node, name))) {
            const children = parseWordBlocks(node.children, relationships, context, tableTextStyle, sourcePartPath, location);
            const type = revisionKind(node);
            const id = type && wordAttribute(node, 'id');
            if (id) {
                const mark = { id, type, ...optional('author', wordAttribute(node, 'author')) };
                for (const child of children) {
                    child.reviewContainers = [...(child.reviewContainers ?? []), mark];
                }
            }
            blocks.push(...children);
        }
    }
    return blocks;
}

function parseAltChunk(element, relationships, context) {
    const relationshipId = relationshipAttribute(element, 'id');
    const relationship = relationshipId ? relationships.get(relationshipId) : undefined;
    if (!relationshipId || !relationship || relationship.targetMode === 'External'
        || !relationship.type.endsWith('/aFChunk') || !context.pkg.hasPart(relationship.target))
        return undefined;
    const source = parseWordAltChunkSource(context.pkg, relationship.target);
    const paragraph = runs => ({ type: 'paragraph', text: runs.map(run => run.text).join(''), runs });
    const blocks = source.materialized.map(block => {
        if (block.type === 'table') return { type: 'table', rows: block.rows.map(row => ({
            cells: row.map(runs => ({ blocks: [paragraph(runs)] })),
        })) };
        const heading = /^Heading([1-9])$/u.exec(block.styleId ?? '');
        const runs = heading ? block.runs.map(run => ({ bold: true, fontSize: Math.max(12, 22 - Number(heading[1]) * 2), ...run })) : block.runs;
        return { ...block, ...paragraph(runs), ...(block.listType === 'bullet' ? { listMarker: { text: '•' } } : {}) };
    });
    return {
        type: 'alt-chunk',
        id: `word:alt-chunk:${relationshipId}`,
        relationshipId,
        partPath: relationship.target,
        sourceResourceId: context.addResource(relationship.target),
        contentType: source.contentType,
        sourceKind: source.sourceKind,
        matchSource: wordToggleEnabled(directWordChild(directWordChild(element, 'altChunkPr'), 'matchSrc')),
        materializable: source.materializable,
        ...optional('recovery', source.recovery),
        text: source.text,
        sourceAst: source.sourceAst,
        blocks,
    };
}

// Only immutable style/relationship dependencies are retained. Keeping the full parser
// context here would also retain counters, the original package and every previous draft.
const inlineIds = new WeakMap();
const inlineInputs = new WeakMap();
function bindParagraphInputs(runs, entry) {
    inlineInputs.set(runs, entry);
    bindWordFormatSources(runs, entry.input);
}

export function inlineParagraphId(source) { return inlineIds.get(source); }
export function inlineParagraphInput(source, paragraph) {
    const entry = inlineInputs.get(paragraph.runs);
    if (!entry?.source || entry.source !== source || entry.input.id !== paragraph.id) return;
    return entry.input;
}

export function projectEditedInlineParagraph(source, input, propertiesChanged = false, literal) {
    // Reuse unchanged runs only when native and projected run boundaries
    // matched one-for-one. Read the text from the new immutable AST leaf.
    if (literal && !propertiesChanged) {
        const [runIndex, textIndex, childIndex] = literal.path;
        const value = source.children[runIndex].children[textIndex].children[childIndex].value;
        const { previous, runIndex: index, offset, limit } = literal;
        const runs = [...previous.runs];
        runs[index] = { ...runs[index], text: value };
        const text = runs.length === 1 ? value : previous.text.slice(0,offset) + value + previous.text.slice(limit);
        inlineIds.set(source, input.id);
        bindParagraphInputs(runs, { source, input });
        return { runs, text };
    }
    const { paragraphRun, relationships, styles, themeFonts, documentPart } = input;
    const inline = parseInlineNodes(source.children, {
        paragraphRun, relationships,
        hardBreaks: new Map(wordHardBreaks(source).map(({ node }, index) => [node, index])),
    }, { documentPart, styles, themeFonts, hiddenFieldText: new WeakSet(), fieldResultNodes: new WeakMap() });
    inlineIds.set(source, input.id);
    bindParagraphInputs(inline.runs, { source, input });
    const result = { runs: inline.runs, text: inline.runs.map(run => run.text).join('') };
    if (!propertiesChanged) return result;
    const directParagraphFormat = parseParagraphProperties(directWordChild(source, 'pPr'));
    return { ...result, directParagraphFormat, paragraphFormat: mergeParagraphFormats(...input.formatSources, directParagraphFormat) };
}

function parseParagraph(paragraph, relationships, context, tableTextStyle, sourcePartPath = context.documentPart, location = {}) {
    const index = context.paragraphIndex++;
    const anchor = context.sourceNodes.get(paragraph);
    const id = paragraphIdentifier(paragraph, anchor?.index ?? index);
    context.nativeParagraphIds.set(paragraph, id);
    registerBookmarks(paragraph, id, context);
    if (sourcePartPath === context.documentPart) registerWordPermissionRanges(paragraph, id, context.wordPermissions);
    if (sourcePartPath === context.documentPart)
        registerCommentRanges(paragraph, id, context);
    registerNoteReferences(paragraph, id, context);
    registerFields(paragraph, id, context, sourcePartPath);
    const properties = directWordChild(paragraph, 'pPr');
    const directProperties = parseParagraphProperties(properties);
    const reviewMarkers = [...wordRevisionMarkers(properties), ...wordRevisionMarkers(directWordChild(properties, 'rPr'), properties)];
    const styleId = directProperties.styleId;
    const style = styleId
        ? resolveLinkedStyle(context.styles, styleId, 'paragraph')
        : context.defaultParagraphStyle;
    const numberingId = directProperties.numberingId ?? style?.paragraph.numberingId;
    const levels = context.numbering.get(numberingId);
    const associated = directProperties.numberingId === undefined && styleId
        ? [...(levels?.values() ?? [])].find(level => level.paragraphStyleId === styleId)?.index
        : undefined;
    const numberingLevel = directProperties.numberingLevel ?? associated ?? style?.paragraph.numberingLevel;
    const numberingDefinition = levels?.get(numberingLevel ?? 0);
    const paragraphFormat = mergeParagraphFormats(context.defaultParagraph, tableTextStyle?.paragraph, numberingDefinition?.paragraphFormat,
        style?.paragraph, directProperties);
    const paragraphRun = {
        ...context.defaultRun,
        ...(tableTextStyle?.run ?? {}),
        ...(style?.run ?? {}),
    };
    const inline = parseInlineNodes(paragraph.children, {
        paragraphRun,
        relationships,
        hardBreaks: new Map(wordHardBreaks(paragraph).map(({ node }, index) => [node, index])),
    }, context, sourcePartPath, {
        ...location,
        paragraphId: id,
        ...(sourcePartPath === context.documentPart ? { mathRoots: new Map(wordMathRoots(paragraph).map((root, index) => [root, index])) } : {}),
    });
    const numberingFormat = numberingDefinition?.format;
    const listType = numberingFormat === 'bullet'
        ? 'bullet'
        : numberingFormat
            ? 'number'
            : undefined;
    const listMarker = numberingId ? nextListMarker(context, numberingId, numberingLevel ?? 0) : undefined;
    const outlineLevel = numberAttribute(directWordChild(directWordChild(paragraph, 'pPr'), 'outlineLvl'), 'val')
        ?? style?.summary.outlineLevel;
    const text = inline.runs.map((run) => run.text).join('');
    const block = {
        type: 'paragraph',
        id,
        ...optional('sourceSpan', anchor?.span),
        ...optional('parentContentControlId', location.parentContentControlId),
        text,
        runs: inline.runs,
        paragraphFormat,
        directParagraphFormat: directProperties,
        ...(reviewMarkers.length ? { reviewMarkers } : {}),
        ...(styleId ? { styleId } : {}),
        ...(numberingLevel !== undefined ? { numberingLevel } : {}),
        ...(numberingId && numberingId !== '0' ? { numberingId } : {}),
        ...(numberingDefinition ? { numberingDefinition } : {}),
        ...(listType ? { listType } : {}),
        ...(listMarker ? { listMarker } : {}),
        ...(outlineLevel !== undefined ? { outlineLevel } : {}),
    };
    if (outlineLevel !== undefined && outlineLevel >= 0 && outlineLevel < 9 && text.trim())
        context.outline.push({ paragraphId: id, level: outlineLevel, text });
    if (anchor?.source && sourcePartPath === context.documentPart && !location.parentContentControlId) {
        // The same w:p is reachable both before and after a style or link edit.
        // Looking up its formatting context by the XML node alone lets a later
        // preview contaminate an earlier revision after undo.
        inlineIds.set(anchor.source, id);
    }
    const editableSource = sourcePartPath === context.documentPart && !location.parentContentControlId ? anchor?.source : undefined;
    bindParagraphInputs(block.runs, { source: editableSource, input: { id, paragraphRun, relationships,
        defaultRun: context.defaultRun, tableRun: tableTextStyle?.run, styleRun: style?.run,
        formatSources: [context.defaultParagraph, tableTextStyle?.paragraph, numberingDefinition?.paragraphFormat, style?.paragraph],
        styles: context.styles, themeFonts: context.themeFonts, documentPart: context.documentPart } });
    // VML/OLE and retained drawings have a separate display block, but
    // the owning paragraph is still the original XML anchor.
    for (const image of inline.images) if (!image.inParagraph) image.anchorParagraphId = id;
    return [block, ...inline.images];
}
export { wordRevisionMarkers, DEFAULT_PAGE_LAYOUT, wordNamespaces, INKML_NAMESPACE, parseWordGlossary, parseRevisionSummaries, deduplicateWordStructuralRevisionSummaries, collapseWordMoveRevisionSummaries, collapseWordMoveRevisionSide, parseWordMovePairMetadata, revisionSummaryType, revisionSummaryText, wordToggleEnabled, parseStyles, parseStylePropertySet, optionalStyleProperty, mergeStylePropertySets, mergeStylePropertyElements, stylePropertyElementIdentity, resolveLinkedStyle, parseLatentStyles, latentStyleSummary, optionalOnOffAttribute, wordBooleanValue, styleToggleSummary, optionalNumberSummary, parseTableStyle, mergeTableStyle, mergeTableSurface, mergeTableCellSurface, parseNumbering, parseNumberingLevel, parseWordBlocks, parseAltChunk, parseParagraph };
