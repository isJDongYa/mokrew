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
import { omitUndefined, hasKey, optionalField, itemAt } from '@mokrew/contracts/field-values';
import type { CommentRange, WordPackage, ParseContext, ParseLocation, SourceNodes, SourceLocation, FieldScan, ScannedField, WordField, LegacyRevision, Revision, WordBlock, WordRun, WordRelationships, ParagraphInput, InlineLiteral } from './model.js';
import type { AddResource, ParagraphProperties, RunProperties, CellProperties, ListAbstract, ListContext, ListInstance, ListLevel, ListPicture, StyleProperties, TableProperties, TableStyle, WordDiagnostic, WordStyle, WordTheme } from './model.js';
import type { OfficeWordInfrastructureElement, OfficePackage, OoxmlXmlDocument, OoxmlXmlElement, OoxmlXmlNode, OoxmlXmlParent, Relationship } from '@mokrew/document/opc/ooxml/index';
import { resolveWordThemeColor } from '@mokrew/docx-shared/theme-tone';
import { readWordBookmarks } from './wordBookmarks.js';
import { checkStoreChecksums } from '../wordBindingChecksum.js';
import { attachControlLinks } from '../wordControlLinks.js';
import { wordMergeBindings } from '../wordMailMergeRules.js';
import { wordVmlImage } from './wordVmlImage.js';
import { readWordIndexCache } from '../wordIndexCache.js';
import { prepareWordFieldScans } from '../wordFieldNodes.js';
import { wordNamespaceAudit } from './wordNamespaces.js';
import { internalDocxTarget } from '../opc/internalTarget.js';
import { readFieldStamp } from '../fieldCache.js';
import { bindWordFormatSources } from '../ast/formatSources.js';
import { numberingIdentityIndex } from '../wordDurableId.js';
import { wordBoolean } from './wordSchemaValues.js';
import { parseWordThemePalette, themeNamespace, themedWordSurface } from './wordTheme.js';
import { type PermissionRange, registerWordPermissionRanges } from './wordPermissionRanges.js';
import { collectWordContentsGroups, contentsOwners, wordHeadingContentsOptions } from '../wordContentsGroups.js';
import { wordFieldAutoTextOptions } from '../wordInteractiveFields.js';
import { parseWordMailMergeSource } from '../wordMailMergeSource.js';
import { webSettingsNamespace } from './wordAuxiliary.js';
import { parseWordBibliography } from '../wordBibliography.js';
import { wordMathRoots } from '../wordMathStructure.js';
import { wordHardBreaks } from '../wordHardBreaks.js';
import { collectWordMoveRanges, completeWordMovePairs } from '../wordMoveRanges.js';
import { effectiveWordStyleParent, wordStyleInheritanceCycles } from '../styleInheritance.js';
import { OOXML_NAMESPACE, childOoxmlElements, firstOoxmlElement, getOoxmlAttribute, parseOoxmlXml } from '@mokrew/document/opc/ooxml/index';
import { parseWordAltChunkSource } from './wordAltChunk.js';
import { parseWordDocumentSettings, parseWordFontTable, parseWordNoteNumbering, parseWordWebSettings, wordInfrastructureAst } from './wordInfrastructure.js';
import { readWordPeople } from './wordPeople.js';
import { parseWordExtensions } from './wordExtension.js';
import { parseRelationships, resolveOfficeDocumentPart } from '@mokrew/document/opc/projection/xml';
import './wordDrawing.js';
import { wordAltChunkTargets } from '../wordIdentifiers.js';
import { parseWordCustomXmlStores, summarizeWordCustomXmlStore } from './customXmlBinding.js';
import {
  parseInlineNodes, parseOfficeMathElement, parseTable, parseTableSurface, parseTableRowSurface,
  parseTableCellSurface,
} from './word.part02.js';
import {
  parseWordBody, parseComments, parseCommentTasks, parseNotes, parseNoteSpecialStories,
  registerNoteReferences, registerContentControl, registerBookmarks, registerCommentRanges,
  registerFields, parseParagraphProperties, mergeParagraphFormats,
} from './word.part03.js';
import {
  parseRunProperties, parseThemeFonts, parsePageLayout, nextListMarker, parsePart, rootElement,
  relatedPart, directWordChild, directWordChildren, descendantsByLocalName, lastWordDescendant, isWord,
  wordAttribute, relationshipAttribute, numberAttribute, elementText, paragraphIdentifier, revisionKind,
  parseVmlStyle, vmlStyleLength, points, emuPoints, isStyleType, optional,
} from './word.part04.js';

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

const wordNamespaces = new Set<string>([
    OOXML_NAMESPACE.wordprocessingml,
    OOXML_NAMESPACE.strictWordprocessingml,
]);

const INKML_NAMESPACE = 'http://www.w3.org/2003/InkML';

import { readWordDatabaseInstruction, scanWordDatabaseFields } from '../wordDatabaseFields.js';

const wordRelationshipBases = [OOXML_NAMESPACE.relationshipAttributes, OOXML_NAMESPACE.strictRelationshipAttributes];
const isWordRelationship = (type: string, role: string) => wordRelationshipBases.some(base => type === base + '/' + role);

// Inspect the MC-selected tree. Retained vendor nodes are not Word blocks,
// and paragraph section breaks never count as the body's last section.
function wordMainBody(document: OoxmlXmlDocument, part: string, pkg: OfficePackage, diagnostics: WordDiagnostic[]) {
    const fail = (code: string, reason: string) => {
        throw Object.assign(new Error('DOCX ' + reason + ': ' + part), { code, part });
    };
    const roots = childOoxmlElements(document);
    if (roots.length !== 1 || itemAt(roots, 0).name.localName !== 'document')
        fail('docx-invalid-main-root', 'XML root is missing or ambiguous for document');
    const root = itemAt(roots, 0);
    if (!isWord(root, 'document'))
        fail('docx-invalid-main-root', 'main document has an invalid namespace');
    const bodies = directWordChildren(root, 'body');
    if (bodies.length !== 1)
        fail('docx-invalid-body', bodies.length ? 'main document has multiple bodies' : 'body is missing');
    const body = itemAt(bodies, 0);
    const strict = root.name.namespaceUri === OOXML_NAMESPACE.strictWordprocessingml;
    const documentFamily: 'strict'|'transitional' = strict ? 'strict' : 'transitional';
    const declared = wordAttribute(root, 'conformance');
    if (declared !== undefined && declared !== documentFamily)
        diagnostics.push({ code: 'conformance-mismatch', part, declared, documentFamily });
    const relationship = pkg.relationshipsBySource?.get('')?.find((item) => isWordRelationship(item.type, 'officeDocument'));
    if (relationship && relationship.type !== wordRelationshipBases[Number(strict)] + '/officeDocument')
        diagnostics.push({ code: 'officeDocument-family-mismatch', part, id: relationship.id, type: relationship.type, documentFamily });
    const checkFamily = (node: OoxmlXmlElement) => {
        if (node.name.namespaceUri !== root.name.namespaceUri)
            diagnostics.push({ code: 'word-family-mismatch', part, name: node.name.localName,
                namespace: node.name.namespaceUri, documentFamily });
    };
    checkFamily(body);
    let final = false;
    for (const node of body.children) {
        if (node.kind !== 'element' || !wordNamespaces.has(node.name.namespaceUri)) continue;
        if (final)
            fail('docx-invalid-final-section', isWord(node, 'sectPr') ? 'multiple final sectPr elements' : 'body content follows the final sectPr');
        if (isWord(node, 'sectPr')) {
            checkFamily(node);
            final = true;
        }
    }
    return { root, body, documentFamily } as const;
}

function wordDefinitionReader(pkg: OfficePackage, owner: string, links: Relationship[], families: Record<string, number>, diagnostics: WordDiagnostic[], ownerNamespace?: string) {
    const diagnose = (role: string, code: string, link: Relationship | undefined, detail: Omit<WordDiagnostic,'code'> = {}) => diagnostics.push({
        part: owner, role, code, id: link?.id, target: link?.target, ...detail,
    });
    return (role: string, rootName = role) => {
        const matches = links.filter(link => isWordRelationship(link.type, role));
        if (!matches.length) return {};
        if (matches.length !== 1) {
            diagnose(role, 'ambiguous-definition', undefined, { ids: matches.map(link => link.id) });
            return {};
        }
        const link = itemAt(matches, 0);
        const path = internalDocxTarget(link);
        if (!path || !pkg.hasPart(path)) {
            diagnose(role, path ? 'missing-definition' : 'external-definition', link);
            return {};
        }
        const expected = 'application/vnd.openxmlformats-officedocument.wordprocessingml.' + (role === 'glossaryDocument' ? 'document.glossary' : role) + '+xml';
        const contentType = pkg.partTypes?.get(path);
        if (pkg.partTypes && contentType !== expected) {
            diagnose(role, 'definition-content-type', link, { contentType, expected });
            return {};
        }
        const document = parsePart(pkg, path, families);
        const elements = childOoxmlElements(document);
        if (elements.length !== 1 || !isWord(itemAt(elements, 0), rootName)) {
            diagnose(role, 'definition-root', link, { expected: rootName });
            return {};
        }
        if (role === 'webSettings' && webSettingsNamespace(ownerNamespace ?? '', link.type) !== itemAt(elements, 0).name.namespaceUri) {
            diagnose(role, 'definition-family', link, { expected: ownerNamespace, namespace: itemAt(elements, 0).name.namespaceUri });
            return {};
        }
        return { path, document, root:itemAt(elements, 0), link };
    };
}

// Malformed settings must never turn a previously restricted document
// into an editable one. Retain the source, but stop if ownership is
// ambiguous for a settings part that declares restrictions.
function checkUnboundSettings(pkg: OfficePackage, relationships: ReadonlyMap<string, Relationship>) {
    const candidates = new Set(['word/settings.xml']);
    for (const link of relationships.values()) {
        const path = internalDocxTarget(link);
        if (path && link.type.endsWith('/settings')) candidates.add(path);
    }
    for (const path of candidates) {
        if (!pkg.hasPart(path)) continue;
        const parsed = pkg.readXmlPart?.(path)?.tree;
        const text = parsed ? undefined : pkg.readText(path);
        if (!parsed && text == null) throw new Error('Cannot read DOCX settings part ' + path);
        const tree = parsed ?? parseOoxmlXml(text ?? '', path);
        const root = childOoxmlElements(tree)[0];
        if (root && childOoxmlElements(root).some(node => ['documentProtection', 'writeProtection'].includes(node.name.localName)))
            throw Object.assign(new Error('DOCX cannot determine the owner of protected settings: ' + path),
                { code: 'docx-settings-owner', part: path });
    }
}

// Resolve singleton roles per owner. The glossary is allowed its own
// definitions with IDs that collide with definitions in the main document.
function wordDefinitions(pkg: OfficePackage, owner: string, relationships: ReadonlyMap<string, Relationship>, families: Record<string, number>, themeFonts: WordTheme, addResource: AddResource, diagnostics: WordDiagnostic[]) {
    const links = [...relationships.values()];
    const resolve = wordDefinitionReader(pkg, owner, links, families, diagnostics);
    const styles = resolve('styles');
    const numbers = resolve('numbering');
    const table = resolve('fontTable','fonts');
    const fontData = table.path ? {
        fontTable: { owner, partPath:table.path, relationshipId:table.link.id, relationshipType:table.link.type },
        fontTableAst: wordInfrastructureAst(table.root),
        fonts: parseWordFontTable(table.root, parseRelationships(pkg, table.path), pkg, addResource, table.path, diagnostics),
    } : undefined;
    const styleModel = parseStyles(styles.document, themeFonts, styles.path);
    const numberLinks = numbers.path ? parseRelationships(pkg, numbers.path) : new Map<string,Relationship>();
    const numbering = parseNumbering(numbers.document, numberLinks, addResource, themeFonts, numbers.path, pkg, diagnostics, styleModel.styles);
    const companions = links.filter(link => link.type === 'http://schemas.microsoft.com/office/2007/relationships/stylesWithEffects')
        .map(link => ({ id: link.id, type: link.type, owner, partPath: internalDocxTarget(link),
            contentType: pkg.partTypes?.get(internalDocxTarget(link) ?? ''), external: link.targetMode === 'External' }));
    return { styleModel, numbering, companions, fontData };
}

// A document and its building-block library are separate owners. In particular,
// the same comment or note ID may legitimately occur once in each collection.
function parseOwnedWordStories(pkg: OfficePackage, owner: string, relationships: ReadonlyMap<string, Relationship>, context: ParseContext, diagnostics: WordDiagnostic[]) {
    const story = (role: string, elementName: string) => {
        const candidates = [...relationships.values()].filter(link => isWordRelationship(link.type, role));
        if (!candidates.length) return;
        const issue = (code: string, detail: Omit<WordDiagnostic,'code'> = {}) => diagnostics.push({ code, role, part: owner, ...detail });
        if (candidates.length !== 1) {
            issue('ambiguous-story', { ids: candidates.map(link => link.id) });
            return;
        }
        const link = itemAt(candidates, 0);
        const part = internalDocxTarget(link);
        if (!part || !pkg.hasPart(part)) {
            issue(part ? 'missing-story' : 'external-story', { id: link.id, target: link.target });
            return;
        }
        const contentType = pkg.partTypes?.get(part);
        if (pkg.partTypes && contentType !== 'application/vnd.openxmlformats-officedocument.wordprocessingml.' + role + '+xml') {
            issue('story-content-type', { id: link.id, target: part, contentType });
            return;
        }
        const root = childOoxmlElements(parsePart(pkg, part, context.schemaFamilies))[0];
        if (!root || !isWord(root, role)) {
            issue('story-root', { id: link.id, target: part });
            return;
        }
        const ids = new Set<string>(), duplicates = new Set<string>();
        const children = directWordChildren(root, elementName);
        for (const item of children) {
            const id = wordAttribute(item, 'id');
            if (id === undefined) issue('missing-story-id', { target: part });
            else if (ids.has(id)) duplicates.add(id);
            else ids.add(id);
        }
        for (const id of duplicates) issue('ambiguous-story-id', { target: part, id });
        const items = children.filter(item => {
            const id = wordAttribute(item, 'id');
            return id !== undefined && !duplicates.has(id);
        });
        return { part, items, links: parseRelationships(pkg, part) };
    };
    const comments = parseComments(pkg, relationships, context, story('comments', 'comment'));
    const feet = story('footnotes', 'footnote'), ends = story('endnotes', 'endnote');
    const footnotes = parseNotes(feet, context, 'footnote');
    const endnotes = parseNotes(ends, context, 'endnote');
    const noteSpecialStories = [
        ...parseNoteSpecialStories(feet, context, 'footnote'),
        ...parseNoteSpecialStories(ends, context, 'endnote'),
    ];
    const commentIds = new Set(comments.map((item) => item.id));
    for (const [id, range] of context.commentRanges) {
        if (!commentIds.has(id)) diagnostics.push({ code: 'missing-comment', part: owner, id });
        else if (!range.reference) diagnostics.push({ code: 'missing-comment-reference', part: owner, id });
    }
    const notes = new Set([...footnotes.map((n) => 'footnote:' + n.id), ...endnotes.map((n) => 'endnote:' + n.id)]);
    for (const [key, paragraphId] of context.noteReferences) {
        if (!notes.has(key)) diagnostics.push({ code: 'missing-note', part: owner, key, paragraphId });
    }
    return { comments, footnotes, endnotes, noteSpecialStories };
}

export function parseWordContent(pkg: WordPackage, addResource: AddResource, documentPart = resolveOfficeDocumentPart(pkg, 'word/document.xml')) {
    const namespaceAudit = wordNamespaceAudit();
    pkg = { ...pkg, namespaceAudit };
    const schemaFamilies = {};
    type Compatibility = NonNullable<Parameters<typeof parsePart>[3]>;
    const alternateContent: Parameters<NonNullable<Compatibility['onAlternate']>>[0][] = [];
    const unrecognizedMarkup = new Map<string,{kind:string;namespace:string;localName:string}>();
    const sourceNodes = new WeakMap<OoxmlXmlElement, SourceLocation>();
    const document = parsePart(pkg, documentPart, schemaFamilies, {
        sourceNodes,
        onAlternate: (choice) => alternateContent.push(choice),
        onUnknown: (kind, name) => unrecognizedMarkup.set(`${kind}:${name.namespaceUri}:${name.localName}`,
            { kind, namespace: name.namespaceUri, localName: name.localName }),
    });
    const diagnostics: WordDiagnostic[] = [];
    const { root, body, documentFamily } = wordMainBody(document, documentPart, pkg, diagnostics);
    const relationships = parseRelationships(pkg, documentPart);
    const readDefinition = wordDefinitionReader(pkg, documentPart, [...relationships.values()], schemaFamilies, diagnostics, root.name.namespaceUri);
    const { path: settingsPart, root: settingsRoot } = readDefinition('settings');
    if (!settingsPart) checkUnboundSettings(pkg, relationships);
    const themePart = relatedPart(relationships, '/theme', pkg, 'word/theme/theme1.xml');
    const theme = themePart ? parsePart(pkg, themePart, schemaFamilies, {partNamespaces: [themeNamespace]}) : undefined;
    const {themePalette,drawingPalette} = parseWordThemePalette(theme,directWordChild(settingsRoot,'clrSchemeMapping'));
    const themeFonts = { ...parseThemeFonts(theme), themePalette, drawingPalette };
    const { styleModel, numbering, companions, fontData } = wordDefinitions(pkg, documentPart, relationships, schemaFamilies,
        themeFonts, addResource, diagnostics);
    const mathNamespace = root.name.namespaceUri === OOXML_NAMESPACE.strictWordprocessingml ? OOXML_NAMESPACE.strictMath : OOXML_NAMESPACE.math;
    const mathProperties = settingsRoot && firstOoxmlElement(settingsRoot, mathNamespace, 'mathPr');
    const documentSettings = settingsPart && settingsRoot
        ? parseWordDocumentSettings(settingsPart, settingsRoot, parseRelationships(pkg, settingsPart), pkg)
        : undefined;
    const mailMergeSource = parseWordMailMergeSource(pkg, settingsRoot, settingsPart, documentSettings?.mailMerge);
    const { path: webSettingsPart, root: webSettingsRoot } = readDefinition('webSettings');
    const webSettings = webSettingsPart && webSettingsRoot
        ? parseWordWebSettings(webSettingsPart, webSettingsRoot)
        : undefined;
    const customXmlStores = parseWordCustomXmlStores(pkg);
    // Keep an index only for this parse. An authored XPath can select the
    // same node as a mapping-pane path using different prefixes or predicates.
    const bindingPaths = new WeakMap<object,string>();
    const customXmlParts = customXmlStores.map(store => summarizeWordCustomXmlStore(store, bindingPaths));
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
    let altChunkTargets: ReturnType<typeof wordAltChunkTargets> | undefined;
    const context: ParseContext = {
        paragraphIndex: 0,
        ...optionalField('defaultDpi', documentSettings?.officeSettings?.defaultImageDpi),
        openTypeEnabled: documentSettings?.officeSettings?.enableOpenTypeFeatures === true,
        tableStyleOverride: documentSettings?.officeSettings?.overrideTableStyleFontSizeAndJustification === true,
        multirowHeaderStyle: documentSettings?.officeSettings?.differentiateMultirowTableHeaders === true,
        sourceNodes,
        altChunkId(element: OoxmlXmlElement) {
            const source = sourceNodes.get(element)?.source;
            if (!source) return undefined;
            const original = sourceNodes.get(root)?.source;
            if (!original) return;
            altChunkTargets ??= wordAltChunkTargets(original);
            return altChunkTargets.get(source)?.id;
        },
        nativeParagraphIds: new WeakMap<OoxmlXmlElement, string>(),
        tableIndex: 0,
        rowIndex: 0,
        cellIndex: 0,
        fieldIndex: 0,
        fieldScans: new WeakMap<OoxmlXmlElement, FieldScan>(),
        fieldSourceIds: new WeakMap<ScannedField, string>(),
        fieldSpans: [],
        fieldDiagnostics: [],
        mathIndex: 0,
        drawingIndex: 0,
        documentPart,
        pkg,
        addResource,
        styles: styleModel.styles,
        ...optionalField('defaultParagraphStyle', styleModel.defaultParagraphStyle),
        defaultParagraph: styleModel.defaultParagraph,
        defaultRun: styleModel.defaultRun,
        themeFonts,
        numbering: numbering.levelsByInstance,
        ...optionalField('restartAfterSection', numbering.restartAfterSection),
        listCounters: new Map<string, (number | undefined)[]>(),
        contentControls: [],
        hiddenFieldText: new WeakSet<OoxmlXmlElement>(),
        fieldResultNodes: new WeakMap<OoxmlXmlElement, { field: WordField; continuation: boolean }>(),
        simpleFieldNodes: new WeakMap<OoxmlXmlElement, WordField>(),
        emptyFieldBoundaries: new WeakMap<OoxmlXmlElement, WordField>(),
        contentControlIds: new Map<string, number>(),
        customXmlStores, bindingPaths,
        bookmarks: [],
        wordPermissions: new Map<string, PermissionRange>(),
        fields: [],
        outline: [],
        partDiagnostics: diagnostics,
        commentRanges: new Map<string, CommentRange>(),
        noteReferences: new Map<string, string>(),
        schemaFamilies,
    };
    const background = directWordChild(root, 'background');
    const backgroundFill = background && descendantsByLocalName(background, 'fill')
        .find((node: OoxmlXmlElement) => node.name.namespaceUri === OOXML_NAMESPACE.vml);
    const gradientEnd = getOoxmlAttribute(backgroundFill,undefined,'type') === 'gradient'
        ? getOoxmlAttribute(backgroundFill,undefined,'color2')?.replace(/^#/u,'') : undefined;
    const gradientAngle = Number(getOoxmlAttribute(backgroundFill,undefined,'angle') ?? 0);
    const backgroundLink = wordVmlImage(backgroundFill, relationships, context, documentPart, 'background');
    const backgroundImage = backgroundLink ? addResource(backgroundLink.path) : undefined;
    prepareWordFieldScans(body.children, context.fieldScans);
    const parsedBody = parseWordBody(body, relationships, context);
    const blocks = parsedBody.blocks;
    context.bookmarks = readWordBookmarks(body, context.nativeParagraphIds, context.paragraphBookmarks, blocks);
    const owners=contentsOwners(body);
    const ownerInfo=(owner: typeof owners[number])=>({
        page:owner.page,
        ownerParagraphIds:owner.paragraphs.map((p)=>context.nativeParagraphIds.get(p)).filter(id=>id!==undefined),
    });
    const manualContents=owners.filter(o=>o.manual).flatMap(owner=>{
        const paragraphIds=owner.rows.map(p=>context.nativeParagraphIds.get(p)).filter(id=>id!==undefined);
        const start=paragraphIds[0];
        if(!start||paragraphIds.length!==owner.rows.length)return [];
        return [{...ownerInfo(owner),manual:true,id:'word:manual-contents:'+start,startParagraphId:start,
            paragraphIds,locked:owner.locked}];
    });
    const contentsTables = collectWordContentsGroups(body).flatMap(group => {
        const start = context.nativeParagraphIds.get(group.start);
        const paragraphs = group.paragraphs.map(node => context.nativeParagraphIds.get(node)).filter((id): id is string => !!id);
        if (!start || paragraphs.length !== group.paragraphs.length) return [];
        const props = childOoxmlElements(group.start, undefined, 'pPr')[0];
        const tabs = props && childOoxmlElements(props, undefined, 'tabs')[0];
        const tab = tabs && childOoxmlElements(tabs, undefined, 'tab')[0];
        const leader = tab?.attributes.find((a)=>a.name?.localName==='leader')?.value;
        // A TOC containing only a cached placeholder has no tab stop yet. Once
        // real page fields exist, the absence of a tab preserves inline labels.
        const hasLabels = descendantsByLocalName(group.start, 'fldSimple')
            .some((field) => /^PAGEREF\s/iu.test(wordAttribute(field, 'instr') ?? ''));
        const alignRight = tab?.attributes.some((a)=>a.name?.localName==='val' && a.value==='right') ?? !hasLabels;
        const owner=owners.find(o=>!o.manual&&o.content===group.parent&&o.rows[0]===group.start);
        return [{ ...(owner?ownerInfo(owner):{}),...optionalField('leader',leader), alignRight, id: 'word:contents:' + start, startParagraphId: start, paragraphIds: paragraphs,
            instruction: group.instruction, locked: group.locked || !!owner?.locked, ...optionalField('headingOptions',wordHeadingContentsOptions(group.instruction)) }];
    });
    const legacyNumberingRevisions: LegacyRevision[] = [];
    const revisions = parseRevisionSummaries(body, sourceNodes, legacyNumberingRevisions);
    const sections = parsedBody.sections;
    const { comments, footnotes, endnotes, noteSpecialStories } = parseOwnedWordStories(pkg, documentPart, relationships, context, diagnostics);
    const people = readWordPeople(pkg, relationships);
    const tasks = parseCommentTasks(pkg, relationships, comments, context);
    const { entries: glossary, definitions: glossaryDefinitions } = parseWordGlossary(pkg, relationships, context, diagnostics);
    const styles = [...styleModel.styles.values()].map(({ summary }) => summary);
    if (mailMergeSource?.kind === 'table') {
        const { resolveColumn } = wordMergeBindings(mailMergeSource);
        for (const field of context.fields) {
            const spec = field.mergeField;
            if (spec?.kind !== 'column' || field.sourcePartPath !== documentPart) continue;
            const sourceColumn = resolveColumn(spec.name, spec.mapped);
            field.mergeField = { ...spec, ...(sourceColumn ? { sourceColumn } : { unmatched: true }) };
        }
    }
    const autoTextFields = context.fields.filter(field => field.sourcePartPath === documentPart && field.interactive?.kind === 'autoTextList');
    if (autoTextFields.length) {
        const paragraphStyles = new Map<string,string|undefined>();
        const readParagraphStyles = (items: WordBlock[]) => {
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
            if (entry?.kind !== 'autoTextList') continue;
            entry.options = wordFieldAutoTextOptions(entry, paragraphStyles.get(field.paragraphId), glossary, styles)
                .map(({ id, name, category }) => ({ id, name, ...optional('category',category) }));
        }
    }
    const databaseFields = scanWordDatabaseFields(body).map((group, ordinal) => {
        const declaration = readWordDatabaseInstruction(group.instruction);
        return { id: 'word:database:' + ordinal, cache:readFieldStamp(group.flag), ordinal, instruction: group.instruction, locked: group.locked,
            ...(declaration ? { name: declaration.name, source: declaration.source } : {}) };
    });
    for (const {field,start,end,paragraphs} of context.fieldSpans) {
        const endId = context.nativeParagraphIds.get(end);
        if (endId !== undefined) field.endParagraphId = endId;
        if (field.preserveReason==='field-cross-paragraph' && /^INDEX(?:\s|$)/iu.test(field.instruction)
            && !field.hiddenByParent && !field.locked && !trackChanges && !documentSettings?.documentProtection?.enforcement) {
            const cache=readWordIndexCache(body,start,field.instruction);
            if (cache?.end===end) {
                const rows=cache.rows.map(row=>(row).map(elementText));
                if ('\n'+rows.map(row=>row.join('')).join('\n')+'\n'===field.result) {
                    field.indexRows=rows;
                    delete field.preserveReason;
                }
            }
        }
        field.boundaries?.forEach((boundary,index) => {
            const owner = paragraphs[index];
            const ownerId = owner && context.nativeParagraphIds.get(owner);
            if (ownerId !== undefined) boundary.paragraphId = ownerId;
        });
    }
    attachControlLinks(pkg,documentPart,context.contentControls);
    checkStoreChecksums(context.contentControls,pkg.readXmlPart);
    const namespaceInfo = namespaceAudit.finish(documentFamily, pkg.relationshipsBySource, diagnostics);
    return {
        trackChanges,
        documentPart,
        ...(databaseFields.length ? { databaseFields } : {}),
        pageBackground: resolveWordThemeColor(themePalette, wordAttribute(background, 'themeColor'),
            wordAttribute(background, 'themeTint'), wordAttribute(background, 'themeShade')) ?? wordAttribute(background, 'color'),
        pageBackgroundTheme: wordAttribute(background, 'themeColor'),
        ...(gradientEnd && /^[a-f0-9]{6}$/iu.test(gradientEnd) && Number.isFinite(gradientAngle)
            ? {pageBackgroundGradient:{endColor:gradientEnd.toUpperCase(),angle:gradientAngle}} : {}),
        ...(backgroundImage ? { pageBackgroundImage: {
            resourceId: backgroundImage,
            tile: getOoxmlAttribute(backgroundFill, undefined, 'type') === 'tile',
        } } : {}),
        evenAndOddHeaders,
        defaultTabStop,
        defaultLanguage: omitUndefined({ language: context.defaultRun.language, eastAsia: context.defaultRun.eastAsiaLanguage, bidi: context.defaultRun.bidiLanguage }),
        themeFonts: Object.fromEntries((['major','minor'] as const).map(name => {
            const font = themeFonts[name];
            return [name, { ...font, scripts: Object.fromEntries(font.scripts) }] as const;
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
        customXmlParts,
        bookmarks: context.bookmarks,
        editableRanges: [...context.wordPermissions.values()].filter((range): range is typeof range & Required<Pick<typeof range,'end'>> => !!range.end && !range.duplicate),
        fields: context.fields,
        ...(context.fieldDiagnostics.length ? { fieldDiagnostics: context.fieldDiagnostics } : {}),
        ...(contentsTables.length ? { contentsTables } : {}),
        ...(manualContents.length ? { manualContents } : {}),
        ...(bibliography ? { bibliography } : {}),
        outline: context.outline,
        ...(documentSettings ? { settings: documentSettings } : {}),
        ...(mailMergeSource ? { mailMergeSource } : {}),
        ...(mathProperties ? { mathSettings: parseOfficeMathElement(mathProperties) } : {}),
        ...(webSettings ? { webSettings } : {}),
        ...(fontData ?? {fonts:[]}),
        glossary,
        ...(glossaryDefinitions ? { glossaryDefinitions } : {}),
        ...(companions.length ? { styleCompanions: companions } : {}),
        extensions: parseWordExtensions(pkg),
        documentFamily,
        ...(diagnostics.length ? { partDiagnostics: diagnostics } : {}),
        compatibility: { ...namespaceInfo, alternateContent, unrecognizedMarkup: [...unrecognizedMarkup.values()] },
        schemaFamilies,
    };
}

function parseWordGlossary(pkg: OfficePackage, documentRelationships: Map<string, Relationship>, context: ParseContext, diagnostics: WordDiagnostic[] = []) {
    const readDefinition = wordDefinitionReader(pkg, context.documentPart, [...documentRelationships.values()],
        context.schemaFamilies, diagnostics);
    const { path: partPath, root } = readDefinition('glossaryDocument');
    const libraries = [...pkg.partTypes ?? []].filter(([,type]) =>
        type==='application/vnd.openxmlformats-officedocument.wordprocessingml.document.glossary+xml');
    if (libraries.length>1) diagnostics.push({part:context.documentPart,role:'glossaryDocument',
        code:'multiple-glossary-parts',targets:libraries.map(([path])=>path)});
    if (!partPath || !root) return { entries: [] };
    const relationships = parseRelationships(pkg, partPath);
    const owned = wordDefinitionReader(pkg,partPath,[...relationships.values()],context.schemaFamilies,diagnostics,root.name.namespaceUri);
    const settings = owned('settings');
    const web = owned('webSettings');
    const { styleModel, numbering, companions, fontData } = wordDefinitions(pkg, partPath, relationships, context.schemaFamilies,
        context.themeFonts, context.addResource, diagnostics);
    const definitions = styleModel.styleSheet || numbering.summary || companions.length || fontData || settings.path || web.path ? {
        partPath,
        ...fontData,
        ...(settings.path ? { settings: parseWordDocumentSettings(settings.path, settings.root,
            parseRelationships(pkg,settings.path),pkg) } : {}),
        ...(web.path ? { webSettings: parseWordWebSettings(web.path,web.root) } : {}),
        ...(styleModel.styleSheet ? { styleSheet: styleModel.styleSheet } : {}),
        ...(numbering.summary ? { numbering: numbering.summary } : {}),
        ...(companions.length ? { styleCompanions: companions } : {}),
    } : undefined;
    const local: ParseContext = { ...context, listCounters: new Map<string, (number | undefined)[]>(), storyOwner: partPath,
        commentRanges: new Map<string, CommentRange>(), noteReferences: new Map<string, string>(),
        ...(styleModel.styleSheet ? {
            styles: styleModel.styles, ...optionalField('defaultParagraphStyle', styleModel.defaultParagraphStyle),
            defaultParagraph: styleModel.defaultParagraph, defaultRun: styleModel.defaultRun,
        } : {}),
        ...(numbering.summary ? { numbering: numbering.levelsByInstance, restartAfterSection: numbering.restartAfterSection } : {}),
    };
    const parts = directWordChild(root, 'docParts');
    const guids = new Map<string,number>();
    const entries = directWordChildren(parts, 'docPart').map((part: OoxmlXmlParent, index: number) => {
        const properties = directWordChild(part, 'docPartPr');
        const category = directWordChild(properties, 'category');
        const body = directWordChild(part, 'docPartBody');
        const guid = wordAttribute(directWordChild(properties,'guid'),'val');
        if (guid) {
            const key = guid.toUpperCase();
            if (guids.has(key)) diagnostics.push({part:partPath,role:'docPart',code:'duplicate-glossary-guid',
                guid, firstIndex:guids.get(key), index});
            else guids.set(key,index);
        }
        const flag = (element: string,name: string) => {
            const raw = wordAttribute(directWordChild(properties,element),name);
            return raw===undefined ? undefined : wordBoolean(raw,root.name.namespaceUri);
        };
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
            ...optional('guid',guid),
            ...optional('decorated',flag('name','decorated')),
            ...optional('allTypes',flag('types','all')),
            blocks: body ? parseWordBlocks(body.children, relationships, local, undefined, partPath) : [],
        };
    });
    const stories = parseOwnedWordStories(pkg, partPath, relationships, local, diagnostics);
    const populated = Object.values(stories).some(items => items.length);
    return { entries, definitions: populated ? { partPath, ...definitions, ...stories } : definitions };
}

function parseRevisionSummaries(body: OoxmlXmlElement, sourceNodes: SourceNodes, legacyNumberingRevisions: LegacyRevision[]) {
    const output: Revision[] = [];
    const movePairs = parseWordMovePairMetadata(body);
    let paragraphIndex = 0;
    const visitRevisionNodes = (parent: OoxmlXmlElement, currentParagraphId?: string, previousParent?: OoxmlXmlElement) => {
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
                    ...optional('dateUtc', getOoxmlAttribute(child, OOXML_NAMESPACE.word2023, 'dateUtc')),
                    ...optional('original', wordAttribute(child, 'original')),
                    ...optional('paragraphId', paragraphId),
                });
            }
            const type = revisionSummaryType(child, parent, previousParent);
            const id = type ? wordAttribute(child, 'id') : undefined;
            if (type && id) {
                const text = revisionSummaryText(child);
                const previous = child.name.localName.endsWith('Change') && directWordChild(child, parent.name.localName);
                output.push({
                    id,
                    type,
                    ...optional('author', wordAttribute(child, 'author')),
                    ...optional('date', wordAttribute(child, 'date')),
                    ...optional('dateUtc', getOoxmlAttribute(child, OOXML_NAMESPACE.word2023, 'dateUtc')),
                    ...optional('paragraphId', paragraphId),
                    ...(text ? { text } : {}),
                    ...(previous ? { previousProperties: wordInfrastructureAst(previous) } : {}),
                    ...(movePairs.get(id) ?? {}),
                });
            }
            // A property history may contain old paragraph or cell markers.
            // They remain in previousProperties until its snapshot is restored.
            if (!type?.endsWith('-format')) visitRevisionNodes(child, paragraphId, parent);
        }
    };
    visitRevisionNodes(body);
    return deduplicateWordStructuralRevisionSummaries(collapseWordMoveRevisionSummaries(output));
}

function deduplicateWordStructuralRevisionSummaries(revisions: Revision[]) {
    const structural = new Set(['row-insert', 'row-delete', 'cell-insert', 'cell-delete']);
    const seen = new Set<string>();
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

function collapseWordMoveRevisionSummaries(revisions: Revision[]) {
    const output: Revision[] = [];
    const handledMoves = new Set<string>();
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

function collapseWordMoveRevisionSide(revisions: Revision[], type: string) {
    const members = revisions.filter((revision) => revision.type === type);
    if (members.length === 0)
        return undefined;
    const representative = members.find(({ text }) => Boolean(text)) ?? members[0];
    if (!representative) return;
    const byParagraph = new Map<string,string>();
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
        moveMembers: members.map(({ id, author, paragraphId }) => omitUndefined({ id, author, paragraphId })),
        ...(text ? { text } : {}),
    };
}

function parseWordMovePairMetadata(body: OoxmlXmlElement) {
    const output = new Map<string,{moveName:string}>();
    for (const group of completeWordMovePairs(collectWordMoveRanges(body))) {
        for (const range of group) {
            for (const id of range.revisionIds) output.set(id, { moveName: range.name });
        }
    }
    return output;
}

function revisionSummaryType(element: OoxmlXmlElement, parent: OoxmlXmlElement, previousParent?: OoxmlXmlElement) {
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
        tblPrExChange: 'table-exception-format',
        tblGridChange: 'table-grid-format',
        trPrChange: 'row-format',
        tcPrChange: 'cell-format',
        sectPrChange: 'section-format',
    };
    return hasKey(types, element.name.localName) ? types[element.name.localName] : undefined;
}

function wordRevisionMarkers(properties: OoxmlXmlElement | undefined, previousParent?: OoxmlXmlElement) {
    if (!properties) return [];
    return properties.children.flatMap(marker => {
        if (marker.kind !== 'element') return [];
        const type = revisionSummaryType(marker, properties, previousParent);
        const id = type && wordAttribute(marker, 'id');
        return id ? [{ id, type,
            ...optional('author', wordAttribute(marker, 'author')),
            ...optional('date', wordAttribute(marker, 'date')),
        }] : [];
    });
}

function revisionSummaryText(element: OoxmlXmlElement) {
    if (element.name.localName.endsWith('Change'))
        return '';
    // Nested revisions interleave inserted and deleted runs in markup order.
    const text: string[] = [];
    const visit = (parent: OoxmlXmlElement) => {
        for (const child of parent.children) {
            if (child.kind !== 'element') continue;
            if (child.name.localName === 't' || child.name.localName === 'delText') text.push(elementText(child));
            else visit(child);
        }
    };
    visit(element);
    return text.join('');
}

function wordToggleEnabled(element: OoxmlXmlElement | undefined) {
    if (!element)
        return false;
    const value = wordAttribute(element, 'val');
    return value === undefined || wordBoolean(value, element.name.namespaceUri) === true;
}

const emptyParagraph: ParagraphProperties = Object.freeze({});
const emptyRun: RunProperties = Object.freeze({});

function parseStyles(document: OoxmlXmlDocument | undefined, themeFonts: WordTheme, partPath: string | undefined) {
    if (!document)
        return {
            styles: new Map<string, WordStyle>(),
            defaultParagraphStyle: undefined,
            defaultParagraph: emptyParagraph,
            defaultRun: emptyRun,
            styleSheet: undefined,
            latentStyles: undefined,
        };
    const root = rootElement(document, 'styles');
    const latentStyles = parseLatentStyles(directWordChild(root, 'latentStyles'));
    const latentByName = new Map(latentStyles?.exceptions.map((exception) => [exception.name, exception]) ?? []);
    const defaults = directWordChild(root, 'docDefaults');
    const defaultProperties = parseStylePropertySet(defaults, true);
    const defaultParagraph = parseParagraphProperties(directWordChild(directWordChild(defaults, 'pPrDefault'), 'pPr'));
    const defaultRun = parseRunProperties(directWordChild(directWordChild(defaults, 'rPrDefault'), 'rPr'), themeFonts);
    const raw = new Map<string, WordStyle>();
    const duplicates = new Set<string>();
    let defaultParagraphStyleId: string | undefined;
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
                ...['autoRedefine', 'hidden', 'semiHidden', 'unhideWhenUsed', 'locked',
                    'personal', 'personalCompose', 'personalReply'].reduce((flags,key) => ({...flags, ...styleToggleSummary(style,key,key)}), {}),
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
        else if (base !== undefined && graph.get(base)?.type !== summary.type) summary.invalidParentType = base;
        if (summary.next !== undefined && graph.get(summary.next)?.type !== 'paragraph') summary.invalidNext = summary.next;
        const linkedType = summary.type === 'paragraph' ? 'character' : summary.type === 'character' ? 'paragraph' : undefined;
        if (summary.link !== undefined && (!linkedType || graph.get(summary.link)?.type !== linkedType))
            summary.invalidLink = summary.link;
    }
    const inheritanceCycles = wordStyleInheritanceCycles(graph);
    const cyclic = new Set(inheritanceCycles.flat());
    const parent = (id: string) => cyclic.has(id) ? undefined : effectiveWordStyleParent(graph, id);
    const resolved = new Map<string, WordStyle>();
    for (const id of raw.keys()) {
        const unresolved: string[] = [];
        for (let current: string | undefined = id; current !== undefined && !resolved.has(current); current = parent(current)) unresolved.push(current);
        for (const current of unresolved.reverse()) {
            const own = raw.get(current);
            if (!own) continue;
            const baseId = parent(current);
            const base = baseId && resolved.get(baseId) || undefined;
            const outlineLevel = own.summary.outlineLevel ?? base?.summary.outlineLevel;
            const isDefault = current === (defaultParagraphStyleId ?? 'Normal');
            resolved.set(current, {
                summary: { ...own.summary, ...optional('outlineLevel', outlineLevel), ...(cyclic.has(current) ? { inheritanceCycle: true } : {}) },
                paragraph: mergeParagraphFormats(base?.paragraph, own.paragraph),
                run: { ...(base?.run ?? {}), ...own.run },
                // An explicitly equal value on a derived style is not a default.
                ...optionalField('defaultSize', own.run.fontSize === undefined ? base?.defaultSize : isDefault),
                ...optionalField('defaultJustification', own.paragraph.alignment === undefined ? base?.defaultJustification : isDefault),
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
        styles: [...raw].flatMap(([id, original]) => {
            const style = resolved.get(id);
            if (!style)
                return [];
            const type = style.summary.type;
            const linked = style.summary.link && resolved.get(style.summary.link);
            const linkedType = type === 'paragraph' ? 'character' : type === 'character' ? 'paragraph' : undefined;
            const next = style.summary.next ? resolved.get(style.summary.next) : undefined;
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
                    paragraphFormat: original.paragraph,
                    runFormat: original.run,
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

function parseStylePropertySet(source: OoxmlXmlElement | undefined, documentDefaults = false): StyleProperties {
    if (!source)
        return {};
    const property = (name: string) => documentDefaults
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

function optionalStyleProperty(key: string, element: OoxmlXmlElement | undefined) {
    return element ? { [key]: wordInfrastructureAst(element) } : {};
}

function mergeStylePropertySets(...sets: (StyleProperties | undefined)[]) {
    const merged: StyleProperties = {};
    const keys = ['paragraph', 'run', 'table', 'row', 'cell'] as const;
    const conditions = new Map<string, NonNullable<StyleProperties['conditions']>[number]>();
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

function mergeStylePropertyElements(inherited: OfficeWordInfrastructureElement | undefined, own: OfficeWordInfrastructureElement): OfficeWordInfrastructureElement {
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

function stylePropertyElementIdentity(element: OfficeWordInfrastructureElement) {
    const discriminator = element.name === 'tab'
        ? element.attributes.find(({ name }) => name === 'pos')?.value
        : element.name === 'tblStylePr'
            ? element.attributes.find(({ name }) => name === 'type')?.value
            : undefined;
    return `${element.namespaceUri}\u0000${element.name}\u0000${discriminator ?? ''}`;
}

function resolveLinkedStyle(styles: Map<string, WordStyle>, id: string | undefined, expectedType: string) {
    const selected = id === undefined ? undefined : styles.get(id);
    if (!selected)
        return undefined;
    if (selected.summary.type === expectedType)
        return selected;
    if (!['paragraph', 'character'].includes(selected.summary.type) || !['paragraph', 'character'].includes(expectedType)) return undefined;
    const linked = selected.summary.link ? styles.get(selected.summary.link) : undefined;
    return linked?.summary.type === expectedType ? linked : undefined;
}

function parseLatentStyles(element: OoxmlXmlElement | undefined) {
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
        exceptions: directWordChildren(element, 'lsdException').flatMap((exception: OoxmlXmlElement) => {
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

function latentStyleSummary(latent: NonNullable<ReturnType<typeof parseLatentStyles>>['exceptions'][number]) {
    const { name: _name, ...properties } = latent;
    return properties;
}

function optionalOnOffAttribute<K extends string>(element: OoxmlXmlElement | undefined, attributeName: string, key: K) {
    return optional(key, wordBoolean(wordAttribute(element, attributeName), element?.name.namespaceUri));
}

function wordBooleanValue(value: string | undefined) {
    return value !== undefined && !['0', 'false', 'off'].includes(value.toLowerCase());
}

function styleToggleSummary(style: OoxmlXmlParent, elementName: string, key: string) {
    const element = directWordChild(style, elementName);
    return element ? { [key]: wordToggleEnabled(element) } : {};
}

function optionalNumberSummary(key: string, value: number | undefined) {
    return value === undefined ? {} : { [key]: value };
}

// A structural edit needs the table region definitions and header extent
// only. Do not resolve theme fonts or text formatting in that projection.
function parseTableStyle(style: OoxmlXmlElement, themeFonts?: WordTheme) {
    const level = (node: OoxmlXmlParent, conditions = new Map<string, TableStyle>()): TableStyle => {
        const table = parseTableSurface(directWordChild(node, 'tblPr'));
        const row = parseTableRowSurface(directWordChild(node, 'trPr'));
        if (!themeFonts) return { table, row, conditions };
        return {
            paragraph: parseParagraphProperties(directWordChild(node, 'pPr')),
            run: parseRunProperties(directWordChild(node, 'rPr'), themeFonts),
            table, row,
            cell: parseTableCellSurface(directWordChild(node, 'tcPr')),
            conditions,
        };
    };
    const conditions = new Map<string, TableStyle>();
    for (const conditional of directWordChildren(style, 'tblStylePr')) {
        const type = wordAttribute(conditional, 'type');
        if (type) conditions.set(type, level(conditional));
    }
    return level(style, conditions);
}

function mergeTableStyle(base: TableStyle | undefined, own: TableStyle | undefined): TableStyle {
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

function mergeTableSurface(base: TableProperties | undefined, own: TableProperties | undefined) {
    return {
        ...(base ?? {}),
        ...(own ?? {}),
        ...((base?.borders || own?.borders) ? { borders: { ...(base?.borders ?? {}), ...(own?.borders ?? {}) } } : {}),
        ...((base?.cellMargins || own?.cellMargins) ? { cellMargins: { ...base?.cellMargins, ...own?.cellMargins } } : {}),
    };
}

function mergeTableCellSurface(base: CellProperties | undefined, own: CellProperties | undefined) {
    return {
        ...(base ?? {}),
        ...(own ?? {}),
        ...((base?.borders || own?.borders) ? { borders: { ...(base?.borders ?? {}), ...(own?.borders ?? {}) } } : {}),
        ...((base?.margins || own?.margins) ? { margins: { ...(base?.margins ?? {}), ...(own?.margins ?? {}) } } : {}),
    };
}

function parseNumbering(document: OoxmlXmlDocument | undefined, relationships: ReadonlyMap<string, Relationship>, addResource: AddResource, themeFonts: WordTheme, partPath: string | undefined, pkg: OfficePackage, diagnostics: WordDiagnostic[], styles: Map<string, WordStyle>) {
    const levelsByInstance: ListContext['numbering'] = new Map<string, Map<number, ListLevel> | null>();
    if (!document || !partPath)
        return { levelsByInstance };
    const root = rootElement(document, 'numbering');
    const pictures = new Map<string, ListPicture>();
    for (const picture of directWordChildren(root, 'numPicBullet')) {
        const id = wordAttribute(picture, 'numPicBulletId');
        const blip = descendantsByLocalName(picture, 'blip')[0];
        const imageData = descendantsByLocalName(picture, 'imagedata')[0];
        const relationshipId = relationshipAttribute(blip, 'embed')
            ?? relationshipAttribute(blip, 'link')
            ?? relationshipAttribute(imageData, 'id');
        const link = relationshipId && relationships.get(relationshipId);
        const target = link && internalDocxTarget(link);
        if (!target || !isWordRelationship(link.type, 'image') || !pkg.hasPart(target)
            || (pkg.partTypes && !pkg.partTypes.get(target)?.startsWith('image/'))) {
            diagnostics.push({ code: 'numbering-picture-target', part: partPath, id: relationshipId, pictureId: id });
            continue;
        }
        const resourceId = addResource(target);
        if (!id || !resourceId)
            continue;
        const extent = descendantsByLocalName(picture, 'extent')
            .find((element: OoxmlXmlElement) => getOoxmlAttribute(element, undefined, 'cx'));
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
    const abstracts = new Map<string, ListAbstract>();
    const duplicateAbstracts = new Set<string>();
    for (const abstract of directWordChildren(root, 'abstractNum')) {
        const id = wordAttribute(abstract, 'abstractNumId');
        if (!id)
            continue;
        if (abstracts.has(id)) {
            duplicateAbstracts.add(id);
            diagnostics.push({code:'numbering-duplicate-abstract',part:partPath,id});
            continue;
        }
        const levels = new Map<number, ListLevel>();
        for (const level of directWordChildren(abstract, 'lvl')) {
            const index = numberingLevelIndex(level);
            if (index === undefined) continue;
            levels.set(index, parseNumberingLevel(level, index, pictures, themeFonts));
        }
        const restart = getOoxmlAttribute(abstract, OOXML_NAMESPACE.word2012, 'restartNumberingAfterBreak');
        abstracts.set(id, { id, levels,
            ...optional('restartNumberingAfterBreak', wordBoolean(restart, OOXML_NAMESPACE.wordprocessingml)),
            ...optional('name', wordAttribute(directWordChild(abstract, 'name'), 'val')),
            ...optional('multiLevelType', wordAttribute(directWordChild(abstract, 'multiLevelType'), 'val')),
            ...optional('styleLink', wordAttribute(directWordChild(abstract, 'styleLink'), 'val')),
            ...optional('numberingStyleLink', wordAttribute(directWordChild(abstract, 'numStyleLink'), 'val')),
        });
    }
    const instances: ListInstance[] = [];
    const identify = numberingIdentityIndex(partPath, diagnostics);
    for (const num of directWordChildren(root, 'num')) {
        const id = wordAttribute(num, 'numId');
        const abstractId = wordAttribute(directWordChild(num, 'abstractNumId'), 'val');
        const abstract = abstractId ? abstracts.get(abstractId) : undefined;
        const durable = getOoxmlAttribute(num, OOXML_NAMESPACE.word2016Cid, 'durableId');
        if (!id || id === '0' || !abstractId) {
            identify(durable, id);
            continue;
        }
        if (!abstract) diagnostics.push({code:'numbering-missing-abstract',part:partPath,id,abstractId});
        const overrides: { index:number; startOverride?:number; level?:ReturnType<typeof parseNumberingLevel> }[] = [];
        for (const override of directWordChildren(num, 'lvlOverride')) {
            const index = numberingLevelIndex(override);
            if (index === undefined) continue;
            const ownLevel = directWordChild(override, 'lvl');
            const level = ownLevel && parseNumberingLevel(ownLevel, index, pictures, themeFonts);
            const startOverride = numberAttribute(directWordChild(override, 'startOverride'), 'val');
            overrides.push({ index, ...optional('startOverride', startOverride), ...(level ? { level } : {}) });
        }
        const instance = { id, abstractId, overrides, levels: [] };
        identify(durable, id, abstract && instance);
        instances.push(instance);
    }
    resolveNumberingInstances(instances, abstracts, duplicateAbstracts, styles, levelsByInstance, partPath, diagnostics);
    const restartAfterSection = new Set(instances.filter(item =>
        abstracts.get(item.abstractId)?.restartNumberingAfterBreak === true).map(item => item.id));
    return { levelsByInstance, restartAfterSection, summary: { partPath, pictures: [...pictures.values()], instances,
        abstracts: [...abstracts.values()].map(entry => ({ ...entry, levels: [...entry.levels.values()] })),
    } };
}

// numStyleLink refers to a numbering style, whose pPr/numPr selects an
// instance. Definitions may occur in either order. Resolve after indexing
// both collections, without importing counter state from the linked list.
function resolveNumberingInstances(instances: ListInstance[], abstracts: Map<string, ListAbstract>, duplicateAbstracts: Set<string>, styles: Map<string, WordStyle>, resolved: ListContext['numbering'], part: string | undefined, diagnostics: WordDiagnostic[]) {
    const byId = new Map<string, ListInstance | undefined>();
    for (const instance of instances) {
        if (byId.has(instance.id)) {
            diagnostics.push({code:'numbering-duplicate-instance',...optionalField('part', part),id:instance.id});
            byId.set(instance.id, undefined);
        } else byId.set(instance.id, instance);
    }
    for (const first of instances) {
        const chain: ListInstance[] = [], seen = new Set<string>();
        let instance = first;
        let base: Map<number,ListLevel> | null | undefined;
        while (instance) {
            const {id,abstractId} = instance;
            if (resolved.has(id)) {
                base = resolved.get(id);
                break;
            }
            if (seen.has(id)) {
                diagnostics.push({code:'numbering-style-cycle',...optionalField('part', part),id,ids:[...seen]});
                break;
            }
            seen.add(id);
            chain.push(instance);
            const rule = abstracts.get(abstractId);
            if (!byId.get(id) || !rule || duplicateAbstracts.has(abstractId)) break;
            const styleId = rule.numberingStyleLink;
            if (styleId === undefined) {
                base = rule.levels;
                break;
            }
            const style = styles?.get(styleId);
            const target = style?.summary.type === 'numbering' ? style.paragraph.numberingId : undefined;
            const linked = target && byId.get(target);
            if (!linked) {
                diagnostics.push({code:'numbering-style-target',...optionalField('part', part),id,styleId,target});
                break;
            }
            instance.linkedNumberingId = linked.id;
            instance = linked;
        }
        for (const entry of chain.reverse()) {
            // null distinguishes a broken link from a legitimate zero-level
            // definition. A dangling target must not pick up unrelated rules.
            if (base) {
                base = new Map(base);
                for (const override of entry.overrides) {
                    const {index,level,startOverride} = override;
                    const inherited = level ?? base.get(index);
                    if (inherited) base.set(index, startOverride === undefined ? inherited : {...inherited,start:startOverride});
                }
            }
            entry.levels = base ? [...base.values()] : [];
            resolved.set(entry.id, base ?? null);
        }
    }
}

function numberingLevelIndex(node: OoxmlXmlElement) {
    const level = numberAttribute(node, 'ilvl');
    return level !== undefined && Number.isInteger(level) && level >= 0 && level <= 8 ? level : undefined;
}

function parseNumberingLevel(level: OoxmlXmlElement, index: number, pictures: Map<string, ListPicture>, themeFonts: WordTheme) {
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
        ...(restart === 0 || restart !== undefined && Number.isInteger(restart) && restart >= 1 && restart <= index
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

function parseWordBlocks(nodes: OoxmlXmlNode[], relationships: ReadonlyMap<string, Relationship>, context: ParseContext, tableTextStyle?: Pick<TableStyle,'run'|'paragraph'>, sourcePartPath = context.documentPart, location: ParseLocation = {}): WordBlock[] {
    if (nodes.length>1) prepareWordFieldScans(nodes,context.fieldScans);
    const blocks: WordBlock[] = [];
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
                        blocks.push(...parseWordBlocks([itemAt(items, itemIndex)], relationships, context, tableTextStyle, sourcePartPath, {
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

function parseAltChunk(element: OoxmlXmlElement, relationships: ReadonlyMap<string, Relationship>, context: ParseContext) {
    const relationshipId = relationshipAttribute(element, 'id');
    const relationship = relationshipId ? relationships.get(relationshipId) : undefined;
    const target = internalDocxTarget(relationship);
    const issue = (code: string,extra: Omit<WordDiagnostic,'code'>={}) => context.partDiagnostics?.push({code,part:context.storyOwner ?? context.documentPart,
        role:'aFChunk',id:relationshipId,target:relationship?.target,...extra});
    if (!relationship || !isWordRelationship(relationship.type, 'aFChunk') || !target || !context.pkg.hasPart(target)) {
        issue(!relationship ? 'missing-import-relationship' : !isWordRelationship(relationship.type, 'aFChunk')
            ? 'invalid-import-relationship' : !target ? 'external-import' : 'missing-import');
        return undefined;
    }
    const source = parseWordAltChunkSource(context.pkg, target);
    if (source.recovery) issue('damaged-import', {detail:source.recovery.detail});
    else if (source.sourceKind==='binary') issue('unsupported-import-type', {contentType:source.contentType});
    const paragraph = (runs: readonly import('../wordTypes.js').WordAltChunkMaterializedRun[]) => ({ type: 'paragraph' as const, text: runs.map(run => run.text).join(''), runs });
    const blocks = source.materialized.map(block => {
        if (block.type === 'table') return { type: 'table' as const, rows: block.rows.map(row => ({
            cells: row.map(runs => ({ blocks: [paragraph(runs)] })),
        })) };
        const heading = /^Heading([1-9])$/u.exec(block.styleId ?? '');
        const runs = heading ? block.runs.map(run => ({ bold: true, fontSize: Math.max(12, 22 - Number(heading[1]) * 2), ...run })) : block.runs;
        return { ...block, ...paragraph(runs), ...(block.listType === 'bullet' ? { listMarker: { text: '•' } } : {}) };
    });
    return {
        type: 'alt-chunk' as const,
        id: context.altChunkId?.(element) ?? `word:alt-chunk:${relationshipId}`,
        relationshipId,
        partPath: target,
        sourceResourceId: context.addResource(target),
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
type BoundParagraph = {source?:OoxmlXmlElement; input:ParagraphInput};
const inlineIds = new WeakMap<object,string>();
const inlineInputs = new WeakMap<readonly WordRun[],BoundParagraph>();
function bindParagraphInputs(runs: readonly WordRun[], entry: BoundParagraph) {
    inlineInputs.set(runs, entry);
    bindWordFormatSources(runs, entry.input);
}

export function inlineParagraphId(source: object) { return inlineIds.get(source); }
export function inlineParagraphInput(source: OoxmlXmlElement, paragraph: { id:string; runs:readonly WordRun[] }) {
    const entry = inlineInputs.get(paragraph.runs);
    if (!entry?.source || entry.source !== source || entry.input.id !== paragraph.id) return;
    return entry.input;
}

export function projectEditedInlineParagraph(source: OoxmlXmlElement, input: ParagraphInput, propertiesChanged = false, literal?: InlineLiteral) {
    // Reuse unchanged runs only when native and projected run boundaries
    // matched one-for-one. Read the text from the new immutable AST leaf.
    if (literal && !propertiesChanged) {
        const [runIndex, textIndex, childIndex] = literal.path;
        if (runIndex === undefined || textIndex === undefined || childIndex === undefined) throw new Error('Expected DOCX text at the edited run path');
        const run = source.children[runIndex];
        const textNode = run?.kind==='element' && run.children[textIndex];
        const leaf = textNode && textNode.kind==='element' && textNode.children[childIndex];
        if (!leaf || leaf.kind!=='text') throw new Error('Expected DOCX text at the edited run path');
        const value = leaf.value;
        const { previous, runIndex: index, offset, limit } = literal;
        const runs = [...previous.runs];
        runs[index] = { ...runs[index], text: value };
        const text = runs.length === 1 ? value : previous.text.slice(0,offset) + value + previous.text.slice(limit);
        inlineIds.set(source, input.id);
        bindParagraphInputs(runs, { source, input });
        return { runs, text, ...optional('textId', getOoxmlAttribute(source, OOXML_NAMESPACE.word2010, 'textId')) };
    }
    const { paragraphRun, relationships, styles, themeFonts, documentPart } = input;
    const inline = parseInlineNodes(source.children, {
        paragraphRun, relationships,
        hardBreaks: new Map(wordHardBreaks(source).map(({ node }, index) => [node, index])),
    }, { documentPart, styles, themeFonts, hiddenFieldText: new WeakSet<OoxmlXmlElement>(), fieldResultNodes: new WeakMap<OoxmlXmlElement, { field: WordField; continuation: boolean }>(),
        emptyFieldBoundaries: new WeakMap<OoxmlXmlElement, WordField>(), simpleFieldNodes: new WeakMap<OoxmlXmlElement, WordField>() });
    inlineIds.set(source, input.id);
    bindParagraphInputs(inline.runs, { source, input });
    const result = { runs: inline.runs, text: inline.runs.map((run) => run.text).join(''),
        ...optional('textId', getOoxmlAttribute(source, OOXML_NAMESPACE.word2010, 'textId')) };
    if (!propertiesChanged) return result;
    const directParagraphFormat = parseParagraphProperties(directWordChild(source, 'pPr'));
    return { ...result, directParagraphFormat,
        paragraphFormat: themedParagraph(themeFonts, ...input.formatSources, directParagraphFormat) };
}

function themedParagraph(themeFonts: WordTheme, ...sources: (ParagraphProperties|undefined)[]) {
    return themedWordSurface(themeFonts?.themePalette, mergeParagraphFormats(...sources));
}

function parseParagraph(paragraph: OoxmlXmlElement, relationships: WordRelationships, context: ParseContext, tableTextStyle: Pick<TableStyle,'run'|'paragraph'> | undefined, sourcePartPath = context.documentPart, location: ParseLocation = {}) {
    const index = context.paragraphIndex++;
    const anchor = context.sourceNodes.get(paragraph);
    const id = paragraphIdentifier(paragraph, anchor?.index ?? index);
    context.nativeParagraphIds.set(paragraph, id);
    registerBookmarks(paragraph, id, context);
    if (sourcePartPath === context.documentPart) registerWordPermissionRanges(paragraph, id, context.wordPermissions);
    if (sourcePartPath === (context.storyOwner ?? context.documentPart)) {
        registerCommentRanges(paragraph, id, context);
        registerNoteReferences(paragraph, id, context);
    }
    registerFields(paragraph, id, context, sourcePartPath);
    const properties = directWordChild(paragraph, 'pPr');
    const directProperties = parseParagraphProperties(properties);
    const reviewMarkers = [...wordRevisionMarkers(properties), ...wordRevisionMarkers(directWordChild(properties, 'rPr'), properties)];
    const styleId = directProperties.styleId;
    const style = styleId
        ? resolveLinkedStyle(context.styles, styleId, 'paragraph')
        : context.defaultParagraphStyle;
    const numberingId = directProperties.numberingId ?? style?.paragraph.numberingId;
    const levels = numberingId && context.numbering.get(numberingId) || undefined;
    const associated = directProperties.numberingId === undefined && styleId
        ? [...(levels?.values() ?? [])].find(level => level.paragraphStyleId === styleId)?.index
        : undefined;
    const numberingLevel = numberingId === '0' ? undefined : directProperties.numberingLevel ?? associated ?? style?.paragraph.numberingLevel;
    const numberingDefinition = levels?.get(numberingLevel ?? 0);
    // MS-DOCX 2.3.1. Only the 11/12 pt and left defaults yield to a
    // table definition. Retain the same layers for subsequent Agent reads.
    let paragraphStyleRun = style?.run;
    let styleFormat = style?.paragraph;
    if (tableTextStyle && !context.tableStyleOverride) {
        if (style?.defaultSize && paragraphStyleRun && (paragraphStyleRun.fontSize === 11 || paragraphStyleRun.fontSize === 12)
            && tableTextStyle.run?.fontSize !== undefined) {
            paragraphStyleRun = { ...paragraphStyleRun };
            delete paragraphStyleRun.fontSize;
        }
        if (style?.defaultJustification && styleFormat?.alignment === 'left' && tableTextStyle.paragraph?.alignment !== undefined) {
            styleFormat = { ...styleFormat };
            delete styleFormat.alignment;
        }
    }
    const paragraphFormat = themedParagraph(context.themeFonts,context.defaultParagraph, tableTextStyle?.paragraph, numberingDefinition?.paragraphFormat,
        styleFormat, directProperties);
    // A cell without w:pStyle uses the document default only as a fallback.
    // Retain its font metrics but let the table's own ink accompany its fill.
    // Explicit paragraph styles, character styles and runs still win.
    if (!styleId && tableTextStyle?.run?.color && paragraphStyleRun) {
        paragraphStyleRun={...paragraphStyleRun};
        for (const key of ['color','themeColor','themeTint','themeShade'] as const) delete paragraphStyleRun[key];
    }
    const paragraphRun = {
        ...context.defaultRun,
        ...(tableTextStyle?.run ?? {}),
        ...(paragraphStyleRun ?? {}),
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
    const outlineLevel = numberAttribute(directWordChild(directWordChild(paragraph, 'pPr'), 'outlineLvl'), 'val')
        ?? style?.summary.outlineLevel;
    const heading = outlineLevel !== undefined && outlineLevel >= 0 && outlineLevel < 9 || /^Heading[1-9]$/iu.test(styleId ?? '');
    const listMarker = numberingId ? nextListMarker(context, numberingId, numberingLevel ?? 0, heading) : undefined;
    const text = inline.runs.map((run) => run.text).join('');
    const block = {
        type: 'paragraph' as const,
        id,
        ...optional('paraId', getOoxmlAttribute(paragraph, OOXML_NAMESPACE.word2010, 'paraId')),
        ...optional('textId', getOoxmlAttribute(paragraph, OOXML_NAMESPACE.word2010, 'textId')),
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
    bindParagraphInputs(block.runs, { ...optionalField('source', editableSource), input: { id, paragraphRun, relationships,
        defaultRun: context.defaultRun, ...optionalField('tableRun', tableTextStyle?.run), ...optionalField('styleRun', paragraphStyleRun),
        formatSources: [context.defaultParagraph, tableTextStyle?.paragraph, numberingDefinition?.paragraphFormat, styleFormat],
        styles: context.styles, themeFonts: context.themeFonts, documentPart: context.documentPart } });
    // VML/OLE and retained drawings have a separate display block, but
    // the owning paragraph is still the original XML anchor.
    for (const image of inline.images) if (!image.inParagraph) image.anchorParagraphId = id;
    return [block, ...inline.images];
}
export { wordRevisionMarkers, DEFAULT_PAGE_LAYOUT, wordNamespaces, INKML_NAMESPACE, parseWordGlossary, parseRevisionSummaries, deduplicateWordStructuralRevisionSummaries, collapseWordMoveRevisionSummaries, collapseWordMoveRevisionSide, parseWordMovePairMetadata, revisionSummaryType, revisionSummaryText, wordToggleEnabled, parseStyles, parseStylePropertySet, optionalStyleProperty, mergeStylePropertySets, mergeStylePropertyElements, stylePropertyElementIdentity, resolveLinkedStyle, parseLatentStyles, latentStyleSummary, optionalOnOffAttribute, wordBooleanValue, styleToggleSummary, optionalNumberSummary, parseTableStyle, mergeTableStyle, mergeTableSurface, mergeTableCellSurface, parseNumbering, parseNumberingLevel, parseWordBlocks, parseAltChunk, parseParagraph };
