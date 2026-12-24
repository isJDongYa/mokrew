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
import { hasKey, optionalField, itemAt } from '@mokrew/contracts/field-values';
import type { WordTable, WordParagraph, WordChunk, WordDrawing, ParseContext, ParseLocation, PageStory, StoryReference, StoryPart, WordDiagnostic, ScannedField, WordField } from './model.js';
import type { ParagraphProperties } from './model.js';
import type { OfficePackage, OoxmlXmlElement, OoxmlXmlNode, OoxmlXmlParent, Relationship } from '@mokrew/document/opc/ooxml/index';
import { bindingChecksumNamespace } from '../wordBindingChecksum.js';
import { officeChild, wordControlFeatures, wordRepeatedSection } from './wordOfficeFeatures.js';
import { commentDurableId as normalizeCommentDurableId } from '../wordDurableId.js';
import { wordControlBinding } from '../wordControlBinding.js';
import { internalDocxTarget } from '../opc/internalTarget.js';
import { readFieldStamp } from '../fieldCache.js';
import { OOXML_NAMESPACE, childOoxmlElements, findOoxmlElements, getOoxmlAttribute } from '@mokrew/document/opc/ooxml/index';
import { wordMergeField } from '../wordMailMergeRules.js';
import { readWordInteractiveField } from '../wordInteractiveFields.js';
import { readWordFieldDirective } from '../wordFieldDirectives.js';
import { readWordReferenceEntry } from '@mokrew/docx-shared/reference-entries';
import { wordBibliographicSourceTags } from '../wordBibliographyFields.js';
import { scanWordParagraphFields, wordCachedFieldText, wordFieldText, wordFieldValue } from '../wordFieldNodes.js';
import { hyperlinkFieldMetadata } from '@mokrew/docx-shared/field-syntax';
import './wordAltChunk.js';
import { parseWordNoteNumbering, wordInfrastructureAst } from './wordInfrastructure.js';
import './wordExtension.js';
import { parseRelationships } from '@mokrew/document/opc/projection/xml';
import './wordDrawing.js';
import '../wordIdentifiers.js';
import { pageStoryParagraphs, pageStoryText } from '../wordPageStories.js';
import { readWordWatermarks, removeWordWatermarkNodes, wordWatermarkNodes } from '../wordWatermarks.js';
import { inspectWordCustomXmlBinding, wordCustomXmlSelectionValue } from './customXmlBinding.js';
import { wordNamespaces, wordToggleEnabled, optionalOnOffAttribute, parseWordBlocks } from './word.part01.js';
import './word.part02.js';
import {
  parsePageLayout, parsePart, rootElement, relatedPart, directWordChild, directWordChildren,
  descendantsByLocalName, isWord, wordAttribute, numberAttribute, elementText, visibleText, blockText,
  symbolText, onOffValue, onOffProperty, pointProperty, points, optional,
} from './word.part04.js';

import { readWordLinkedField } from '../wordLinkedFields.js';
import { wordBoolean, wordDecimal, wordMeasure, wordTablePercentage } from './wordSchemaValues.js';

function parseTableWidth(element: OoxmlXmlElement | undefined) {
    if (!element)
        return undefined;
    const type = wordAttribute(element, 'type') ?? 'dxa';
    if (type === 'auto' || type === 'nil')
        return { type: 'auto' };
    const lexical = wordAttribute(element, 'w');
    const namespace = element.name.namespaceUri;
    const value = type === 'pct' ? wordTablePercentage(lexical, namespace)
        : wordMeasure(lexical, 20, { signed: true, allowInteger: namespace === OOXML_NAMESPACE.wordprocessingml });
    if (value === undefined) return undefined;
    if (type === 'pct') return { type: 'percent', value };
    if (type === 'dxa') return { type: 'points', value };
    return undefined;
}

function tableMeasurePoints(element: OoxmlXmlElement | undefined) {
    const width = parseTableWidth(element);
    return width?.type === 'points' ? width.value : undefined;
}

function parseTableBorders(element: OoxmlXmlElement | undefined) {
    if (!element)
        return undefined;
    const entries = [
        ['top', 'top'],
        ['right', 'right'],
        ['bottom', 'bottom'],
        ['left', 'left'],
        ['insideH', 'insideHorizontal'],
        ['insideV', 'insideVertical'],
        ['tl2br','diagonalDown'], ['tr2bl','diagonalUp'],
    ] as const;
    const output: Record<string, import('../wordTypes.js').WordTableBorderEdit> = {};
    for (const [xmlName, propertyName] of entries) {
        const logical = xmlName === 'left' ? 'start' : xmlName === 'right' ? 'end' : undefined;
        const border = (logical && directWordChild(element, logical)) || directWordChild(element, xmlName);
        const style = wordAttribute(border, 'val');
        if (!border || !style)
            continue;
        const size = numberAttribute(border, 'sz');
        const space = numberAttribute(border, 'space');
        const color = ooxmlColor(wordAttribute(border, 'color'));
        output[propertyName] = {
            style,
            ...optional('color', color),
            ...wordSurfaceTheme(border, ['themeColor', 'themeTint', 'themeShade']),
            ...(size !== undefined ? { size: size / 8 } : {}),
            ...(space !== undefined ? { space } : {}),
        };
    }
    return Object.keys(output).length > 0 ? output : undefined;
}

function parseShading(element: OoxmlXmlElement | undefined) {
    if (!element)
        return undefined;
    const pattern = wordAttribute(element, 'val');
    const color = ooxmlColor(wordAttribute(element, 'color'));
    const fill = ooxmlColor(wordAttribute(element, 'fill'));
    if (!pattern && !color && !fill)
        return undefined;
    return {
        ...optional('pattern', pattern),
        ...optional('color', color),
        ...optional('fill', fill),
        ...wordSurfaceTheme(element, ['themeColor', 'themeTint', 'themeShade']),
        ...optional('themeFill', wordAttribute(element,'themeFill')),
        ...optional('themeFillTint', wordAttribute(element,'themeFillTint')),
        ...optional('themeFillShade', wordAttribute(element,'themeFillShade')),
    };
}

function parseCellMargins(element: OoxmlXmlElement | undefined) {
    if (!element)
        return undefined;
    const output: Record<string, number> = {};
    for (const side of ['top', 'right', 'bottom', 'left']) {
        const logical = side === 'left' ? 'start' : side === 'right' ? 'end' : undefined;
        const value = tableMeasurePoints((logical && directWordChild(element, logical)) || directWordChild(element, side));
        if (value !== undefined)
            output[side] = value;
    }
    return Object.keys(output).length > 0 ? output : undefined;
}

function twipPoints(value: string | undefined) {
    return points(value);
}

function ooxmlColor(value: string | undefined) {
    if (!value || value === 'auto' || value === 'none')
        return undefined;
    return /^[0-9a-f]{6}$/iu.test(value) ? `#${value.toUpperCase()}` : undefined;
}

function onOffElement(element: OoxmlXmlElement | undefined) {
    if (!element)
        return false;
    const value = wordAttribute(element, 'val');
    return value === undefined || wordBoolean(value, element.name.namespaceUri) === true;
}

function parseWordBody(body: OoxmlXmlElement, relationships: ReadonlyMap<string, Relationship>, context: ParseContext) {
    const blocks: (WordParagraph | WordTable | WordDrawing | WordChunk)[] = [];
    const ranges: { section: OoxmlXmlElement | undefined; startBlockIndex: number; endBlockIndex: number }[] = [];
    let startBlockIndex = 0;
    let hasBodySectionProperties = false;
    for (const node of body.children) {
        if (node.kind !== 'element')
            continue;
        blocks.push(...parseWordBlocks([node], relationships, context));
        const paragraphSection = isWord(node, 'p')
            ? directWordChild(directWordChild(node, 'pPr'), 'sectPr')
            : undefined;
        const bodySection = isWord(node, 'sectPr') ? node : undefined;
        const section = paragraphSection ?? bodySection;
        if (!section)
            continue;
        ranges.push({ section, startBlockIndex, endBlockIndex: blocks.length });
        startBlockIndex = blocks.length;
        if (paragraphSection && context.restartAfterSection?.size) {
            for (const id of context.listCounters.keys()) {
                if (context.restartAfterSection.has(id)) context.listCounters.delete(id);
            }
        }
        if (bodySection)
            hasBodySectionProperties = true;
    }
    if (!hasBodySectionProperties || ranges.length === 0) {
        ranges.push({ section: undefined, startBlockIndex, endBlockIndex: blocks.length });
    }
    let inheritedHeaders: PageStory[] = [];
    let inheritedFooters: PageStory[] = [];
    const sections = ranges.map(({ section, startBlockIndex: start, endBlockIndex: end }, index) => {
        inheritedHeaders = mergeInheritedStoryReferences(inheritedHeaders, parseStoryReferences(section, 'headerReference', relationships, context, index));
        inheritedFooters = mergeInheritedStoryReferences(inheritedFooters, parseStoryReferences(section, 'footerReference', relationships, context, index));
        const noteNumbering = parseWordNoteNumbering(section);
        return {
            id: `word:section:${index}`,
            startBlockIndex: start,
            endBlockIndex: end,
            pageLayout: parsePageLayout(section, relationships, context),
            differentFirstPage: wordToggleEnabled(directWordChild(section, 'titlePg')),
            headers: inheritedHeaders,
            footers: inheritedFooters,
            ...(noteNumbering ? { noteNumbering } : {}),
        };
    });
    return { blocks, sections };
}

function mergeInheritedStoryReferences(inherited: PageStory[], explicit: StoryReference[]) {
    const byType = new Map(inherited.map((story) => [story.type, { ...story, inherited: true }]));
    for (const story of explicit) {
        // An explicit, broken binding must not reveal a previous section's content.
        if ('invalid' in story) {
            if (story.type !== undefined) byType.delete(story.type);
        }
        else byType.set(story.type, { ...story, inherited: false });
    }
    return ['default', 'first', 'even'].flatMap((type) => {
        const story = byType.get(type);
        return story ? [story] : [];
    });
}

function parseStoryReferences(section: OoxmlXmlElement | undefined, localName: string, relationships: ReadonlyMap<string, Relationship>, context: ParseContext, index: number) {
    if (!section) return [];
    const ns = section.name.namespaceUri;
    const rel = ns === OOXML_NAMESPACE.strictWordprocessingml
        ? OOXML_NAMESPACE.strictRelationshipAttributes : OOXML_NAMESPACE.relationshipAttributes;
    const refs = directWordChildren(section, localName);
    const variants = refs.map((node: OoxmlXmlElement) => getOoxmlAttribute(node, ns, 'type'));
    const seen = new Set<string | undefined>();
    const duplicate = new Set<string | undefined>();
    for (const variant of variants) {
        if (seen.has(variant)) duplicate.add(variant);
        seen.add(variant);
    }
    return refs.flatMap<StoryReference>((reference: OoxmlXmlElement, position) => {
        const type = variants[position];
        const relationshipId = getOoxmlAttribute(reference, rel, 'id');
        const role = localName === 'headerReference' ? 'header' : 'footer';
        const link = relationshipId ? relationships.get(relationshipId) : undefined;
        const partPath = internalDocxTarget(link);
        const reject = (code: string) => {
            context.partDiagnostics.push({code, role, part: context.storyOwner ?? context.documentPart,
                sectionId:'word:section:' + index, ...optionalField('variant', type), id:relationshipId, target:partPath ?? link?.target});
            return [{ ...optional('type',type), invalid: true as const }];
        };
        if (!type || !['first','even','default'].includes(type)) return reject('story-variant');
        if (duplicate.has(type)) return reject('ambiguous-story-variant');
        if (reference.name.namespaceUri !== ns || !link || link.type !== rel + '/' + role) return reject('story-relationship');
        if (!partPath || !context.pkg.hasPart(partPath)) return reject(partPath ? 'missing-story' : 'external-story');
        if (context.pkg.partTypes && context.pkg.partTypes.get(partPath) !==
            'application/vnd.openxmlformats-officedocument.wordprocessingml.' + role + '+xml')
            return reject('story-content-type');
        const document = parsePart(context.pkg, partPath, context.schemaFamilies);
        const root = childOoxmlElements(document)[0];
        if (!root || root.name.namespaceUri !== ns || root.name.localName !== (role === 'header' ? 'hdr' : 'ftr')) return reject('story-root');
        const storyRelations = parseRelationships(context.pkg, partPath);
        const watermarkNodes = localName === 'headerReference' ? wordWatermarkNodes(root) : [];
        const watermarks = readWordWatermarks(watermarkNodes, storyRelations, context.addResource);
        removeWordWatermarkNodes(root, watermarkNodes);
        const paragraph = directWordChild(root, 'p');
        const pageInstructions = paragraph
            ? descendantsByLocalName(paragraph, 'fldSimple')
                .filter((field) => wordNamespaces.has(field.name.namespaceUri))
                .map((field) => wordAttribute(field, 'instr')?.trim().toUpperCase())
            : [];
        const pageNumber = pageInstructions.includes('PAGE')
            ? pageInstructions.includes('NUMPAGES') ? 'pageOfPages' : 'page'
            : undefined;
        return [{
                type,
                partPath,
                blocks: parseWordBlocks(root.children, storyRelations, context, undefined, partPath),
                ...(watermarks.length ? { watermarks } : {}),
                textParagraphs: pageStoryParagraphs(root, root.name.namespaceUri).map(({ slots }) => slots.map(pageStoryText)),
                ...(paragraph ? { editableText: editableWordStoryPrefix(paragraph) } : {}),
                ...(pageNumber ? { pageNumber } : {}),
            }];
    });
}

function editableWordStoryPrefix(paragraph: OoxmlXmlElement) {
    const firstFieldIndex = paragraph.children.findIndex(node => (node.kind === 'element' && isWord(node, 'fldSimple')));
    const prefix = firstFieldIndex >= 0
        ? paragraph.children.slice(0, firstFieldIndex)
        : paragraph.children;
    return prefix.map(editableWordStoryText).join('');
}

function editableWordStoryText(node: OoxmlXmlNode): string {
    if (node.kind !== 'element')
        return '';
    if (isWord(node, 'fldSimple') || isWord(node, 'instrText') || isWord(node, 'delInstrText'))
        return '';
    if (isWord(node, 't') || isWord(node, 'delText'))
        return elementText(node);
    if (isWord(node, 'tab'))
        return '\t';
    if (isWord(node, 'br') || isWord(node, 'cr'))
        return '\n';
    return node.children.map(editableWordStoryText).join('');
}

function parseComments(pkg: OfficePackage, relationships: ReadonlyMap<string, Relationship>, context: ParseContext, story: StoryPart | undefined) {
    if (!story) return [];
    const { part, items, links: partRelationships } = story;
    const companion = (role: string, fallback: string) => {
        const link = [...relationships.values()].find(item => item.type.endsWith('/' + role));
        if (!link) return !context.storyOwner && pkg.hasPart(fallback) ? fallback : undefined;
        const target = internalDocxTarget(link);
        return target && pkg.hasPart(target) ? target : undefined;
    };
    const issue = (code: string, target: string | undefined, detail: Omit<WordDiagnostic,'code'>) => context.partDiagnostics?.push({code, ...optionalField('part', target), ...detail});
    const records = items.map((comment) => {
        const id = wordAttribute(comment, 'id') ?? '';
        const paragraph = findOoxmlElements(comment, comment.name.namespaceUri, 'p').at(-1);
        const paragraphId = getOoxmlAttribute(paragraph, OOXML_NAMESPACE.word2010, 'paraId')?.toUpperCase();
        return {id, comment, paragraphId};
    });
    // Never assign a reply or a task to the last of two indistinguishable
    // owners. Preserve malformed records in the native part and report them.
    const owners = new Map<string|undefined,string|undefined>();
    for (const {id, paragraphId} of records) {
        if (!paragraphId) continue;
        if (!owners.has(paragraphId)) owners.set(paragraphId, id);
        else {
            owners.set(paragraphId, undefined);
            issue('ambiguous-comment-paragraph', part, {paragraphId});
        }
    }
    const extendedPart = companion('commentsExtended', 'word/commentsExtended.xml');
    const commentsIdsPart = companion('commentsIds', 'word/commentsIds.xml');
    const extraPart = companion('commentsExtensible', 'word/commentsExtensible.xml');
    const rows = (target: string | undefined, namespace: string, root: string, name: string) => {
        if (!target) return [];
        const element = childOoxmlElements(parsePart(pkg, target, context.schemaFamilies), namespace, root)[0];
        if (!element) {
            issue('comment-extension-root', target, {root});
            return [];
        }
        return childOoxmlElements(element, namespace, name);
    };
    const extensions = new Map<string|undefined,OoxmlXmlElement|undefined>();
    for (const entry of rows(extendedPart, OOXML_NAMESPACE.word2012, 'commentsEx', 'commentEx')) {
        const paragraphId = getOoxmlAttribute(entry, OOXML_NAMESPACE.word2012, 'paraId')?.toUpperCase();
        if (!owners.get(paragraphId)) issue('orphan-comment-extension', extendedPart, {paragraphId});
        else if (extensions.has(paragraphId)) {
            extensions.set(paragraphId, undefined);
            issue('duplicate-comment-extension', extendedPart, {paragraphId});
        } else extensions.set(paragraphId, entry);
    }
    const ids = new Map<string|undefined,string|undefined>(), durableOwners = new Map<string|undefined,string|undefined>();
    for (const entry of rows(commentsIdsPart, OOXML_NAMESPACE.word2016Cid, 'commentsIds', 'commentId')) {
        const paragraphId = getOoxmlAttribute(entry, OOXML_NAMESPACE.word2016Cid, 'paraId')?.toUpperCase();
        const raw = getOoxmlAttribute(entry, OOXML_NAMESPACE.word2016Cid, 'durableId');
        const durableId = normalizeCommentDurableId(raw);
        if (!durableId)
            issue('invalid-comment-durable-id', commentsIdsPart, {paragraphId, durableId: raw});
        if (!owners.get(paragraphId)) issue('orphan-comment-id', commentsIdsPart, {paragraphId});
        if (!durableId) continue;
        if (durableOwners.has(durableId)) {
            issue('duplicate-comment-durable-id', commentsIdsPart, {durableId});
            durableOwners.set(durableId, undefined);
        } else durableOwners.set(durableId, paragraphId);
        if (ids.has(paragraphId)) {
            issue('duplicate-comment-id-mapping', commentsIdsPart, {paragraphId});
            ids.set(paragraphId, undefined);
        } else ids.set(paragraphId, durableId);
    }
    const extras = new Map<string|undefined,OoxmlXmlElement|undefined>();
    for (const entry of rows(extraPart, OOXML_NAMESPACE.word2018Cid, 'commentsExtensible', 'commentExtensible')) {
        const raw = getOoxmlAttribute(entry, OOXML_NAMESPACE.word2018Cid, 'durableId');
        const durableId = normalizeCommentDurableId(raw);
        const key = durableOwners.get(durableId);
        if (!durableId || !key || !owners.get(key) || ids.get(key) !== durableId) {
            issue('orphan-comment-extensible', extraPart, {durableId: raw});
        } else if (extras.has(durableId)) {
            issue('duplicate-comment-extensible', extraPart, {durableId});
            extras.set(durableId, undefined);
        } else extras.set(durableId, entry);
    }
    return records.map(({ id, comment, paragraphId }) => {
        const unique = paragraphId && owners.get(paragraphId) === id;
        const extension = unique ? extensions.get(paragraphId) : undefined;
        const parentParagraphId = getOoxmlAttribute(extension, OOXML_NAMESPACE.word2012, 'paraIdParent')?.toUpperCase();
        const replyToCommentId = parentParagraphId && owners.get(parentParagraphId);
        if (parentParagraphId && !replyToCommentId)
            issue('missing-comment-parent', extendedPart, {id, paragraphId, parentParagraphId});
        const identity = unique ? ids.get(paragraphId) : undefined;
        const durableId = identity && durableOwners.get(identity) === paragraphId ? identity : undefined;
        const extra = extras.get(durableId);
        // Entity information belongs to this extension record, not the
        // author's name or the order of comments in the main part.
        const extensionList = officeChild(extra, OOXML_NAMESPACE.word2018Cid, 'extLst');
        const entities = extensionList && childOoxmlElements(extensionList, OOXML_NAMESPACE.word2018, 'ext')
            .flatMap(item => childOoxmlElements(item, OOXML_NAMESPACE.word2026CommentEntityInfo, 'commentEntityInfo'))
            .flatMap(entity => {
                const raw = getOoxmlAttribute(entity, OOXML_NAMESPACE.word2026CommentEntityInfo, 'entityType') ?? '0';
                const value = Number(raw);
                return /^[0-9]+$/u.test(raw) && value <= 0xffffffff ? [{entityType: value}] : [];
            });
        const range = context.commentRanges.get(id);
        // A lone boundary is a recovery point at that marker, not at the
        // reference run. Keep its diagnostic distinct from a true point.
        const paired = range?.start && range.end;
        const single = !paired && (range?.start ?? range?.end);
        const anchorKind = !range?.reference ? 'unresolved' : paired ? 'range' : single ? 'single-marker' : 'point';
        if (single) issue('unpaired-comment', context.storyOwner ?? context.documentPart, {id, paragraphId:single.paragraphId});
        const point = single || range?.reference;
        const start = paired ? range.start : point;
        const end = paired ? range.end : point;
        const blocks = parseWordBlocks(comment.children, partRelationships, context, undefined, part);
        return {
            id,
            partPath: part,
            author: wordAttribute(comment, 'author') ?? '',
            ...optional('initials', wordAttribute(comment, 'initials')),
            ...optional('date', wordAttribute(comment, 'date')),
            text: blockText(blocks),
            blocks,
            anchorKind,
            ...optional('startParagraphId', start?.paragraphId),
            ...optional('startOffset', start?.offset),
            ...optional('endParagraphId', end?.paragraphId),
            ...optional('endOffset', end?.offset),
            ...optional('referenceParagraphId', range?.reference?.paragraphId),
            ...optional('referenceOffset', range?.reference?.offset),
            ...optional('commentParagraphId', paragraphId),
            ...optional('replyToCommentId', replyToCommentId),
            ...(['1', 'true', 'on'].includes(getOoxmlAttribute(extension, OOXML_NAMESPACE.word2012, 'done')?.toLowerCase() ?? '') ? {resolved: true} : {}),
            ...optional('durableId', durableId),
            ...optional('dateUtc', getOoxmlAttribute(extra, OOXML_NAMESPACE.word2018Cid, 'dateUtc')),
            ...(extra ? {...optionalField('extensiblePartPath', extraPart)} : {}),
            ...(entities?.length ? {entities} : {}),
        };
    });
}

function parseCommentTasks(pkg: OfficePackage, relationships: ReadonlyMap<string, Relationship>, comments: (ReturnType<typeof parseComments>[number] & {taskIds?:string[]})[], context: ParseContext) {
    const part = relatedPart(relationships, '/documenttasks', pkg, 'word/tasks.xml');
    if (!part)
        return [];
    const root = rootElement(parsePart(pkg, part, context.schemaFamilies), 'Tasks');
    const commentByDurableId = new Map(comments.flatMap((comment) => (comment.durableId ? [[comment.durableId, comment]] : [])));
    const tasks = childOoxmlElements(root).flatMap((task) => {
        if (task.name.localName !== 'Task')
            return [];
        const id = getOoxmlAttribute(task, undefined, 'id');
        if (!id)
            return [];
        const history = childOoxmlElements(task).find(({ name }) => name.localName === 'History');
        const events = history
            ? childOoxmlElements(history).flatMap(parseCommentTaskEvent)
            : [];
        const undoneIds = resolveUndoneTaskEventIds(events);
        const projectedEvents = events.map((event) => undoneIds.has(event.id)
            ? { ...event, undone: true }
            : event);
        let commentDurableId = taskCommentDurableId(childOoxmlElements(task).find(({ name }) => name.localName === 'Anchor'));
        let title: string | undefined;
        let assignees: NonNullable<ReturnType<typeof parseTaskUser>>[] = [];
        let startDate: string | undefined;
        let dueDate: string | undefined;
        let percentComplete = 0;
        let priority = 5;
        let deleted = false;
        let createdBy: { userId: string; userName: string; userProvider: string } | undefined;
        let lastChangedBy: { userId: string; userName: string; userProvider: string } | undefined;
        let lastChangedAt: string | undefined;
        for (const event of projectedEvents) {
            if ('undone' in event && event.undone || event.type === 'undo')
                continue;
            if (event.commentDurableId)
                commentDurableId = event.commentDurableId;
            if (event.type === 'create') {
                title = undefined;
                assignees = [];
                startDate = undefined;
                dueDate = undefined;
                percentComplete = 0;
                priority = 5;
                deleted = false;
                createdBy = event.actor;
            }
            else if (event.type === 'set-title') {
                title = event.title;
            }
            else if (event.type === 'assign' && event.user) {
                const key = taskUserKey(event.user);
                if (!assignees.some((user) => taskUserKey(user) === key))
                    assignees.push(event.user);
            }
            else if (event.type === 'unassign' && event.user) {
                const key = taskUserKey(event.user);
                assignees = assignees.filter((user) => taskUserKey(user) !== key);
            }
            else if (event.type === 'unassign-all') {
                assignees = [];
            }
            else if (event.type === 'schedule') {
                startDate = event.startDate;
                dueDate = event.dueDate;
            }
            else if (event.type === 'progress' && event.percentComplete !== undefined) {
                percentComplete = event.percentComplete;
            }
            else if (event.type === 'priority' && event.priority !== undefined) {
                priority = event.priority;
            }
            else if (event.type === 'delete') {
                deleted = true;
            }
            else if (event.type === 'undelete') {
                deleted = false;
            }
            lastChangedBy = event.actor;
            lastChangedAt = event.time;
        }
        const comment = commentDurableId ? commentByDurableId.get(commentDurableId) : undefined;
        if (comment)
            comment.taskIds = [...(comment.taskIds ?? []), id];
        return [{
                id,
                ...optional('commentId', comment?.id),
                ...optional('commentDurableId', commentDurableId),
                ...optional('title', title),
                assignees,
                ...optional('startDate', startDate),
                ...optional('dueDate', dueDate),
                percentComplete,
                priority,
                deleted,
                ...optional('createdBy', createdBy),
                ...optional('lastChangedBy', lastChangedBy),
                ...optional('lastChangedAt', lastChangedAt),
                history: projectedEvents,
            }];
    });
    return tasks;
}

function parseCommentTaskEvent(event: OoxmlXmlElement) {
    if (event.name.localName !== 'Event')
        return [];
    const id = getOoxmlAttribute(event, undefined, 'id');
    const time = getOoxmlAttribute(event, undefined, 'time');
    const children = childOoxmlElements(event);
    const attribution = children.find(({ name }) => name.localName === 'Attribution');
    const actor = parseTaskUser(attribution);
    if (!id || !time || !actor)
        return [];
    const action = children.find(({ name }) => TASK_EVENT_TYPE_BY_ELEMENT.has(name.localName));
    if (!action)
        return [];
    const type = TASK_EVENT_TYPE_BY_ELEMENT.get(action.name.localName);
    if (!type)
        return [];
    const anchor = children.find(({ name }) => name.localName === 'Anchor');
    const user = type === 'assign' || type === 'unassign' ? parseTaskUser(action) : undefined;
    return [{
            id,
            time,
            actor,
            type,
            ...optional('commentDurableId', taskCommentDurableId(anchor)),
            ...optional('user', user),
            ...optional('title', type === 'set-title' ? getOoxmlAttribute(action, undefined, 'title') : undefined),
            ...optional('startDate', type === 'schedule' ? getOoxmlAttribute(action, undefined, 'startDate') : undefined),
            ...optional('dueDate', type === 'schedule' ? getOoxmlAttribute(action, undefined, 'dueDate') : undefined),
            ...optional('percentComplete', type === 'progress'
                ? boundedInteger(getOoxmlAttribute(action, undefined, 'percentComplete'), 0, 100)
                : undefined),
            ...optional('priority', type === 'priority'
                ? boundedInteger(getOoxmlAttribute(action, undefined, 'value'), 0, 10)
                : undefined),
            ...optional('targetEventId', type === 'undo' ? getOoxmlAttribute(action, undefined, 'id') : undefined),
        }];
}

const TASK_EVENT_TYPE_BY_ELEMENT = new Map([
    ['Create', 'create'],
    ['Assign', 'assign'],
    ['Unassign', 'unassign'],
    ['UnassignAll', 'unassign-all'],
    ['SetTitle', 'set-title'],
    ['Schedule', 'schedule'],
    ['Progress', 'progress'],
    ['Priority', 'priority'],
    ['Delete', 'delete'],
    ['Undelete', 'undelete'],
    ['Undo', 'undo'],
]);

function resolveUndoneTaskEventIds(events: ReturnType<typeof parseCommentTaskEvent>) {
    const undone = new Set<string>();
    for (let index = events.length - 1; index >= 0; index -= 1) {
        const event = events[index];
        if (!event || undone.has(event.id) || event.type !== 'undo' || !event.targetEventId)
            continue;
        undone.add(event.targetEventId);
    }
    return undone;
}

function parseTaskUser(element: OoxmlXmlElement | undefined) {
    if (!element)
        return undefined;
    const userId = getOoxmlAttribute(element, undefined, 'userId');
    const userName = getOoxmlAttribute(element, undefined, 'userName');
    const userProvider = getOoxmlAttribute(element, undefined, 'userProvider');
    return userId !== undefined && userName !== undefined && userProvider !== undefined
        ? { userId, userName, userProvider }
        : undefined;
}

function taskUserKey(user: NonNullable<ReturnType<typeof parseTaskUser>>) {
    return `${user.userProvider}\u0000${user.userId}`;
}

function taskCommentDurableId(anchor: OoxmlXmlElement | undefined) {
    const comment = anchor && childOoxmlElements(anchor).find(({ name }) => name.localName === 'Comment');
    return comment ? signedDecimalCommentIdToHex(getOoxmlAttribute(comment, undefined, 'id')) : undefined;
}

function signedDecimalCommentIdToHex(value: string | undefined) {
    if (!value || !/^-?\d+$/u.test(value))
        return undefined;
    const parsed = BigInt(value);
    if (parsed < -2147483648n || parsed > 2147483647n)
        return undefined;
    return BigInt.asUintN(32, parsed).toString(16).toUpperCase().padStart(8, '0');
}

function boundedInteger(value: string | undefined, minimum: number, maximum: number): number | undefined {
    if (value === undefined || !/^-?\d+$/u.test(value))
        return undefined;
    const parsed = Number(value);
    return (Number.isSafeInteger(parsed) && parsed >= minimum && parsed <= maximum ? parsed : undefined);
}

function parseNotes(story: StoryPart | undefined, context: ParseContext, elementName: string) {
    if (!story) return [];
    const { part, items, links: partRelationships } = story;
    return items.flatMap((note: OoxmlXmlElement) => {
        const id = wordAttribute(note, 'id') ?? '';
        const type = wordAttribute(note, 'type');
        if (type === 'separator' || type === 'continuationSeparator' || type === 'continuationNotice') {
            return [];
        }
        // A document can assign zero to a normal note and positive IDs to the
        // separators. The type above identifies the special stories.
        if (!/^(?:0|[1-9]\d*)$/u.test(id))
            return [];
        const blocks = parseWordBlocks(note.children, partRelationships, context, undefined, part);
        const paragraphId = context.noteReferences.get(`${elementName}:${id}`);
        return [{ id, text: noteBodyText(note), blocks, ...optional('paragraphId', paragraphId) }];
    });
}

function parseNoteSpecialStories(story: StoryPart | undefined, context: ParseContext, noteType: 'footnote'|'endnote') {
    if (!story) return [];
    const { part, items, links: partRelationships } = story;
    return items.flatMap((note: OoxmlXmlElement) => {
        const type = wordAttribute(note, 'type');
        const kind = type === 'separator'
            ? 'separator'
            : type === 'continuationSeparator'
                ? 'continuation-separator'
                : type === 'continuationNotice'
                    ? 'continuation-notice'
                    : undefined;
        if (!kind)
            return [];
        const blocks = parseWordBlocks(note.children, partRelationships, context, undefined, part);
        return [{
                noteType,
                kind,
                id: wordAttribute(note, 'id') ?? '',
                text: noteBodyText(note),
                blocks,
            }];
    });
}

function registerNoteReferences(paragraph: OoxmlXmlElement, paragraphId: string, context: ParseContext) {
    for (const noteType of ['footnote', 'endnote']) {
        for (const reference of descendantsByLocalName(paragraph, `${noteType}Reference`)) {
            if (!wordNamespaces.has(reference.name.namespaceUri))
                continue;
            const id = wordAttribute(reference, 'id');
            if (id)
                context.noteReferences.set(`${noteType}:${id}`, paragraphId);
        }
    }
}

function noteBodyText(note: OoxmlXmlElement) {
    const cloneWithoutMarkers = (node: OoxmlXmlNode): string => {
        if (node.kind !== 'element')
            return '';
        if (isWord(node,'r') && node.children.length>=3) {
            const parts=childOoxmlElements(node).filter(child=>!isWord(child,'rPr'));
            if (parts.length===3 && (isWord(itemAt(parts, 1),'footnoteRef') || isWord(itemAt(parts, 1),'endnoteRef')) &&
                isWord(itemAt(parts, 0),'t') && elementText(parts[0])==='[' && isWord(itemAt(parts, 2),'t') && elementText(parts[2])===']') return '';
        }
        if (isWord(node, 'footnoteRef') || isWord(node, 'endnoteRef')
            || isWord(node, 'separator') || isWord(node, 'continuationSeparator'))
            return '';
        if (isWord(node, 't') || isWord(node, 'delText'))
            return elementText(node);
        return node.children.map(cloneWithoutMarkers).join('');
    };
    return note.children.map(cloneWithoutMarkers).join('').replace(/^\t/u, '');
}

function registerContentControl(element: OoxmlXmlParent, context: ParseContext, sourcePartPath: string, location: ParseLocation, level = 'block') {
    const control = readContentControl(element, context, sourcePartPath, location, level, context.contentControls.length);
    context.contentControls.push(control);
    return control;
}

export function readContentControl(element: OoxmlXmlParent,
    context: Pick<ParseContext,'contentControlIds'|'customXmlStores'|'bindingPaths'>, sourcePartPath: string,
    location: ParseLocation, level: string, order: number) {
    const { mathRoots: _mathRoots, ...address } = location;
    const properties = directWordChild(element, 'sdtPr');
    const content = directWordChild(element, 'sdtContent');
    const binding = wordControlBinding(properties);
    const lock = wordAttribute(directWordChild(properties, 'lock'), 'val');
    const textProperties = directWordChild(properties, 'text');
    const list = directWordChild(properties, 'dropDownList') ?? directWordChild(properties, 'comboBox');
    const date = directWordChild(properties, 'date');
    const buildingBlock = directWordChild(properties, 'docPartObj') ?? directWordChild(properties, 'docPartList');
    const checkbox = officeChild(properties, OOXML_NAMESPACE.word2010, 'checkbox');
    const checked = officeChild(checkbox, OOXML_NAMESPACE.word2010, 'checked');
    const id = wordAttribute(directWordChild(properties, 'id'), 'val');
    const baseContentControlId: string = `word:content-control:${sourcePartPath}:${id ?? `generated-${order}`}`;
    const occurrence = (context.contentControlIds.get(baseContentControlId) ?? 0) + 1;
    context.contentControlIds.set(baseContentControlId, occurrence);
    const contentControlId: string = occurrence === 1 ? baseContentControlId : `${baseContentControlId}:${occurrence}`;
    const rawBinding = binding ? {
        ...optional('storeItemId', wordAttribute(binding, 'storeItemID')),
        ...optional('storeItemChecksum', getOoxmlAttribute(binding,bindingChecksumNamespace,'storeItemChecksum')),
        ...optional('xpath', wordAttribute(binding, 'xpath')),
        ...optional('prefixMappings', wordAttribute(binding, 'prefixMappings')),
    } : undefined;
    const { resolved: resolvedBinding, diagnostic } = rawBinding
        ? inspectWordCustomXmlBinding(context.customXmlStores, rawBinding)
        : {};
    const matchedSelections = resolvedBinding?.selections ?? [];
    const selectedBinding = location.repeatingSectionItemIndex !== undefined
        ? matchedSelections[location.repeatingSectionItemIndex]
        : matchedSelections.length === 1 ? matchedSelections[0] : undefined;
    const bindingValue = selectedBinding ? wordCustomXmlSelectionValue(selectedBinding) : undefined;
    const type = contentControlType(properties);
    const checkboxValue = bindingValue?.trim().toLowerCase();
    const isChecked = checkbox
        ? checkboxValue !== undefined
            ? ['1', 'true', 'on', 'yes'].includes(checkboxValue)
            : checked ? onOffAnyAttribute(checked, 'val') : false
        : undefined;
    const multiline = Boolean(textProperties && onOffAttribute(textProperties, 'multiLine'));
    const control = {
        contentControlId,
        sourcePartPath,
        ...optional('id', id),
        ...optional('title', wordAttribute(directWordChild(properties, 'alias'), 'val')),
        ...optional('tag', wordAttribute(directWordChild(properties, 'tag'), 'val')),
        type,
        // Multiline plain text uses the same authored breaks as rich text.
        // Flattening it to w:t shifts every subsequent AST offset.
        text: content ? type === 'rich-text' || multiline ? controlStoryText(content) : visibleText(content) : '',
        ...address, level,
        ...optional('lock', lock === 'sdtLocked'
            ? 'control'
            : lock === 'contentLocked'
                ? 'content'
                : lock === 'sdtContentLocked'
                    ? 'both'
                    : undefined),
        ...(multiline ? { multiline: true } : {}),
        ...(wordToggleEnabled(directWordChild(properties, 'showingPlcHdr')) ? { showingPlaceholder: true } : {}),
        ...(date ? { date: {
            ...optional('fullDate', wordAttribute(date, 'fullDate')),
            ...optional('format', wordAttribute(directWordChild(date, 'dateFormat'), 'val')),
            ...optional('language', wordAttribute(directWordChild(date, 'lid'), 'val')),
            ...optional('mappingType', wordAttribute(directWordChild(date, 'storeMappedDataAs'), 'val')),
            ...optional('calendar', wordAttribute(directWordChild(date, 'calendar'), 'val')),
        } } : {}),
        ...(buildingBlock ? { buildingBlock: {
            ...optional('gallery', wordAttribute(directWordChild(buildingBlock, 'docPartGallery'), 'val')),
            ...optional('category', wordAttribute(directWordChild(buildingBlock, 'docPartCategory'), 'val')),
            unique: Boolean(directWordChild(buildingBlock, 'docPartUnique') && wordToggleEnabled(directWordChild(buildingBlock, 'docPartUnique'))),
        } } : {}),
        ...(['rich-text', 'picture', 'group'].includes(type ?? '') && content ? { valueAst: wordInfrastructureAst(content) } : {}),
        ...optional('placeholderDocumentPart', wordAttribute(directWordChild(directWordChild(properties, 'placeholder'), 'docPart'), 'val')),
        ...(rawBinding ? {
            dataBinding: {
                ...rawBinding,
                connected: Boolean(resolvedBinding),
                ...optional('diagnostic', diagnostic),
                ...optional('customXmlPartPath', resolvedBinding?.store.partPath),
                ...optional('targetPath', selectedBinding && context.bindingPaths?.get(selectedBinding.kind==='attribute' ? selectedBinding.attribute : selectedBinding.element)),
                matchedNodeCount: matchedSelections.length,
                ...optional('value', bindingValue),
            },
        } : {}),
        ...(list ? {
            listItems: directWordChildren(list, 'listItem').map((item) => ({
                ...optional('displayText', wordAttribute(item, 'displayText')),
                ...optional('value', wordAttribute(item, 'value')),
            })),
        } : {}),
        ...(list ? optional('selectedValue', bindingValue ?? wordAttribute(list, 'lastValue')) : {}),
        ...wordControlFeatures(properties, checkbox),
        ...(isChecked !== undefined ? { checked: isChecked } : {}),
        ...(type === 'repeating-section' ? {
            repeatingSection: {
                ...wordRepeatedSection(properties),
                itemCount: content
                    ? directWordChildren(content, 'sdt').filter((item: OoxmlXmlParent) => contentControlType(directWordChild(item, 'sdtPr')) === 'repeating-section-item').length
                    : 0,
            },
        } : {}),
    };
    return control;
}

function controlStoryText(content: OoxmlXmlElement) {
    const result=richWordControlText(content);
    // Only the closing paragraph contributes a synthetic newline. An inline
    // control ending in an authored break must expose that break to readers.
    const last=childOoxmlElements(content).at(-1);
    return last && isWord(last,'p') ? result.replace(/\n$/u,'') : result;
}

function richWordControlText(element: OoxmlXmlElement): string {
    if (isWord(element, 't')) return elementText(element);
    if (isWord(element, 'tab')) return '\t';
    if (isWord(element, 'br') || isWord(element, 'cr')) return '\n';
    if (isWord(element, 'del') || isWord(element, 'moveFrom')) return '';
    return childOoxmlElements(element).map(richWordControlText).join('') + (isWord(element, 'p') ? '\n' : '');
}

function contentControlType(properties: OoxmlXmlElement | undefined) {
    const types = [
        ['text', 'plain-text'],
        ['richText', 'rich-text'],
        ['checkbox', 'checkbox'],
        ['date', 'date'],
        ['dropDownList', 'dropdown'],
        ['comboBox', 'combo-box'],
        ['picture', 'picture'],
        ['docPartObj', 'building-block'],
        ['docPartList', 'building-block-list'],
        ['group', 'group'],
        ['citation', 'citation'],
        ['equation', 'equation'],
        ['repeatingSection', 'repeating-section'],
        ['repeatingSectionItem', 'repeating-section-item'],
    ] as const;
    for (const [elementName, type] of types) {
        const ns = elementName === 'checkbox' ? OOXML_NAMESPACE.word2010
            : elementName.startsWith('repeating') ? OOXML_NAMESPACE.word2012 : properties?.name.namespaceUri;
        if (ns && officeChild(properties, ns, elementName))
            return type;
    }
    return 'rich-text';
}

function directChildByLocalName(parent: OoxmlXmlElement, localName: string): OoxmlXmlElement | undefined {
    return parent?.children.find((node): node is OoxmlXmlElement => node.kind === 'element' && node.name.localName === localName);
}

function onOffAnyAttribute(element: OoxmlXmlElement, localName: string) {
    const value = getOoxmlAttribute(element, element.name.namespaceUri, localName)?.toLowerCase();
    return value === undefined || !['0', 'false', 'off'].includes(value);
}

function registerBookmarks(paragraph: OoxmlXmlElement, paragraphId: string, context: ParseContext) {
    const offsets = bookmarkOffsetsInParagraph(paragraph);
    if (offsets.size) (context.paragraphBookmarks ??= new WeakMap<OoxmlXmlElement, Map<OoxmlXmlElement, number>>()).set(paragraph,offsets);
}

function bookmarkOffsetsInParagraph(paragraph: OoxmlXmlElement, markerNames = ['bookmarkStart', 'bookmarkEnd']) {
    const offsets = new Map<OoxmlXmlElement,number>();
    let offset = 0;
    const visitNode = (node: OoxmlXmlNode) => {
        if (node.kind !== 'element')
            return;
        // Paragraph tab stops do not consume a character in the bookmark range.
        if (node !== paragraph && (isWord(node, 'p') || isWord(node, 'pPr') || isWord(node, 'rPr')))
            return;
        if (wordNamespaces.has(node.name.namespaceUri)
            && markerNames.includes(node.name.localName)) {
            offsets.set(node, offset);
            return;
        }
        if (wordNamespaces.has(node.name.namespaceUri)) {
            if (node.name.localName === 'instrText' || node.name.localName === 'delInstrText'
                || node.name.localName === 'fldChar' || node.name.localName === 'commentReference')
                return;
            if (node.name.localName === 'ruby') {
                const base = directChildByLocalName(node, 'rubyBase');
                if (base)
                    visitNode(base);
                return;
            }
            if (node.name.localName === 't' || node.name.localName === 'delText') {
                offset += elementText(node).length;
                return;
            }
            if (['tab', 'ptab', 'br', 'cr', 'noBreakHyphen', 'softHyphen',
                'dayShort', 'dayLong', 'monthShort', 'monthLong', 'yearShort', 'yearLong', 'pgNum']
                .includes(node.name.localName)) {
                offset += 1;
                return;
            }
            if (node.name.localName === 'sym') {
                offset += symbolText(node).length;
                return;
            }
        }
        if ((node.name.namespaceUri === OOXML_NAMESPACE.math
            || node.name.namespaceUri === OOXML_NAMESPACE.strictMath)
            && node.name.localName === 't') {
            offset += elementText(node).length;
            return;
        }
        for (const child of node.children)
            visitNode(child);
    };
    visitNode(paragraph);
    return offsets;
}

function registerCommentRanges(paragraph: OoxmlXmlElement, paragraphId: string, context: ParseContext) {
    const markers = { commentRangeStart: 'start', commentRangeEnd: 'end', commentReference: 'reference' } as const;
    for (const [marker, offset] of bookmarkOffsetsInParagraph(paragraph, Object.keys(markers))) {
        const id = wordAttribute(marker, 'id');
        const part = context.storyOwner ?? context.documentPart;
        if (!id) {
            context.partDiagnostics?.push({code:'missing-comment-id', part, paragraphId, marker:marker.name.localName});
            continue;
        }
        const range = context.commentRanges.get(id) ?? {};
        if (!hasKey(markers, marker.name.localName)) continue;
        const key = markers[marker.name.localName];
        if (range[key]) context.partDiagnostics?.push({code:'duplicate-comment-marker', part, paragraphId, marker:marker.name.localName, id});
        if (key === 'end' && !range.start) range.endBeforeStart = true;
        if (key === 'start' && range.endBeforeStart) context.partDiagnostics?.push({code:'reversed-comment-range', part, paragraphId, id});
        range[key] ??= { paragraphId, offset };
        context.commentRanges.set(id, range);
    }
}

function registerFields(paragraph: OoxmlXmlElement, paragraphId: string, context: ParseContext, sourcePartPath: string) {
    const scanned = context.fieldScans.get(paragraph) ?? scanWordParagraphFields(paragraph);
    context.fieldScans.delete(paragraph);
    for (const node of scanned.hiddenText) context.hiddenFieldText.add(node);
    for (const issue of scanned.issues) context.fieldDiagnostics.push({ sourcePartPath, paragraphId, ...issue });
    const idOf = (source: ScannedField) => {
        const known = context.fieldSourceIds.get(source);
        if (known !== undefined) return known;
        const id = 'word:field:' + context.fieldIndex++;
        context.fieldSourceIds.set(source, id);
        return id;
    };
    const instructions = new Map<string,string>();
    // A child instruction in a later paragraph has not received its visible
    // run binding yet. Preserve the nested code from the scanned source.
    const nestedCode = (source: Extract<ScannedField,{kind:'complex'}>,depth=0):string => instructions.get(idOf(source)) ??
        (depth>=32 ? '' : source.instructionParts.map((part)=>part.kind==='complex'
            ? '{ '+nestedCode(part,depth+1)+' }' : wordFieldText(part)).join('').trim());
    for (const [ordinal, source] of scanned.fields.entries()) {
        const anchor = source.kind === 'simple' ? source.field : source.begin;
        const id = idOf(source);
        const segments = source.kind === 'complex'
            ? source.instructionParts.map((part) => part.kind === 'complex' ? { fieldId: idOf(part) } : wordFieldText(part))
            : undefined;
        const rawInstruction = source.kind === 'simple' ? wordFieldValue(anchor, 'instr') ?? ''
            : (segments ?? []).filter((part) => typeof part === 'string').join('');
        const instruction = rawInstruction.trim();
        const containsFields = segments?.some((part) => typeof part !== 'string') === true;
        const code = containsFields && source.kind==='complex'
            ? nestedCode(source)
            : instruction;
        instructions.set(id, code);
        const result = source.kind === 'simple' ? wordCachedFieldText(anchor)
            : (source.resultParts ?? source.resultTexts).map((part)=>typeof part==='string' ? part : wordCachedFieldText(part)).join('');
        const bibliographyTags = wordBibliographicSourceTags(instruction);
        const referenceEntry = readWordReferenceEntry(instruction);
        const directive = readWordFieldDirective(rawInstruction, containsFields);
        const interactive = readWordInteractiveField(instruction);
        const linked = readWordLinkedField(instruction);
        const legacyData = (source.kind === 'simple' ? [anchor] : source.boundaries).flatMap((element) => {
            const data = directWordChild(element, 'fldData');
            return data ? [{ ...optional('boundary',source.kind === 'simple' ? 'simple' : wordFieldValue(element, 'fldCharType')),
                value: elementText(data), ast: wordInfrastructureAst(data) }] : [];
        });
        const field: WordField = { id, representation: source.kind, type: classifyFieldInstruction(instruction),
            instruction, result, paragraphId, ordinal, sourcePartPath, ...optionalField('sourceOrder', scanned.completion.get(anchor)),
            ...optionalField('sourceStartOrder', scanned.starts.get(anchor)),
            ...(source.preserveReason ? {preserveReason:source.preserveReason} : {}),
            ...(rawInstruction!==instruction ? {rawInstruction} : {}),
            ...(legacyData.length ? { legacyData } : {}),
            ...(code !== instruction ? { code } : {}),
            ...(bibliographyTags ? { bibliographyTags } : {}),
            ...(referenceEntry ? { referenceEntry } : {}),
            ...(directive ? { directive } : {}),
            ...(interactive ? { interactive } : {}),
            ...optional('mergeField', containsFields ? undefined : wordMergeField(instruction)),
            ...(linked ? { linked, cache:readFieldStamp(anchor) } : {}),
            ...hyperlinkFieldMetadata(instruction),
            ...(onOffAttribute(anchor, 'fldLock') ? { locked: true } : {}),
            ...(onOffAttribute(anchor, 'dirty') ? { dirty: true } : {}),
        };
        if (source.kind === 'complex' && segments) {
            if (source.endParagraph!==paragraph) context.fieldSpans.push({field,start:paragraph,end:source.endParagraph,paragraphs:source.boundaryParagraphs});
            const legacyForm = parseLegacyFieldForm(directWordChild(anchor, 'ffData'), instruction);
            Object.assign(field, { boundaries: source.boundaries.map((element) => ({
                kind: wordFieldValue(element, 'fldCharType'), ordinal: scanned.ordinals.get(element),
                ...optional('sourceSpan', context.sourceNodes.get(element)?.span),
            })), nestedFieldIds: (segments ?? []).filter((part) => typeof part !== 'string').map(({ fieldId }) => fieldId),
                ...(segments.length>1 || containsFields ? { instructionSegments: segments } : {}),
                ...(source.hiddenByParent ? { hiddenByParent: true } : {}),
                ...optional('legacyForm', legacyForm),
            });
            for (const [index, node] of source.resultTexts.entries()) {
                context.fieldResultNodes.set(node, { field, continuation: index > 0 });
            }
            if (!source.resultTexts.length && !result && !source.hiddenByParent) {
                context.emptyFieldBoundaries.set(source.separate ?? source.end, field);
            }
        } else {
            context.simpleFieldNodes.set(anchor, field);
        }
        context.fields.push(field);
    }
}

function parseLegacyFieldForm(data: OoxmlXmlElement | undefined, instruction: string) {
    if (!data) return undefined;
    const value = (element: OoxmlXmlElement | undefined) => wordAttribute(element, 'val');
    const name = value(directWordChild(data, 'name'));
    const enabled = directWordChild(data, 'enabled');
    const onExit = directWordChild(data, 'calcOnExit');
    const common = { ...optional('name', name), ...optional('enabled', enabled && wordToggleEnabled(enabled)),
        ...optional('calcOnExit', onExit && wordToggleEnabled(onExit)),
        ...optional('entryMacro',value(directWordChild(data,'entryMacro'))),
        ...optional('exitMacro',value(directWordChild(data,'exitMacro'))) };
    const textInput = directWordChild(data, 'textInput');
    const checkBox = directWordChild(data, 'checkBox');
    const dropdown = directWordChild(data, 'ddList');
    // The properties alone do not turn a different field into a form.
    const opcode = itemAt(instruction.trim().split(/\s+/u,1), 0).toUpperCase();
    if (Number(!!textInput) + Number(!!checkBox) + Number(!!dropdown) !== 1 ||
        opcode !== (textInput ? 'FORMTEXT' : checkBox ? 'FORMCHECKBOX' : 'FORMDROPDOWN')) return;
    if (textInput) return { type: 'text' as const, ...common,
        ...optional('inputType', value(directWordChild(textInput, 'type'))),
        ...optional('maxLength', numberAttribute(directWordChild(textInput, 'maxLength'), 'val')),
        ...optional('format', value(directWordChild(textInput, 'format'))),
        ...optional('defaultValue', value(directWordChild(textInput, 'default'))) };
    if (checkBox) {
        const defaultValue = directWordChild(checkBox, 'default');
        const checked = directWordChild(checkBox, 'checked');
        return { type: 'checkbox' as const, ...common, ...optional('defaultValue', defaultValue && wordToggleEnabled(defaultValue)),
            ...optional('checked', checked && wordToggleEnabled(checked)) };
    }
    if (dropdown) return { type: 'dropdown' as const, ...common,
        ...optional('defaultIndex', numberAttribute(directWordChild(dropdown, 'default'), 'val')),
        ...optional('selectedIndex', numberAttribute(directWordChild(dropdown, 'result'), 'val')),
        options: directWordChildren(dropdown, 'listEntry').map(value) };
    return undefined;
}

function walkComplexFieldNodes(nodes: OoxmlXmlNode[], visitor: (element: OoxmlXmlElement) => 'skip' | void) {
    for (const node of nodes) {
        if (node.kind !== 'element')
            continue;
        if (visitor(node) !== 'skip')
            walkComplexFieldNodes(node.children, visitor);
    }
}

function classifyFieldInstruction(instruction: string) {
    const command = instruction.trim().split(/\s+/u)[0]?.toUpperCase();
    if (command === 'PAGE' || command === 'NUMPAGES' || command === 'SECTIONPAGES')
        return 'page';
    if (command === 'PAGEREF')
        return 'page-reference';
    if (command === 'REF' || command === 'NOTEREF')
        return 'reference';
    if (command === 'TOC')
        return 'table-of-contents';
    if (command === 'DATE' || command === 'TIME' || command === 'CREATEDATE' || command === 'SAVEDATE' || command === 'PRINTDATE')
        return 'date';
    if (command === '=' || instruction.trimStart().startsWith('='))
        return 'formula';
    return 'other';
}

function onOffAttribute(element: OoxmlXmlElement, localName: string) {
    const value = wordAttribute(element, localName);
    return wordBoolean(value, element?.name.namespaceUri) === true;
}

function parseParagraphProperties(node: OoxmlXmlElement | undefined) {
    if (!node)
        return {};
    const styleId = wordAttribute(directWordChild(node, 'pStyle'), 'val');
    const numbering = directWordChild(node, 'numPr');
    const alignmentValue = wordAttribute(directWordChild(node, 'jc'), 'val');
    const alignment = alignmentValue === 'both'
        ? 'justify'
        : ['left', 'center', 'right', 'start', 'end', 'distribute'].includes(alignmentValue ?? '')
            ? alignmentValue
            : undefined;
    const spacing = directWordChild(node, 'spacing');
    const indentation = directWordChild(node, 'ind');
    const tabStops = parseTabStops(directWordChild(node, 'tabs'));
    const borders = parseParagraphBorders(directWordChild(node, 'pBdr'));
    const shadeElement = directWordChild(node, 'shd');
    const shading = parseShading(shadeElement);
    const line = wordAttribute(spacing, 'line');
    const lineRuleValue = wordAttribute(spacing, 'lineRule');
    const lineRule = lineRuleValue === 'auto' || lineRuleValue === 'exact' || lineRuleValue === 'atLeast'
        ? lineRuleValue
        : undefined;
    const pointsSpacing = lineRule === 'exact' || lineRule === 'atLeast';
    const relative=<K extends string>(element: OoxmlXmlElement | undefined,key: string,name: K)=>{
        const value=wordDecimal(wordAttribute(element,key));
        return optional(name,value===undefined?undefined:value/100);
    };
    const lineUnits = pointsSpacing ? undefined : wordDecimal(line);
    const lineSpacing = pointsSpacing ? points(line) : lineUnits === undefined ? undefined : lineUnits / 240;
    const textDirectionValue = wordAttribute(directWordChild(node, 'textDirection') ?? directWordChild(node, 'textFlow'), 'val');
    // §17.3.1.45 defines w:wordWrap=off as permission to split a Latin word.
    const keepWords = onOffValue(directWordChild(node, 'wordWrap'));
    const frame = directWordChild(node, 'framePr');
    const drop = wordAttribute(frame, 'dropCap');
    const dropCap = ['drop','margin'].includes(drop ?? '') ? {
        variant: drop, lines: numberAttribute(frame,'lines') || 1, spacing: twipPoints(wordAttribute(frame,'hSpace')) || 0,
    } : undefined;
    const collapsed = officeChild(node, OOXML_NAMESPACE.word2012, 'collapsed');
    const collapsedValue = wordAttribute(collapsed, 'val') ?? getOoxmlAttribute(collapsed, OOXML_NAMESPACE.word2012, 'val');
    const textDirections = new Set([
        'lr', 'lrTb', 'lrTbV', 'lrV', 'rl', 'rlV', 'tb', 'tbLrV', 'tbRl', 'tbRlV', 'tbV', 'btLr',
    ]);
    const textDirection = textDirectionValue && textDirections.has(textDirectionValue)
        ? textDirectionValue
        : undefined;
    return {
        ...optional('styleId', styleId),
        ...optional('numberingId', wordAttribute(directWordChild(numbering, 'numId'), 'val')),
        ...optional('numberingLevel', numberAttribute(directWordChild(numbering, 'ilvl'), 'val')),
        ...(alignment ? { alignment } : {}),
        ...(borders ? { borders } : {}),
        ...optional('shading', shading),
        ...optional('lineSpacing', lineSpacing),
        ...(lineRule ? { lineRule } : {}),
        ...optionalOnOffAttribute(spacing, 'beforeAutospacing', 'spaceBeforeAuto'),
        ...optionalOnOffAttribute(spacing, 'afterAutospacing', 'spaceAfterAuto'),
        ...onOffProperty(directWordChild(node, 'contextualSpacing'), 'contextualSpacing'),
        ...relative(spacing,'beforeLines','spaceBeforeLines'),
        ...relative(spacing,'afterLines','spaceAfterLines'),
        ...relative(indentation,'leftChars','leftChars'),
        ...relative(indentation,'rightChars','rightChars'),
        ...relative(indentation,'startChars','startChars'),
        ...relative(indentation,'endChars','endChars'),
        ...relative(indentation,'firstLineChars','firstLineChars'),
        ...relative(indentation,'hangingChars','hangingChars'),
        ...pointProperty(spacing, 'before', 'spaceBefore'),
        ...pointProperty(spacing, 'after', 'spaceAfter'),
        ...pointProperty(indentation, 'left', 'leftIndent'),
        ...pointProperty(indentation, 'right', 'rightIndent'),
        ...pointProperty(indentation, 'start', 'startIndent'),
        ...pointProperty(indentation, 'end', 'endIndent'),
        ...pointProperty(indentation, 'firstLine', 'firstLineIndent'),
        ...pointProperty(indentation, 'hanging', 'hangingIndent'),
        ...onOffProperty(directWordChild(node, 'keepNext'), 'keepWithNext'),
        ...onOffProperty(directWordChild(node, 'keepLines'), 'keepLines'),
        ...onOffProperty(directWordChild(node, 'widowControl'), 'widowControl'),
        ...onOffProperty(directWordChild(node, 'suppressLineNumbers'), 'suppressLineNumbers'),
        ...onOffProperty(directWordChild(node, 'pageBreakBefore'), 'pageBreakBefore'),
        ...onOffProperty(directWordChild(node, 'suppressAutoHyphens'), 'suppressAutoHyphens'),
        ...onOffProperty(directWordChild(node, 'bidi'), 'bidi'),
        ...(textDirection ? { textDirection } : {}),
        ...(dropCap ? { dropCap } : {}),
        ...(collapsed ? { collapsed: collapsedValue === undefined || !['0', 'false', 'off'].includes(collapsedValue.toLowerCase()) } : {}),
        ...optional('textAlignment', wordAttribute(directWordChild(node, 'textAlignment'), 'val')),
        ...onOffProperty(directWordChild(node, 'kinsoku'), 'kinsoku'),
        ...optional('wordWrap', keepWords === undefined ? undefined : !keepWords),
        ...onOffProperty(directWordChild(node, 'overflowPunct'), 'overflowPunctuation'),
        ...onOffProperty(directWordChild(node, 'topLinePunct'), 'topLinePunctuation'),
        ...onOffProperty(directWordChild(node, 'autoSpaceDE'), 'autoSpaceEastAsianLatin'),
        ...onOffProperty(directWordChild(node, 'autoSpaceDN'), 'autoSpaceEastAsianNumber'),
        ...onOffProperty(directWordChild(node, 'snapToGrid'), 'snapToGrid'),
        ...onOffProperty(directWordChild(node, 'adjustRightInd'), 'adjustRightIndent'),
        ...onOffProperty(directWordChild(node, 'mirrorIndents'), 'mirrorIndents'),
        ...(tabStops.length > 0 ? { tabStops } : {}),
    };
}

function parseParagraphBorders(element: OoxmlXmlElement | undefined) {
    if (!element) return undefined;
    const output: Record<string, import('../wordTypes.js').WordTableBorderEdit> = {};
    for (const side of ['top', 'left', 'bottom', 'right', 'between', 'bar']) {
        const child = directWordChild(element, side);
        const style = wordAttribute(child, 'val');
        if (!style) continue;
        const size = numberAttribute(child, 'sz');
        const space = numberAttribute(child, 'space');
        output[side] = {
            style,
            ...optional('color', ooxmlColor(wordAttribute(child, 'color'))),
            ...(size === undefined ? {} : { size: size / 8 }),
            ...optional('space', space),
            ...wordSurfaceTheme(child, ['themeColor', 'themeTint', 'themeShade', 'shadow', 'frame']),
        };
    }
    return Object.keys(output).length ? output : undefined;
}

function wordSurfaceTheme(element: OoxmlXmlElement | undefined, names: string[]) {
    return Object.fromEntries(names.map((name: string) => [name, wordAttribute(element, name)] as const).filter(([, value]) => value !== undefined));
}

function parseTabStops(tabs: OoxmlXmlElement | undefined) {
    if (!tabs)
        return [];
    const alignments = new Set(['left', 'center', 'right', 'decimal', 'bar', 'clear', 'start', 'end', 'num']);
    const leaders = new Set(['none', 'dot', 'hyphen', 'underscore', 'heavy', 'middleDot']);
    return directWordChildren(tabs, 'tab').flatMap((tab) => {
        const position = points(wordAttribute(tab, 'pos'));
        const alignment = wordAttribute(tab, 'val');
        const leader = wordAttribute(tab, 'leader');
        if (position === undefined || !alignment || !alignments.has(alignment))
            return [];
        return [{
                position,
                alignment: alignment,
                ...(leader && leaders.has(leader)
                    ? { leader: leader }
                    : {}),
            }];
    });
}

function mergeParagraphFormats(...formats: (ParagraphProperties | undefined)[]) {
    let merged: ParagraphProperties = {};
    for (const format of formats) {
        if (!format)
            continue;
        const previousStops = merged.tabStops;
        const previousBorders = merged.borders;
        merged = { ...merged, ...format };
        for (const property of ['spaceBefore','spaceAfter'] as const) {
            if (format[property]!==undefined&&format[`${property}Lines`]===undefined) delete merged[`${property}Lines`];
        }
        if (format.hangingIndent!==undefined||format.hangingChars!==undefined) {
            delete merged.firstLineIndent;delete merged.firstLineChars;
            if (format.hangingChars===undefined) delete merged.hangingChars;
        } else if (format.firstLineIndent!==undefined||format.firstLineChars!==undefined) {
            delete merged.hangingIndent;delete merged.hangingChars;
            if (format.firstLineChars===undefined) delete merged.firstLineChars;
        }
        for(const side of ['left','right','start','end'] as const){
            if(format[`${side}Indent`]!==undefined && format[`${side}Chars`]===undefined)delete merged[`${side}Chars`];
        }
        if (format.tabStops)
            merged.tabStops = mergeTabStops(previousStops, format.tabStops);
        if (format.borders) merged.borders = { ...previousBorders, ...format.borders };
    }
    return merged;
}

function mergeTabStops(inherited: ReturnType<typeof parseTabStops> | undefined, own: ReturnType<typeof parseTabStops>) {
    const byPosition = new Map((inherited ?? []).filter(({ alignment }) => alignment !== 'clear').map((stop) => [stop.position, stop]));
    for (const stop of own) {
        if (stop.alignment === 'clear')
            byPosition.delete(stop.position);
        else
            byPosition.set(stop.position, stop);
    }
    return [...byPosition.values()].sort((left, right) => left.position - right.position);
}
export { parseLegacyFieldForm, parseTableWidth, tableMeasurePoints, parseTableBorders, parseShading, parseCellMargins, twipPoints, ooxmlColor, onOffElement, parseWordBody, mergeInheritedStoryReferences, parseStoryReferences, editableWordStoryPrefix, editableWordStoryText, parseComments, parseCommentTasks, parseCommentTaskEvent, TASK_EVENT_TYPE_BY_ELEMENT, resolveUndoneTaskEventIds, parseTaskUser, taskUserKey, taskCommentDurableId, normalizeCommentDurableId, signedDecimalCommentIdToHex, boundedInteger, parseNotes, parseNoteSpecialStories, registerNoteReferences, noteBodyText, registerContentControl, contentControlType, directChildByLocalName, onOffAnyAttribute, registerBookmarks, bookmarkOffsetsInParagraph, registerCommentRanges, registerFields, walkComplexFieldNodes, classifyFieldInstruction, onOffAttribute, parseParagraphProperties, parseTabStops, mergeParagraphFormats, mergeTabStops };
