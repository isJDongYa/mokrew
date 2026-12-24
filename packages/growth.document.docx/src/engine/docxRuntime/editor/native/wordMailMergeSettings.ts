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
import type { MergeMappings } from '../../ast/mailMerge.js';
import type { WordAstContext, WordCommand, WordSettingsPart } from '../../wordTypes.js';
import type { OoxmlDraftEntries, OoxmlXmlElement } from '@mokrew/document/opc/ooxml/index';
import { posix } from 'node:path';
import { childOoxmlElements, getOoxmlAttribute, OOXML_NAMESPACE, ooxmlName, visitOoxmlElements } from '@mokrew/document/opc/ooxml/index';
import { ensureWordSettingsPart, openWordSettingsPart, wordSettingsContext, writeWordSettingsPart } from './wordDocumentEditor.part04.js';
import { insertWordSetting } from './wordSettingsOrder.js';
import {
    attribute, directWordChild, ensureContentTypeOverride, ensureNamespace, ensurePartRelationship, isWord, relationshipTargetById, partRelationshipById, removeNode, removePartRelationship,
    wordElement, wordRelationshipNamespace, wordValElement, uniquePartPath,
} from './wordDocumentEditor.part09.js';
import { removePartIfUnreferenced } from './wordDocumentEditor.part08.js';
import { wordMergeRelationshipRole, maxWordRecipientRuleCharacters, wordMergeRowHash, wordUniqueTagFallback } from '../../wordRecipientRules.js';
import { defaultWordMergeMappings, readWordMergeInput, wordMailMergeMappings, wordRecipientRoles } from '../../wordMailMergeSource.js';

export function writeWordMailMergeSettings(entries: OoxmlDraftEntries, docPart: string, context: WordAstContext, command: WordCommand<'word.setMailMergeMappings' | 'word.setMailMergeSource' | 'word.writeMailMergeRecipientRules'>) {
    const importing = command.kind === 'word.setMailMergeSource';
    if (importing && command.clear === true) return removeWordMailMergeSettings(docPart, context);
    const settings = importing ? ensureWordSettingsPart(docPart, context) : openWordSettingsPart(docPart, context);
    if (!settings) throw new Error('DOCX mail merge settings are unavailable');
    context = wordSettingsContext(context, settings.root);
    const parts = context.partChanges;
    const prior = directWordChild(settings.root, 'mailMerge');
    if (!importing) {
        const odso = prior && directWordChild(prior, 'odso');
        if (!odso) throw new Error('Select a CSV or TSV data source before mapping DOCX merge fields');
        if (command.kind === 'word.writeMailMergeRecipientRules') {
            writeWordRecipientPart(settings, context, odso, command);
            writeWordSettingsPart(context, settings);
            return;
        }
        if (!command.mergeColumns) throw new Error('Missing DOCX mail merge columns');
        const mappings = wordMailMergeMappings(command.mappings, command.mergeColumns, command.mergeAliases);
        for (const previous of childOoxmlElements(odso).filter(node => isWord(node, 'fieldMapData'))) removeNode(odso, previous);
        const position = odso.children.findIndex(node => node.kind === 'element' && isWord(node, 'recipientData'));
        odso.children.splice(position < 0 ? odso.children.length : position, 0, ...mappingElements(context, mappings, command.mergeColumns));
    } else {
        const { bytes, sourceName, table } = readWordMergeInput(command.sourceName, command.dataBase64);
        const filename = sourceName.replace(/[^a-z0-9._-]/giu, '_').slice(-120);
        const directory = posix.join(posix.dirname(docPart), 'mailMerge');
        const partPath = uniquePartPath(parts, directory, filename);
        const suffix = /\.tsv$/iu.test(sourceName) ? '\t' : ',';
        const namespace = wordRelationshipNamespace(context);
        const relId = ensurePartRelationship(parts, settings.partPath, namespace + '/mailMergeSource',
            posix.relative(posix.dirname(settings.partPath), partPath), 'Internal');
        const idName = relationshipIdName(settings.root, namespace);
        const link = (name: string) => wordElement(context, name, [attribute(idName, relId)]);
        const odso = wordElement(context, 'odso', [], [
            link('src'),
            wordValElement(context, 'colDelim', String(suffix.charCodeAt(0))),
            wordValElement(context, 'type', 'text'),
            wordValElement(context, 'fHdr', '1'),
            ...mappingElements(context, defaultWordMergeMappings(table.columns), table.columns),
        ]);
        const config = wordElement(context, 'mailMerge', [], [
            wordValElement(context, 'mainDocumentType', 'formLetters'),
            wordValElement(context, 'dataType', 'textFile'),
            link('dataSource'),
            odso,
        ]);
        if (prior) settings.root.children[settings.root.children.indexOf(prior)] = config;
        else insertWordSetting(settings.root, config);
        entries.set(partPath, bytes);
        ensureContentTypeOverride(parts, '/' + partPath, suffix === ',' ? 'text/csv' : 'text/tab-separated-values');
        if (prior) removeUnreferencedMergeLinks(settings, context, prior);
    }
    writeWordSettingsPart(context, settings);
}

export function removeWordMailMergeSettings(docPart: string, context: WordAstContext) {
    const settings = openWordSettingsPart(docPart, context);
    if (!settings) return;
    const merge = directWordChild(settings.root, 'mailMerge');
    if (!merge) return;
    removeNode(settings.root, merge);
    removeUnreferencedMergeLinks(settings, context, merge);
    writeWordSettingsPart(context, settings);
}

function relationshipIdName(root: OoxmlXmlElement, namespace: string) {
    const attributes = root.attributes.filter(({ name }) => name.namespaceUri === OOXML_NAMESPACE.xmlns && name.prefix === 'xmlns');
    let prefix = attributes.find(({ value }) => value === namespace)?.name.localName;
    if (!prefix) {
        prefix = 'r';
        for (let index = 1; attributes.some(({ name }) => name.localName === prefix); index++) prefix = 'r' + index;
        ensureNamespace(root, prefix, namespace);
    }
    return ooxmlName(prefix, 'id', namespace);
}

function removeUnreferencedMergeLinks(settings: WordSettingsPart, context: WordAstContext, merge: OoxmlXmlElement) {
    const parts = context.partChanges;
    const odso = directWordChild(merge, 'odso');
    const links = [...childOoxmlElements(merge), ...(odso ? childOoxmlElements(odso) : [])];
    const namespace = wordRelationshipNamespace(context);
    const ids = new Map<string,'data' | 'header' | 'recipients'>();
    for (const node of links) {
        const role = isWord(node, 'dataSource') || isWord(node, 'src') ? 'data'
            : isWord(node, 'headerSource') ? 'header' : isWord(node, 'recipientData') ? 'recipients' : undefined;
        const id = getOoxmlAttribute(node, namespace, 'id');
        if (id && role) ids.set(id, role);
    }
    visitOoxmlElements(settings.root, node => {
        const id = getOoxmlAttribute(node, namespace, 'id');
        if (id) ids.delete(id);
    });
    for (const [id, role] of ids) {
        const relationship = partRelationshipById(parts, settings.partPath, id, true);
        if (!relationship || wordMergeRelationshipRole(relationship.type, context.wordNamespace) !== role) continue;
        const part = relationshipTargetById(parts, settings.partPath, id);
        removePartRelationship(parts, settings.partPath, id);
        removePartIfUnreferenced(parts, part);
    }
}

function writeWordRecipientPart(settings: WordSettingsPart, context: WordAstContext, odso: OoxmlXmlElement, command: WordCommand<'word.writeMailMergeRecipientRules'>) {
    const parts = context.partChanges;
    const references = childOoxmlElements(odso, context.wordNamespace, 'recipientData');
    if (references.length > 1) throw new Error('Ambiguous DOCX recipient data references');
    const previous = references[0];
    let previousType: string | undefined;
    const namespace = wordRelationshipNamespace(context);
    if (previous) {
        const oldId = getOoxmlAttribute(previous, namespace, 'id');
        const oldPart = oldId && relationshipTargetById(parts, settings.partPath, oldId);
        const relation = oldId && partRelationshipById(parts, settings.partPath, oldId, true);
        if (!relation || !oldPart || wordMergeRelationshipRole(relation.type, context.wordNamespace) !== 'recipients') {
            throw new Error('Cannot replace an unrecognized DOCX recipient data relationship');
        }
        previousType = relation.type;
        removePartRelationship(parts, settings.partPath, oldId);
        removePartIfUnreferenced(parts, oldPart);
        removeNode(odso, previous);
    }
    if (!command.excluded.length) return;
    const { records, columns, mappings } = command.source;
    const candidate = mappings.Unique === undefined ? -1 : columns.indexOf(mappings.Unique);
    const unique = candidate >= 0 && records.every(row => row[candidate])
        && new Set(records.map(row => row[candidate])).size === records.length ? candidate : undefined;
    const hashes = unique === undefined ? records.map(wordMergeRowHash) : [];
    const counts = new Map<number,number>();
    for (const hash of hashes) counts.set(hash, (counts.get(hash) ?? 0) + 1);
    const stored = command.excluded.map(index => {
        if (unique !== undefined) {
            const value = records[index]?.[unique];
            if (!value) throw new Error('Missing DOCX merge recipient');
            return {column: unique, tag: Buffer.from(value, 'utf8').toString('base64')};
        }
        const hash = hashes[index];
        if (hash === undefined || counts.get(hash) !== 1) throw new Error('Map a unique recipient column before selecting indistinguishable source rows');
        return { column: 62, tag: wordUniqueTagFallback(hash) };
    });
    // Every generated rule has the same Word markup, with ASCII column and tag values.
    const ruleMarkup = '<w:recipientData><w:active w:val="0"/><w:column w:val=""/><w:uniqueTag w:val=""/></w:recipientData>';
    const rootMarkup = `<w:recipients xmlns:w="${context.wordNamespace}"></w:recipients>`;
    if (stored.reduce((length, rule) => length + ruleMarkup.length + String(rule.column).length + rule.tag.length,
        rootMarkup.length) > maxWordRecipientRuleCharacters) {
        throw new RangeError('The DOCX recipient rules exceed 5 MiB');
    }
    const recipientContext = { ...context, wordPrefix: 'w' };
    const root = wordElement(recipientContext, 'recipients', [], stored.map(({ column, tag }) =>
        wordElement(recipientContext, 'recipientData', [], [wordValElement(recipientContext, 'active', '0'),
            wordValElement(recipientContext, 'column', String(column)), wordValElement(recipientContext, 'uniqueTag', tag)])));
    ensureNamespace(root, 'w', context.wordNamespace);
    const directory = posix.dirname(settings.partPath);
    const partPath = uniquePartPath(parts, directory, 'recipientData.xml');
    const type = previousType ?? namespace + (context.wordNamespace === OOXML_NAMESPACE.strictWordprocessingml ? '/mailMergeRecipientData' : '/recipientData');
    const relId = ensurePartRelationship(parts, settings.partPath, type, posix.relative(directory, partPath), 'Internal');
    odso.children.push(wordElement(context, 'recipientData', [attribute(relationshipIdName(settings.root, namespace), relId)]));
    const document = { kind: 'document' as const, children: [root] };
    parts.write(partPath, document);
    ensureContentTypeOverride(parts, '/' + partPath, 'application/vnd.openxmlformats-officedocument.wordprocessingml.mailMergeRecipientData+xml');
}

function mappingElements(context: WordAstContext, mappings: MergeMappings, columns: string[]) {
    // Standard role positions stay fixed. Name-only bindings follow them.
    const roles = new Set<string>(wordRecipientRoles);
    const aliases = Object.keys(mappings).filter(name => name !== 'Courtesy Title' && !roles.has(name));
    return [...wordRecipientRoles, ...aliases].map(role => {
        const name = role === 'Title' ? mappings.Title || mappings['Courtesy Title'] : mappings[role];
        const index = name === undefined ? -1 : columns.indexOf(name);
        return wordElement(context, 'fieldMapData', [], [
            wordValElement(context, 'type', index < 0 ? 'null' : 'dbColumn'),
            ...(index < 0 || name === undefined ? [] : [wordValElement(context, 'name', name)]),
            wordValElement(context, 'mappedName', role),
            ...(index < 0 ? [] : [wordValElement(context, 'column', String(index))]),
        ]);
    });
}
