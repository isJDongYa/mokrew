// @ts-nocheck
import { posix } from 'node:path';
import { childOoxmlElements, getOoxmlAttribute, OOXML_NAMESPACE, ooxmlName, serializeOoxmlXml, visitOoxmlElements } from '@mokrew/document/opc/ooxml/index';
import { writeArchiveText } from '@mokrew/document/opc/opc/package';
import { ensureWordSettingsPart, openWordSettingsPart, wordSettingsContext, writeWordSettingsPart } from './wordDocumentEditor.part04.js';
import { insertWordSetting } from './wordSettingsOrder.js';
import {
    attribute, directWordChild, ensureContentTypeOverride, ensureNamespace, ensurePartRelationship, isWord, relationshipTargetById, partRelationshipById, removeNode, removePartRelationship,
    wordElement, wordRelationshipNamespace, wordValElement, uniquePartPath,
} from './wordDocumentEditor.part09.js';
import { removePartIfUnreferenced } from './wordDocumentEditor.part08.js';
import { wordMergeRelationshipRole, maxWordRecipientRuleCharacters, wordMergeRowHash, wordUniqueTagFallback } from '../../wordRecipientRules.js';
import { defaultWordMergeMappings, readWordMergeInput, wordMailMergeMappings, wordRecipientRoles } from '../../wordMailMergeSource.js';

export function writeWordMailMergeSettings(entries, docPart, context, command) {
    const importing = command.kind === 'word.setMailMergeSource';
    if (importing && command.clear === true) return removeWordMailMergeSettings(entries, docPart, context);
    const settings = importing ? ensureWordSettingsPart(entries, docPart, context) : openWordSettingsPart(entries, docPart, context);
    if (!settings) throw new Error('DOCX mail merge settings are unavailable');
    context = wordSettingsContext(context, settings.root);
    const parts = context.partChanges;
    const prior = directWordChild(settings.root, 'mailMerge');
    if (!importing) {
        const odso = prior && directWordChild(prior, 'odso');
        if (!odso) throw new Error('Select a CSV or TSV data source before mapping DOCX merge fields');
        if (command.kind === 'word.writeMailMergeRecipientRules') {
            writeWordRecipientPart(entries, settings, context, odso, command);
            writeWordSettingsPart(entries, context, settings);
            return;
        }
        const mappings = wordMailMergeMappings(command.mappings, command.mergeColumns, command.mergeAliases);
        for (const previous of childOoxmlElements(odso).filter(node => isWord(node, 'fieldMapData'))) removeNode(odso, previous);
        const position = odso.children.findIndex(node => node.kind === 'element' && isWord(node, 'recipientData'));
        odso.children.splice(position < 0 ? odso.children.length : position, 0, ...mappingElements(context, mappings, command.mergeColumns));
    } else {
        const { bytes, sourceName, table } = readWordMergeInput(command.sourceName, command.dataBase64);
        const filename = sourceName.replace(/[^a-z0-9._-]/giu, '_').slice(-120);
        const directory = posix.join(posix.dirname(docPart), 'mailMerge');
        const partPath = uniquePartPath(parts ?? entries, directory, filename);
        const suffix = /\.tsv$/iu.test(sourceName) ? '\t' : ',';
        const namespace = wordRelationshipNamespace(context);
        const relId = ensurePartRelationship(entries, settings.partPath, namespace + '/mailMergeSource',
            posix.relative(posix.dirname(settings.partPath), partPath), 'Internal', parts);
        const idName = relationshipIdName(settings.root, namespace);
        const link = name => wordElement(context, name, [attribute(idName, relId)]);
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
        ensureContentTypeOverride(entries, '/' + partPath, suffix === ',' ? 'text/csv' : 'text/tab-separated-values', parts);
        if (prior) removeUnreferencedMergeLinks(entries, settings, context, prior);
    }
    writeWordSettingsPart(entries, context, settings);
}

export function removeWordMailMergeSettings(entries, docPart, context) {
    const settings = openWordSettingsPart(entries, docPart, context);
    if (!settings) return;
    const merge = directWordChild(settings.root, 'mailMerge');
    if (!merge) return;
    removeNode(settings.root, merge);
    removeUnreferencedMergeLinks(entries, settings, context, merge);
    writeWordSettingsPart(entries, context, settings);
}

function relationshipIdName(root, namespace) {
    const attributes = root.attributes.filter(({ name }) => name.namespaceUri === OOXML_NAMESPACE.xmlns && name.prefix === 'xmlns');
    let prefix = attributes.find(({ value }) => value === namespace)?.name.localName;
    if (!prefix) {
        prefix = 'r';
        for (let index = 1; attributes.some(({ name }) => name.localName === prefix); index++) prefix = 'r' + index;
        ensureNamespace(root, prefix, namespace);
    }
    return ooxmlName(prefix, 'id', namespace);
}

function removeUnreferencedMergeLinks(entries, settings, context, merge) {
    const parts = context.partChanges;
    const odso = directWordChild(merge, 'odso');
    const links = [...childOoxmlElements(merge), ...(odso ? childOoxmlElements(odso) : [])];
    const namespace = wordRelationshipNamespace(context);
    const ids = new Map();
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
        const relationship = partRelationshipById(entries, settings.partPath, id, true, parts);
        if (!relationship || wordMergeRelationshipRole(relationship.type, context.wordNamespace) !== role) continue;
        const part = relationshipTargetById(entries, settings.partPath, id, parts);
        removePartRelationship(entries, settings.partPath, id, parts);
        removePartIfUnreferenced(entries, part, parts);
    }
}

function writeWordRecipientPart(entries, settings, context, odso, command) {
    const parts = context.partChanges;
    const references = childOoxmlElements(odso, context.wordNamespace, 'recipientData');
    if (references.length > 1) throw new Error('Ambiguous DOCX recipient data references');
    const previous = references[0];
    let previousType;
    const namespace = wordRelationshipNamespace(context);
    if (previous) {
        const oldId = getOoxmlAttribute(previous, namespace, 'id');
        const oldPart = oldId && relationshipTargetById(entries, settings.partPath, oldId, parts);
        const relation = oldId && partRelationshipById(entries, settings.partPath, oldId, true, parts);
        if (!relation || !oldPart || wordMergeRelationshipRole(relation.type, context.wordNamespace) !== 'recipients') {
            throw new Error('Cannot replace an unrecognized DOCX recipient data relationship');
        }
        previousType = relation.type;
        removePartRelationship(entries, settings.partPath, oldId, parts);
        removePartIfUnreferenced(entries, oldPart, parts);
        removeNode(odso, previous);
    }
    if (!command.excluded.length) return;
    const { records, columns, mappings } = command.source;
    const candidate = columns.indexOf(mappings.Unique);
    const unique = candidate >= 0 && records.every(row => row[candidate])
        && new Set(records.map(row => row[candidate])).size === records.length ? candidate : undefined;
    const hashes = unique === undefined ? records.map(wordMergeRowHash) : [];
    const counts = new Map();
    for (const hash of hashes) counts.set(hash, (counts.get(hash) ?? 0) + 1);
    const stored = command.excluded.map(index => {
        if (unique !== undefined) return { column: unique, tag: Buffer.from(records[index][unique], 'utf8').toString('base64') };
        if (counts.get(hashes[index]) !== 1) throw new Error('Map a unique recipient column before selecting indistinguishable source rows');
        return { column: 62, tag: wordUniqueTagFallback(hashes[index]) };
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
    const partPath = uniquePartPath(parts ?? entries, directory, 'recipientData.xml');
    const type = previousType ?? namespace + (context.wordNamespace === OOXML_NAMESPACE.strictWordprocessingml ? '/mailMergeRecipientData' : '/recipientData');
    const relId = ensurePartRelationship(entries, settings.partPath, type, posix.relative(directory, partPath), 'Internal', parts);
    odso.children.push(wordElement(context, 'recipientData', [attribute(relationshipIdName(settings.root, namespace), relId)]));
    const document = { kind: 'document', children: [root] };
    if (parts) parts.write(partPath, document);
    else writeArchiveText(entries, partPath, serializeOoxmlXml(document));
    ensureContentTypeOverride(entries, '/' + partPath, 'application/vnd.openxmlformats-officedocument.wordprocessingml.mailMergeRecipientData+xml', parts);
}

function mappingElements(context, mappings, columns) {
    // Standard role positions stay fixed. Name-only bindings follow them.
    const aliases = Object.keys(mappings).filter(name => name !== 'Courtesy Title' && !wordRecipientRoles.includes(name));
    return [...wordRecipientRoles, ...aliases].map(role => {
        const name = role === 'Title' ? mappings.Title || mappings['Courtesy Title'] : mappings[role];
        const index = columns.indexOf(name);
        return wordElement(context, 'fieldMapData', [], [
            wordValElement(context, 'type', index < 0 ? 'null' : 'dbColumn'),
            ...(index < 0 ? [] : [wordValElement(context, 'name', name)]),
            wordValElement(context, 'mappedName', role),
            ...(index < 0 ? [] : [wordValElement(context, 'column', String(index))]),
        ]);
    });
}
