// @ts-nocheck
import { posix } from 'node:path';
import { childOoxmlElements, getOoxmlAttribute, ooxmlName, serializeOoxmlXml, visitOoxmlElements } from '@mokrew/document/opc/ooxml/index';
import { writeArchiveText } from '@mokrew/document/opc/opc/package';
import { ensureWordSettingsPart, openWordSettingsPart } from './wordDocumentEditor.part04.js';
import {
    attribute, directWordChild, ensureContentTypeOverride, ensureNamespace, ensurePartRelationship, isWord, relationshipTargetById, partRelationshipById, removeNode, removePartRelationship,
    wordElement, wordRelationshipNamespace, wordValElement, uniquePartPath,
} from './wordDocumentEditor.part09.js';
import { removePartIfUnreferenced } from './wordDocumentEditor.part08.js';
import { wordMergeRowHash, wordUniqueTagFallback } from '../../wordRecipientRules.js';
import { defaultWordMergeMappings, readWordMergeInput, wordMailMergeMappings, wordRecipientRoles } from '../../wordMailMergeSource.js';

const settingsBeforeMerge = new Set([
    'writeProtection', 'view', 'zoom', 'removePersonalInformation', 'removeDateAndTime', 'doNotDisplayPageBoundaries',
    'displayBackgroundShape', 'printPostScriptOverText', 'printFractionalCharacterWidth', 'printFormsData',
    'embedTrueTypeFonts', 'embedSystemFonts', 'saveSubsetFonts', 'saveFormsData', 'mirrorMargins', 'alignBordersAndEdges',
    'bordersDoNotSurroundHeader', 'bordersDoNotSurroundFooter', 'gutterAtTop', 'hideSpellingErrors', 'hideGrammaticalErrors',
    'activeWritingStyle', 'proofState', 'formsDesign', 'attachedTemplate', 'linkStyles', 'stylePaneFormatFilter',
    'stylePaneSortMethod', 'documentType',
]);

export function writeWordMailMergeSettings(entries, docPart, context, command) {
    const importing = command.kind === 'word.setMailMergeSource';
    const settings = importing ? ensureWordSettingsPart(entries, docPart, context) : openWordSettingsPart(entries, docPart, context);
    if (!settings) throw new Error('DOCX mail merge settings are unavailable');
    const prior = directWordChild(settings.root, 'mailMerge');
    if (!importing) {
        const odso = prior && directWordChild(prior, 'odso');
        if (!odso) throw new Error('Select a CSV or TSV data source before mapping DOCX merge fields');
        if (command.kind === 'word.writeMailMergeRecipientRules') {
            writeWordRecipientPart(entries, settings, context, odso, command);
            writeArchiveText(entries, settings.partPath, serializeOoxmlXml(settings.document));
            return;
        }
        const mappings = wordMailMergeMappings(command.mappings, command.mergeColumns);
        for (const previous of childOoxmlElements(odso).filter(node => isWord(node, 'fieldMapData'))) removeNode(odso, previous);
        const position = odso.children.findIndex(node => node.kind === 'element' && isWord(node, 'recipientData'));
        odso.children.splice(position < 0 ? odso.children.length : position, 0, ...mappingElements(context, mappings, command.mergeColumns));
    } else {
        const { bytes, sourceName, table } = readWordMergeInput(command.sourceName, command.dataBase64);
        const filename = sourceName.replace(/[^a-z0-9._-]/giu, '_').slice(-120);
        const directory = posix.join(posix.dirname(docPart), 'mailMerge');
        const partPath = uniquePartPath(entries, directory, filename);
        const suffix = /\.tsv$/iu.test(sourceName) ? '\t' : ',';
        const namespace = wordRelationshipNamespace(context);
        const relId = ensurePartRelationship(entries, settings.partPath, namespace + '/mailMergeSource',
            posix.relative(posix.dirname(settings.partPath), partPath), 'Internal');
        ensureNamespace(settings.root, 'r', namespace);
        const link = name => wordElement(context, name, [attribute(ooxmlName('r', 'id', namespace), relId)]);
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
        else {
            const next = settings.root.children.findIndex(node => node.kind === 'element' && node.name.namespaceUri === context.wordNamespace
                && !settingsBeforeMerge.has(node.name.localName));
            settings.root.children.splice(next < 0 ? settings.root.children.length : next, 0, config);
        }
        entries.set(partPath, bytes);
        ensureContentTypeOverride(entries, '/' + partPath, suffix === ',' ? 'text/csv' : 'text/tab-separated-values');
        if (prior) removeUnreferencedMergeLinks(entries, settings, context, prior);
    }
    writeArchiveText(entries, settings.partPath, serializeOoxmlXml(settings.document));
}

export function removeWordMailMergeSettings(entries, docPart, context) {
    const settings = openWordSettingsPart(entries, docPart, context);
    if (!settings) return;
    const merge = directWordChild(settings.root, 'mailMerge');
    if (!merge) return;
    removeNode(settings.root, merge);
    writeArchiveText(entries, settings.partPath, serializeOoxmlXml(settings.document));
    removeUnreferencedMergeLinks(entries, settings, context, merge);
}

function removeUnreferencedMergeLinks(entries, settings, context, merge) {
    const odso = directWordChild(merge, 'odso');
    const links = [...childOoxmlElements(merge), ...(odso ? childOoxmlElements(odso) : [])];
    const namespace = wordRelationshipNamespace(context);
    const ids = new Set(links.flatMap(node => {
        const id = getOoxmlAttribute(node, namespace, 'id');
        return id ? [id] : [];
    }));
    visitOoxmlElements(settings.root, node => {
        const id = getOoxmlAttribute(node, namespace, 'id');
        if (id) ids.delete(id);
    });
    for (const id of ids) {
        const relationship = partRelationshipById(entries, settings.partPath, id, true);
        if (!relationship || !/\/(?:mailMergeSource|mailMergeHeaderSource|recipientData|mailMergeRecipientData)$/u.test(relationship.type)) continue;
        const part = relationshipTargetById(entries, settings.partPath, id);
        removePartRelationship(entries, settings.partPath, id);
        if (part && entries.has(part)) removePartIfUnreferenced(entries, part);
    }
}

function writeWordRecipientPart(entries, settings, context, odso, command) {
    const previous = directWordChild(odso, 'recipientData');
    const namespace = wordRelationshipNamespace(context);
    if (previous) {
        const oldId = getOoxmlAttribute(previous, namespace, 'id');
        const oldPart = oldId && relationshipTargetById(entries, settings.partPath, oldId);
        const relation = oldId && partRelationshipById(entries, settings.partPath, oldId, true);
        if (relation && /\/(?:recipientData|mailMergeRecipientData)$/u.test(relation.type)) {
            removePartRelationship(entries, settings.partPath, oldId);
            if (oldPart && entries.has(oldPart)) removePartIfUnreferenced(entries, oldPart);
        }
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
    const root = wordElement(context, 'recipients', [], stored.map(({ column, tag }) =>
        wordElement(context, 'recipientData', [], [wordValElement(context, 'active', '0'),
            wordValElement(context, 'column', String(column)), wordValElement(context, 'uniqueTag', tag)])));
    ensureNamespace(root, context.wordPrefix || 'w', context.wordNamespace);
    const directory = posix.dirname(settings.partPath);
    const partPath = uniquePartPath(entries, directory, 'recipientData.xml');
    const family = context.wordNamespace.includes('purl.oclc.org') ? '/mailMergeRecipientData' : '/recipientData';
    const relId = ensurePartRelationship(entries, settings.partPath, namespace + family, posix.relative(directory, partPath), 'Internal');
    ensureNamespace(settings.root, 'r', namespace);
    odso.children.push(wordElement(context, 'recipientData', [attribute(ooxmlName('r', 'id', namespace), relId)]));
    writeArchiveText(entries, partPath, serializeOoxmlXml({ kind: 'document', children: [root] }));
    ensureContentTypeOverride(entries, '/' + partPath, 'application/vnd.openxmlformats-officedocument.wordprocessingml.mailMergeRecipientData+xml');
}

function mappingElements(context, mappings, columns) {
    return wordRecipientRoles.map(role => {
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
