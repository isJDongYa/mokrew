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
import { itemAt } from '@mokrew/contracts/field-values';
import type { Pdf2DocumentEditCommand } from '../pdfTypes.js';
import type { PdfDictValue, PdfRefValue, PdfValue } from '@mokrew/document/pdf/syntax/pdfValues';
import type { PdfDocumentModel } from '../document/pdfDocumentModel.js';
import { collectPdfNameTree, pdfStructureResolvedDict } from '../document/pdfDocumentStructureHelpers.js';
import { collectPdfAttachmentContexts, PDF_AF_RELATIONSHIPS } from '../document/pdfAttachmentStructure.js';
import { decodePdfTextString, encodePdfTextStringHex } from '@mokrew/document/pdf/syntax/pdfTextString';
import { isPdfDict, isPdfRef, isPdfStream, objectKey } from '@mokrew/document/pdf/syntax/pdfValues';
import { validatePdfTextString } from './pdfEditingValidation.js';
import { pdfDateString } from './pdfAnnotationReviewEditing.js';
import { editPdfNameTree, pdfNameTreeTextKey } from './pdfNameTreeEditing.js';

export type AttachmentChanges = {
    filename?: string;
    description?: string | null;
    dataBase64?: string;
    association?: string | null;
    contentType?: string | null;
    modifiedAt?: string;
};
type AttachmentCommand = Extract<Pdf2DocumentEditCommand, {
    kind:'pdf.addAttachment' | 'pdf.updateAttachment' | 'pdf.deleteAttachment';
}>;
type Objects = ReadonlyMap<string, {value: PdfValue}>;

export const PDF_ATTACHMENT_MAX_BYTES = 25 * 1024 * 1024;

export function withPdfAttachmentTimestamp<T extends {kind?:string; dataBase64?:string | null}>(command: T, clock: { now(): Date } | undefined) {
    if (command.kind === 'pdf.addAttachment' || command.kind === 'pdf.updateAttachment' && command.dataBase64 !== undefined) {
        return {...command,modifiedAt:pdfDateString(clock?.now?.() ?? new Date())};
    }
    return command;
}

export function validatePdfAttachmentFilename(value: string | undefined) {
    if (typeof value !== 'string' || value.trim() !== value || value.length === 0 || value.length > 255) {
        throw new TypeError('PDF attachment filename must be a non-empty string of at most 255 characters');
    }
    if (value === '.' || value === '..' || /[\\/\u0000-\u001f\u007f]/u.test(value)) {
        throw new TypeError('PDF attachment filename must not contain a path or control characters');
    }
    validatePdfTextString(value);
}

export function validatePdfAttachmentDescription(value: string | undefined | null) {
    if (value === null || value === undefined) return;
    if (typeof value !== 'string' || value.length > 4_096) {
        throw new TypeError('PDF attachment description must be a string of at most 4096 characters or null');
    }
    validatePdfTextString(value);
}

export function validatePdfAttachmentContentType(value: string | undefined | null) {
    if (value === null || value === undefined) return;
    if (typeof value !== 'string' || value.length > 127
        || !/^[A-Za-z0-9!#$&^_.+-]+\/[A-Za-z0-9!#$&^_.+-]+$/u.test(value)) {
        throw new TypeError('PDF attachment contentType must be a valid media type without parameters or null');
    }
}

function validateAttachmentAssociation(value: string | null | undefined) {
    if (value === null || value === undefined) return;
    if (typeof value !== 'string' || !PDF_AF_RELATIONSHIPS.includes(value)) {
        throw new TypeError(`PDF attachment association/AFRelationship must be one of ${PDF_AF_RELATIONSHIPS.join(', ')} or null`);
    }
}

export function decodePdfAttachmentBase64(value: string | undefined) {
    if (typeof value !== 'string'
        || !/^(?:[A-Za-z0-9+/]{4})*(?:[A-Za-z0-9+/]{2}==|[A-Za-z0-9+/]{3}=)?$/u.test(value)) {
        throw new TypeError('PDF attachment dataBase64 must be canonical Base64');
    }
    const bytes = Buffer.from(value, 'base64');
    if (bytes.byteLength > PDF_ATTACHMENT_MAX_BYTES) {
        throw new RangeError(`PDF attachment exceeds the ${PDF_ATTACHMENT_MAX_BYTES}-byte authoring limit`);
    }
    return bytes;
}

export function validatePdfAttachmentCommand(model: PdfDocumentModel, command: AttachmentCommand) {
    const attachments = collectPdfAttachmentContexts(model);
    if (command.kind === 'pdf.addAttachment') {
        validatePdfAttachmentFilename(command.filename);
        validatePdfAttachmentDescription(command.description);
        validatePdfAttachmentContentType(command.contentType);
        validateAttachmentAssociation(command.association);
        decodePdfAttachmentBase64(command.dataBase64);
        return;
    }
    if (typeof command.attachmentId !== 'string' || command.attachmentId.length === 0) {
        throw new TypeError('PDF attachment edit requires attachmentId');
    }
    const attachment = attachments.find(({ id }: { id: string }) => id === command.attachmentId);
    if (!attachment) throw new RangeError(`PDF attachment was not found: ${command.attachmentId}`);
    if (command.kind === 'pdf.deleteAttachment') {
        if (attachment.nameTreeValue === undefined && attachment.associatedValue === undefined) {
            throw new Error('PDF attachment is linked by a page or object and cannot be removed from the document attachment list');
        }
        return;
    }
    if (command.kind !== 'pdf.updateAttachment') throw new TypeError('Unsupported PDF attachment command');
    if (!(['filename', 'description', 'contentType', 'association', 'dataBase64'] as const).some((field) => command[field] !== undefined)) {
        throw new TypeError('PDF attachment update must change at least one property');
    }
    if (command.filename !== undefined) {
        validatePdfAttachmentFilename(command.filename);
        if (attachments.some(({ id, filename, nameTreeKey }) => id !== command.attachmentId
            && (filename === command.filename || nameTreeKey === command.filename))) {
            throw new Error(`PDF attachment already exists with filename: ${command.filename}`);
        }
    }
    validatePdfAttachmentDescription(command.description);
    validatePdfAttachmentContentType(command.contentType);
    validateAttachmentAssociation(command.association);
    if (command.dataBase64 !== undefined) decodePdfAttachmentBase64(command.dataBase64);
    if (!attachment.fileSpecRef && attachment.associations?.some(claim => claim.scope !== 'document')) {
        throw new Error('PDF directly linked FileSpec cannot be updated through the attachment list');
    }
    if (command.association === null && attachment.associatedValue === undefined
        && attachment.associations?.some(claim => claim.scope !== 'document')) {
        throw new Error('PDF page and object attachments require an AFRelationship');
    }
}

function refKey(value: PdfValue | undefined): string | null {
    return isPdfRef(value) ? objectKey(value.objectNumber, value.generationNumber) : null;
}

function pendingValue(model: PdfDocumentModel, objects: Objects, value: PdfValue | undefined) {
    const key = refKey(value);
    return key ? objects.get(key)?.value ?? model.objects.get(key)?.value : value;
}

function pendingDict(model: PdfDocumentModel, objects: Objects, value: PdfValue | undefined) {
    const resolved = pendingValue(model, objects, value);
    return isPdfDict(resolved) ? resolved : null;
}

function pendingArray(model: PdfDocumentModel, objects: Objects, value: PdfValue | undefined) {
    const resolved = pendingValue(model, objects, value);
    return Array.isArray(resolved) ? [...resolved] : [];
}

function samePdfValue(left: PdfValue | undefined, right: PdfValue) {
    return left === right || (isPdfRef(left) && isPdfRef(right)
        && left.objectNumber === right.objectNumber
        && left.generationNumber === right.generationNumber);
}

function uniquePdfValues(values: PdfValue[]) {
    return values.filter((value, index: number) => values.findIndex((candidate) => samePdfValue(candidate, value)) === index);
}

function attachmentEntries(model: PdfDocumentModel) {
    const names = pdfStructureResolvedDict(model, model.catalog.entries.Names);
    const embeddedFiles = names?.entries.EmbeddedFiles;
    return collectPdfNameTree(model, embeddedFiles).entries.map((entry) => ({ ...entry }));
}

// EmbeddedFiles keys must be unique. Filespec /F and /UF are display names
// and can legitimately repeat for independent attached streams.
function attachmentTreeKey(entries: {name:string}[], filename: string) {
    const used = new Set(entries.map(entry => decodePdfTextString(entry.name)));
    let key = filename;
    for (let suffix = 2; used.has(key); suffix++) key = filename + ' (' + suffix + ')';
    return pdfNameTreeTextKey(key);
}

function collectionFolderIds(model: PdfDocumentModel, collection: PdfDictValue | null) {
    const ids = new Set<number>();
    const seen = new Set<PdfDictValue>();
    const pending = [collection?.entries.Folders];
    while (pending.length) {
        const folder = pdfStructureResolvedDict(model, pending.pop());
        if (!folder || seen.has(folder)) continue;
        seen.add(folder);
        if (typeof folder.entries.ID === 'number') ids.add(folder.entries.ID);
        pending.push(folder.entries.Child, folder.entries.Next);
    }
    return ids;
}

function collectionTextBytes(value: string, previous = '') {
    if (previous.startsWith('\xef\xbb\xbf')) return Buffer.from('\ufeff' + value, 'utf8').toString('latin1');
    if (!previous.startsWith('\xfe\xff') && /^[\x20-\x7e]*$/u.test(value)) return value;
    return Buffer.from(encodePdfTextStringHex(value), 'hex').toString('latin1');
}

function renameCollectionAttachment(previousKey: string, filename: string, folderIds: Set<number>) {
    const folderTag = /^(<([0-9]+)>)/u.exec(decodePdfTextString(previousKey) ?? '');
    const prefix = folderTag && folderIds.has(Number(folderTag[2])) ? folderTag[1] : '';
    return collectionTextBytes(prefix + filename, previousKey);
}

function without(entries: Record<string, PdfValue>, ...keys: string[]) {
    const result = { ...entries };
    for (const key of keys) delete result[key];
    return result;
}

type AttachmentWriter = {
    model: PdfDocumentModel;
    commands: readonly Pdf2DocumentEditCommand[];
    catalogRef: PdfRefValue | null;
    objects: Objects;
    addObject(ref: PdfRefValue, value: PdfValue): void;
    replaceEntries(ref: PdfRefValue, entries: PdfDictValue['entries']): void;
    nextRef(): PdfRefValue;
    dict: typeof import('@mokrew/document/pdf/syntax/pdfObjectValues').pdfDict;
    name: typeof import('@mokrew/document/pdf/syntax/pdfObjectValues').pdfName;
    stream: typeof import('@mokrew/document/pdf/syntax/pdfObjectValues').pdfStream;
};

export function writePdfAttachments({ model, commands, catalogRef, objects, addObject, replaceEntries, nextRef, dict, name, stream }: AttachmentWriter) {
    const attachmentCommands = commands.filter(command => command.kind === 'pdf.addAttachment'
        || command.kind === 'pdf.updateAttachment' || command.kind === 'pdf.deleteAttachment');
    if (attachmentCommands.length === 0) return;
    if (!catalogRef) throw new Error('PDF attachment editing requires an editable indirect Catalog');

    const catalog = pendingDict(model, objects, catalogRef);
    if (!catalog) throw new Error('PDF Catalog is not an editable indirect dictionary');
    const namesValue = catalog.entries.Names;
    const collectionValue = catalog.entries.Collection;
    const collection = pendingDict(model, objects, collectionValue);
    const originalInitialDocument = pendingValue(model, objects, collection?.entries.D);
    const folderIds = attachmentCommands.some(command => command.kind === 'pdf.updateAttachment' && command.filename !== undefined)
        ? collectionFolderIds(model, collection) : new Set<number>();
    let initialDocument = originalInitialDocument;
    const associatedFilesValue = catalog.entries.AF;
    let associatedFiles = pendingArray(model, objects, associatedFilesValue);
    const removeAssociatedFile = (value: PdfValue) => {
        associatedFiles = associatedFiles.filter((candidate) => !samePdfValue(candidate, value));
    };

    const originalContexts = collectPdfAttachmentContexts(model);
    const contextById = new Map(originalContexts.map(context => [context.id, context]));
    const entries: {name:string; value:PdfValue}[] = attachmentEntries(model);
    let namesChanged = false;
    for (const command of attachmentCommands) {
        if (command.kind === 'pdf.addAttachment') {
            const embeddedRef = nextRef();
            const fileSpecRef = nextRef();
            const bytes = decodePdfAttachmentBase64(command.dataBase64);
            addObject(embeddedRef, stream(bytes, {
                Type: name('EmbeddedFile'),
                ...(command.contentType || command.association
                    ? { Subtype: name(command.contentType ?? 'application/octet-stream') } : {}),
                Params: dict({ Size: bytes.byteLength, ...(command.modifiedAt !== undefined ? {ModDate: command.modifiedAt} : {}) }),
            }));
            const filename = pdfNameTreeTextKey(command.filename);
            replaceEntries(fileSpecRef, {
                Type: name('Filespec'), F: filename, UF: filename,
                ...(command.description ? { Desc: pdfNameTreeTextKey(command.description) } : {}),
                ...(command.association ? { AFRelationship: name(command.association) } : {}),
                EF: dict({ F: embeddedRef }),
            });
            entries.push({ name: attachmentTreeKey(entries, command.filename), value: fileSpecRef });
            namesChanged = true;
            if (command.association) associatedFiles.push(fileSpecRef);
            continue;
        }
        const context = contextById.get(command.attachmentId);
        const index = entries.findIndex(({ value }) => value === context?.nameTreeValue
            || (isPdfRef(value) && isPdfRef(context?.nameTreeValue)
                && value.objectNumber === context.nameTreeValue.objectNumber
                && value.generationNumber === context.nameTreeValue.generationNumber));
        if (!context || (context.nameTreeValue !== undefined && index < 0)) {
            throw new Error(`PDF attachment cannot be written: ${command.attachmentId}`);
        }
        const originalFileSpecValue = context.fileSpecRef ?? context.nameTreeValue ?? context.associatedValue ?? context.fileSpec;
        if (command.kind === 'pdf.deleteAttachment') {
            if (index >= 0) {
                if (initialDocument === itemAt(entries, index).name) initialDocument = undefined;
                entries.splice(index, 1);
                namesChanged = true;
            }
            removeAssociatedFile(originalFileSpecValue);
            continue;
        }

        const fileSpecRef = context.fileSpecRef ?? nextRef();
        const fileSpecEntries = { ...(pendingDict(model, objects, fileSpecRef) ?? context.fileSpec).entries };
        const filename = command.filename ?? context.filename;
        fileSpecEntries.Type = name('Filespec');
        if (command.filename !== undefined || fileSpecEntries.F == null && fileSpecEntries.UF == null) {
            const filenameValue = collection && index >= 0 ? collectionTextBytes(filename) : pdfNameTreeTextKey(filename);
            fileSpecEntries.F = filenameValue;
            fileSpecEntries.UF = filenameValue;
        }
        if (command.description === null) delete fileSpecEntries.Desc;
        else if (command.description !== undefined) fileSpecEntries.Desc = pdfNameTreeTextKey(command.description);
        if (command.association === null) {
            if (!context.associations?.some(claim => claim.scope !== 'document')) delete fileSpecEntries.AFRelationship;
            removeAssociatedFile(originalFileSpecValue);
        }
        else if (command.association !== undefined) {
            fileSpecEntries.AFRelationship = name(command.association);
            if (context.associatedValue !== undefined || !context.associations?.length) {
                removeAssociatedFile(originalFileSpecValue);
                associatedFiles.push(fileSpecRef);
            }
        }
        else if (context.associatedValue !== undefined && !samePdfValue(context.associatedValue, fileSpecRef)) {
            removeAssociatedFile(context.associatedValue);
            associatedFiles.push(fileSpecRef);
        }

        if (command.dataBase64 !== undefined || command.contentType !== undefined) {
            const ef = pendingDict(model, objects, fileSpecEntries.EF);
            const embeddedKey = context.embedded?.key ?? 'F';
            const existingEmbeddedValue = ef?.entries[embeddedKey];
            const existingEmbedded = pendingValue(model, objects, existingEmbeddedValue);
            const embeddedRef = nextRef();
            const data = command.dataBase64 === undefined
                ? Buffer.from(isPdfStream(existingEmbedded) ? existingEmbedded.data : Buffer.alloc(0))
                : decodePdfAttachmentBase64(command.dataBase64);
            const existingEntries = isPdfStream(existingEmbedded) ? existingEmbedded.dict.entries : {};
            const streamEntries: Record<string, PdfValue> = { ...existingEntries, Type: name('EmbeddedFile') };
            if (command.contentType === null) delete streamEntries.Subtype;
            else if (command.contentType !== undefined) streamEntries.Subtype = name(command.contentType);
            if (fileSpecEntries.AFRelationship !== undefined && streamEntries.Subtype === undefined) {
                streamEntries.Subtype = name('application/octet-stream');
            }
            if (command.dataBase64 !== undefined) {
                delete streamEntries.Filter;
                delete streamEntries.DecodeParms;
                const params = pendingDict(model, objects, streamEntries.Params);
                streamEntries.Params = dict({
                    ...without(params?.entries ?? {}, 'CheckSum'),
                    Size: data.byteLength,
                    ...(command.modifiedAt !== undefined ? {ModDate: command.modifiedAt} : {}),
                });
            }
            addObject(embeddedRef, stream(data, streamEntries));
            const efEntries = { ...ef?.entries };
            efEntries[embeddedKey] = embeddedRef;
            for (const alias of ['F', 'UF', 'DOS', 'Mac', 'Unix']) {
                if (alias !== embeddedKey && existingEmbeddedValue !== undefined && samePdfValue(efEntries[alias],existingEmbeddedValue)) {
                    efEntries[alias] = embeddedRef;
                }
            }
            fileSpecEntries.EF = dict(efEntries);
        }
        replaceEntries(fileSpecRef, fileSpecEntries);
        if (index >= 0 && (command.filename !== undefined || !context.fileSpecRef)) {
            const previousKey = itemAt(entries, index).name;
            const nextKey = command.filename === undefined ? previousKey : collection
                ? renameCollectionAttachment(previousKey, filename, folderIds) : pdfNameTreeTextKey(filename);
            if (collection && nextKey !== previousKey) {
                if (entries.some((entry, entryIndex) => entryIndex !== index && entry.name === nextKey)) {
                    throw new Error(`PDF attachment already exists with filename: ${filename}`);
                }
                if (initialDocument === previousKey) initialDocument = nextKey;
            }
            entries[index] = { ...itemAt(entries, index), name: nextKey, value: fileSpecRef };
            namesChanged = true;
        }
    }

    const catalogEntries = { ...catalog.entries };
    if (collection && initialDocument !== originalInitialDocument) {
        const collectionEntries = { ...collection.entries };
        if (initialDocument === undefined) delete collectionEntries.D;
        else collectionEntries.D = initialDocument;
        if (isPdfRef(collectionValue)) replaceEntries(collectionValue, collectionEntries);
        else catalogEntries.Collection = dict(collectionEntries);
    }
    if (namesChanged) {
        const namesDict = pendingDict(model, objects, namesValue);
        const namesEntries = { ...(namesDict?.entries ?? {}) };
        const embeddedValue = namesEntries.EmbeddedFiles;
        if (entries.length === 0) {
            delete namesEntries.EmbeddedFiles;
        }
        else {
            const embeddedEntries = editPdfNameTree({resolve:value=>pendingValue(model,objects,value),replaceEntries,nextRef},
                embeddedValue,entries);
            if (isPdfRef(embeddedValue)) {
                replaceEntries(embeddedValue, embeddedEntries);
                namesEntries.EmbeddedFiles = embeddedValue;
            }
            else {
                const embeddedRef = nextRef();
                replaceEntries(embeddedRef, embeddedEntries);
                namesEntries.EmbeddedFiles = embeddedRef;
            }
        }

        if (Object.keys(namesEntries).length === 0) {
            delete catalogEntries.Names;
        }
        else if (isPdfRef(namesValue)) {
            replaceEntries(namesValue, namesEntries);
            catalogEntries.Names = namesValue;
        }
        else {
            catalogEntries.Names = dict(namesEntries);
        }
    }
    associatedFiles = uniquePdfValues(associatedFiles);
    if (associatedFiles.length === 0) {
        delete catalogEntries.AF;
    }
    else if (isPdfRef(associatedFilesValue)) {
        addObject(associatedFilesValue, associatedFiles);
        catalogEntries.AF = associatedFilesValue;
    }
    else {
        catalogEntries.AF = associatedFiles;
    }
    replaceEntries(catalogRef, catalogEntries);
}
