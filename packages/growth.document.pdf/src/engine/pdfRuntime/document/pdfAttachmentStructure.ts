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
import { omitUndefined, optionalField, isList } from '@mokrew/contracts/field-values';
import type { PdfEnvironment } from '../pdfTypes.js';
import type { PdfDictValue, PdfValue } from '@mokrew/document/pdf/syntax/pdfValues';
import type { PdfDocumentModel } from './pdfDocumentModel.js';
import { resolvePdfValue, pdfDictValue, pdfNameValue, pdfNumericValue } from '@mokrew/document/pdf/syntax/pdfValueAccessors';
import { type PdfStreamValue, isPdfDict, isPdfRef, isPdfStream } from '@mokrew/document/pdf/syntax/pdfValues';
import { decodePdfEmbeddedStreamData } from '../filters/pdfEmbeddedStreamData.js';
import { effectivePdfVersion } from '@mokrew/document/pdf/document/pdfVersion';
import { pdfThumbnailSource, readPdfThumbnail } from './pdfAuthoredThumbnail.js';
import { readPdfAttachmentCollection } from './pdfAttachmentCollection.js';
import { collectPdfNameTree, pdfStructureFirstStreamEntry, pdfStructureRefKey, pdfStructureResolvedArray, pdfStructureResolvedDict, pdfStructureResolvedValue, pdfStructureStringValue, } from './pdfDocumentStructureHelpers.js';

export const PDF_AF_RELATIONSHIPS = Object.freeze([
    'Source', 'Data', 'Alternative', 'Supplement', 'EncryptedPayload', 'FormData', 'Schema', 'Unspecified',
]);

type FileLookup = Pick<PdfDocumentModel, 'objects'>;
type AttachmentClaim = {
    scope: 'document' | 'page' | 'object';
    ownerRef?: string;
    ownerPath?: string;
    ownerType?: string;
    ownerSubtype?: string;
    pageNumber?: number;
};
type AttachmentSource = {
    name?: string;
    value: PdfValue | undefined;
    claims?: AttachmentClaim[];
    associatedValue?: PdfValue;
};
type AttachmentContext = NonNullable<ReturnType<typeof createAttachmentContext>>;
const attachmentContexts = new WeakMap<PdfDocumentModel, AttachmentContext[]>();
const attachmentVariants = ['UF', 'F', 'DOS', 'Mac', 'Unix'];

function readAttachmentCompanions(document: FileLookup, fileSpec: PdfDictValue, embedded: ReturnType<typeof pdfStructureFirstStreamEntry>, params: PdfDictValue | null) {
    const related = pdfStructureResolvedDict(document, fileSpec.entries.RF);
    const relatedFiles: { filename:string; variant:string; suffix:string; contentType?:string }[] = [];
    const streams: { filename: string; suffix: string; contentType: string | undefined; stream: PdfStreamValue; }[] = [];
    for (const key of attachmentVariants) {
        const array = pdfStructureResolvedArray(document, related?.entries[key]);
        if (array.length % 2 !== 0) continue;
        for (let index = 0; index < array.length; index += 2) {
            const filename = pdfStructureStringValue(array[index]);
            const stream = isPdfRef(array[index + 1]) ? resolvePdfValue(document.objects, array[index + 1]) : undefined;
            if (!filename || !isPdfStream(stream)) continue;
            const suffix = `related:${key}:${index / 2}`;
            const contentType = pdfNameValue(stream.dict.entries.Subtype) ?? undefined;
            relatedFiles.push({ filename, variant: key, suffix, ...(contentType !== undefined && { contentType }) });
            streams.push({ filename, suffix, contentType, stream });
        }
    }

    const mac = pdfStructureResolvedDict(document, params?.entries.Mac);
    const macParams = mac?.entries;
    const fourCC = (key: string) => {
        const value = pdfNumericValue(macParams?.[key]);
        return typeof value === 'number' && Number.isInteger(value) && value >= -0x80000000 && value <= 0xffffffff ? value : undefined;
    };
    const fork = isPdfRef(macParams?.ResFork) ? resolvePdfValue(document.objects, macParams.ResFork) : undefined;
    const resourceFork = isPdfStream(fork) ? {
        filename: pdfStructureStringValue(fileSpec.entries.Mac)
            ?? (embedded ? pdfStructureStringValue(fileSpec.entries[embedded.key]) : undefined) ?? 'attachment',
        suffix: 'mac-resource-fork',
        contentType: 'application/octet-stream',
        stream: fork,
    } : undefined;
    if (resourceFork) streams.push(resourceFork);
    return {
        relatedFiles,
        macintosh: mac ? { subtype: fourCC('Subtype'), creator: fourCC('Creator'), resourceFork } : undefined,
        companionStreams: streams,
    };
}

function listAssociatedFiles(document: PdfDocumentModel) {
    const catalogRef = document.trailer.entries.Root;
    const roots = new Map<string | PdfDictValue | null, {value: PdfValue; claims: AttachmentClaim[]}>();
    const pageNumbers = new Map(document.getPages().map((page) => [pdfStructureRefKey(page.pageRef), page.pageNumber]));
    const visited = new Set<string>();
    const pending: { value: PdfValue; path: string; ref?: string }[] = [{ value: catalogRef ?? document.catalog, path: 'Catalog' }];
    let inspected = 0;
    while (pending.length && inspected++ < 1_000_000) {
        const item=pending.pop();
        if (!item) break;
        const { value, path, ref } = item;
        const selfRef = isPdfRef(value) ? pdfStructureRefKey(value) : undefined;
        if (selfRef && visited.has(selfRef)) continue;
        if (selfRef) visited.add(selfRef);
        const resolved = pdfStructureResolvedValue(document, value);
        if (resolved === null || resolved === undefined) continue;
        const ownerRef = selfRef ?? ref;
        const ownerPath = selfRef ? '' : path;
        if (isList(resolved)) {
            resolved.forEach((item, index) => {
                if (item && typeof item === 'object') pending.push({ value:item, path:ownerPath + '[' + index + ']', ...optionalField('ref', ownerRef) });
            });
            continue;
        }
        const dict = isPdfStream(resolved) ? resolved.dict : resolved;
        if (!isPdfDict(dict)) continue;
        const type = pdfNameValue(dict.entries.Type);
        const subtype = pdfNameValue(dict.entries.Subtype);
        const scope = dict === document.catalog ? 'document' : type === 'Page' ? 'page' : 'object';
        for (const value of pdfStructureResolvedArray(document,dict.entries.AF)) {
            const file = pdfStructureResolvedDict(document,value);
            if (!file) continue;
            const key = isPdfRef(value) ? pdfStructureRefKey(value) : file;
            const record = roots.get(key) ?? { value, claims: new Array<AttachmentClaim>() };
            record.claims.push({
                scope, ...(ownerRef !== undefined && { ownerRef }), ...(ownerPath && scope !== 'document' ? { ownerPath } : {}),
                ...(type ? { ownerType:type } : {}), ...(subtype ? { ownerSubtype:subtype } : {}),
                ...(scope === 'page' && ownerRef && pageNumbers.has(ownerRef) ? { ...optionalField('pageNumber', pageNumbers.get(ownerRef)) } : {}),
            });
            roots.set(key,record);
        }
        for (const [key, child] of Object.entries(dict.entries)) {
            if (child && typeof child === 'object') pending.push({value:child, path:ownerPath + '/' + key, ...optionalField('ref', ownerRef)});
        }
    }
    return roots;
}

function createAttachmentContext(document: FileLookup, { name, value, claims = [], associatedValue }: AttachmentSource) {
    const fileSpecRef = isPdfRef(value) ? value : null;
    const fileSpec = pdfStructureResolvedDict(document, value);
    if (!fileSpec) return null;
    const ef = pdfStructureResolvedDict(document, fileSpec.entries.EF);
    const embedded = pdfStructureFirstStreamEntry(document, ef);
    const params = embedded ? pdfStructureResolvedDict(document, embedded.stream.dict.entries.Params) : null;
    const size = pdfNumericValue(params?.entries.Size) ?? embedded?.stream.data.byteLength;
    const filename = pdfStructureStringValue(pdfStructureResolvedValue(document,fileSpec.entries.UF))
        ?? pdfStructureStringValue(pdfStructureResolvedValue(document,fileSpec.entries.F))
        ?? name;
    const identity = pdfStructureRefKey(fileSpecRef) ?? name ?? filename ?? 'associated-file';
    const relationship = claims.length || associatedValue !== undefined
        ? pdfNameValue(pdfStructureResolvedValue(document,fileSpec.entries.AFRelationship)) ?? 'Unspecified'
        : undefined;
    const payload = relationship === 'EncryptedPayload' ? pdfStructureResolvedDict(document,fileSpec.entries.EP) : undefined;
    const payloadSubtype = pdfNameValue(pdfStructureResolvedValue(document,payload?.entries.Subtype));
    const encryptedPayload = payloadSubtype ? {
        subtype:payloadSubtype, version:pdfNameValue(pdfStructureResolvedValue(document,payload?.entries.Version)) ?? undefined,
    } : undefined;
    const id = `embedded-file:${identity}:${embedded?.key ?? 'F'}`;
    return {
        id,
        resourceId: id,
        filename: filename ?? identity,
        description: pdfStructureStringValue(pdfStructureResolvedValue(document,fileSpec.entries.Desc)),
        contentType: embedded ? pdfNameValue(embedded.stream.dict.entries.Subtype) ?? undefined : undefined,
        size,
        ...(name === undefined ? {} : { nameTreeKey: name, nameTreeValue: value }),
        ...(associatedValue === undefined ? {} : { associatedValue }),
        ...(relationship === undefined ? {} : { association: relationship, associations: claims }),
        ...(encryptedPayload ? { encryptedPayload } : {}),
        fileSpec,
        fileSpecRef,
        embedded,
        ...readAttachmentCompanions(document, fileSpec, embedded, params),
    };
}

export function collectPdfAttachmentContexts(document: PdfDocumentModel) {
    const cached = attachmentContexts.get(document);
    if (cached) return cached;
    const names = pdfStructureResolvedDict(document, document.catalog.entries.Names);
    const embeddedFiles = names ? pdfDictValue(document.objects, names, 'EmbeddedFiles') : undefined;
    const associatedFiles = pdfStructureResolvedArray(document, document.catalog.entries.AF);
    const byIdentity = listAssociatedFiles(document);
    const attachmentIdentity = (value: PdfValue) => isPdfRef(value) ? pdfStructureRefKey(value) : pdfStructureResolvedDict(document, value);
    const contexts: AttachmentContext[] = [];
    const seen = new Set<string | PdfDictValue | null>();
    for (const { name, value } of collectPdfNameTree(document, embeddedFiles).entries) {
        const identity = attachmentIdentity(value);
        const claims = byIdentity.get(identity)?.claims;
        const associatedValue = associatedFiles.find(candidate => attachmentIdentity(candidate) === identity);
        const context = createAttachmentContext(document, omitUndefined({ name, value, associatedValue, claims }));
        if (context) contexts.push(context);
        seen.add(identity);
    }
    for (const [identity, { value, claims }] of byIdentity) {
        if (seen.has(identity)) continue;
        const associatedValue = associatedFiles.find(candidate => attachmentIdentity(candidate) === identity);
        const context = createAttachmentContext(document, { value, ...optionalField('associatedValue', associatedValue), claims });
        if (context) contexts.push(context);
    }
    attachmentContexts.set(document, contexts);
    return contexts;
}

export function collectPdfFileAttachmentAnnotationContexts(document: PdfDocumentModel) {
    const contexts: (AttachmentContext & { annotationId:string; pageNumber:number })[] = [];
    for (const page of document.getPages()) {
        const annotations = pdfStructureResolvedArray(document, page.dict.entries.Annots);
        for (let index = 0; index < annotations.length; index += 1) {
            const annotationValue = annotations[index];
            const annotation = pdfStructureResolvedDict(document, annotationValue);
            if (!annotation || pdfNameValue(annotation.entries.Subtype) !== 'FileAttachment') continue;
            const annotationId = `annot:${pdfStructureRefKey(isPdfRef(annotationValue) ? annotationValue : null) ?? index + 1}`;
            const context = createAttachmentContext(document, { value: annotation.entries.FS });
            if (!context?.embedded) continue;
            contexts.push({
                ...context,
                id: `file-attachment:${annotationId}:${context.embedded.key}`,
                resourceId: `file-attachment:${annotationId}:${context.embedded.key}`,
                annotationId,
                pageNumber: page.pageNumber,
            });
        }
    }
    return contexts;
}

export function extractPdfFileAttachmentAnnotation(document: PdfDocumentModel, fileSpecValue: PdfValue | undefined, annotationId: string) {
    const context = createAttachmentContext(document, { value: fileSpecValue });
    if (!context?.embedded) return undefined;
    const resourceId = `file-attachment:${annotationId}:${context.embedded.key}`;
    return {
        resourceId,
        filename: context.filename,
        description: context.description,
        contentType: context.contentType,
        size: context.size,
    };
}
export function readPdfFileAttachmentBytes(document: FileLookup, fileSpecValue: PdfValue | undefined) {
    const context = createAttachmentContext(document, { value: fileSpecValue });
    if (!context?.embedded) return undefined;
    const { stream } = context.embedded;
    return { filename: context.filename, ...optionalField('contentType', context.contentType), bytes: Buffer.from(decodePdfEmbeddedStreamData(document.objects, stream)) };
}
export function extractPdfAttachments(document: PdfDocumentModel) {
    const inCollection=Boolean(pdfStructureResolvedDict(document,document.catalog.entries.Collection)?.entries.Folders);
    return collectPdfAttachmentContexts(document).map(({ id, resourceId, filename, description, contentType, size, association, associations, encryptedPayload, nameTreeKey, relatedFiles, macintosh, fileSpec, fileSpecRef, embedded }) => {
        const prefix=inCollection ? /^<(\d+)>/u.exec(pdfStructureStringValue(nameTreeKey) ?? '') : undefined;
        const folderId=prefix ? Number(prefix[1]) : undefined;
        const thumbnail = Number(effectivePdfVersion(document)) >= 2 && isPdfRef(fileSpec.entries.Thumb)
            && pdfThumbnailSource(document,fileSpec.entries.Thumb,true);
        const collectionFields = readPdfAttachmentCollection(document,fileSpec.entries.CI,nameTreeKey!==undefined);
        return {id,resourceId,filename,description,contentType,size,
            ...(thumbnail ? { thumbnailResourceId: 'attachment-thumbnail:'+id } : {}),
            ...(fileSpecRef && embedded && Number(effectivePdfVersion(document)) >= 2 ? {canEditThumbnail:true} : {}),
            ...(collectionFields.length ? { collectionFields } : {}),
            ...(Number.isSafeInteger(folderId) ? {collectionFolderId:folderId} : {}),
            ...(association === undefined ? {} : {association,associations}),
            ...(encryptedPayload ? {encryptedPayload} : {}),
            ...(relatedFiles.length ? { relatedFiles: relatedFiles.map(({ suffix, ...file }) => ({
                ...file, resourceId: `${id}:${suffix}`,
            })) } : {}),
            ...(macintosh ? { macintosh: {
                subtype: macintosh.subtype,
                creator: macintosh.creator,
                ...(macintosh.resourceFork ? { resourceForkId: `${id}:${macintosh.resourceFork.suffix}` } : {}),
            } } : {}),
        };
    });
}
export function readPdfAttachmentThumbnail(document: PdfDocumentModel, resourceId: string, environmentBonds: PdfEnvironment | undefined) {
    if (Number(effectivePdfVersion(document)) < 2) return undefined;
    const attachment = collectPdfAttachmentContexts(document).find(({ id }: { id: string }) => 'attachment-thumbnail:'+id === resourceId);
    const source = attachment?.fileSpec.entries.Thumb;
    return isPdfRef(source)
        ? readPdfThumbnail(document,source,environmentBonds,undefined,true) : undefined;
}

export function readPdfAttachmentResource(document: PdfDocumentModel, resourceId: string, filePath = '') {
    const attachments = [...collectPdfAttachmentContexts(document), ...collectPdfFileAttachmentAnnotationContexts(document)];
    const attachment = attachments.find(({ id }) => id === resourceId);
    const resource = attachment?.embedded ? { ...attachment, stream: attachment.embedded.stream }
        : attachments.flatMap(context => context.companionStreams.map(companion => ({ ...context, ...companion })))
            .find(({ id, suffix }) => `${id}:${suffix}` === resourceId);
    if (!resource) {
        throw new Error(`PDF attachment resource was not found: ${resourceId}`);
    }
    const bytes = Buffer.from(decodePdfEmbeddedStreamData(document.objects, resource.stream));
    return Object.freeze({
        bytes,
        mimeType: resource.contentType ?? 'application/octet-stream',
        source: Object.freeze({
            kind: 'annotationId' in resource && resource.annotationId ? 'pdf-file-attachment-annotation-resource' : 'pdf-attachment-resource',
            pdfFilePath: filePath,
            resourceId,
            filename: resource.filename,
            ...('annotationId' in resource && 'pageNumber' in resource && resource.annotationId ? { annotationId: resource.annotationId, pageNumber: resource.pageNumber } : {}),
        }),
    });
}
