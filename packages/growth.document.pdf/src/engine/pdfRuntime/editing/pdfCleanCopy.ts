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
import { isList } from '@mokrew/contracts/field-values';
import type { PdfDictValue, PdfValue, PdfStreamValue } from '@mokrew/document/pdf/syntax/pdfValues';
import type { PdfDocumentModel } from '../document/pdfDocumentModel.js';
import { cleanPolicy, cleanScopes, inspectCleanScope, stripHiddenSections } from './pdfCleanScope.js';
import { parsePdfDocumentAst } from '../document/pdfDocumentAst.js';
import { inspectReachablePdfValues, omitPdfValue, type PdfRewriteFilter } from '../document/pdfFullRewrite.js';
import { createPdfDocumentAst, PDF_DOCUMENT_AST_KIND } from '../document/pdfDocumentAst.js';
import { compilePdfFullCopy } from '../document/pdfDocumentCompiler.js';
import { collectPdfNameTree, pdfStructureStringValue } from '../document/pdfDocumentStructureHelpers.js';
import { pdfNameValue } from '@mokrew/document/pdf/syntax/pdfValueAccessors';
import { isPdfDict, isPdfStream } from '@mokrew/document/pdf/syntax/pdfValues';
import { countPdfSignatures } from './pdfSignatureEditingPolicy.js';
import { encodeFormValue } from './pdfTextAppearanceEditing.js';

type Source = PdfDocumentModel | ReturnType<typeof createPdfDocumentAst>;
type Scope = typeof cleanScopes[number];
interface AttachmentGroup {
    id: string;
    streams: Set<PdfStreamValue>;
    files: Set<PdfDictValue>;
    names: string[];
}
export interface PdfCleanCopyRequest {
    scopes?: readonly string[];
    metadataKeys?: readonly string[];
    attachmentIds?: readonly string[];
    xmp?: boolean;
}
function isAst(source: Source): source is ReturnType<typeof createPdfDocumentAst> {
    return 'kind' in source && source.kind === PDF_DOCUMENT_AST_KIND;
}

function inspection(model: PdfDocumentModel) {
    const values = inspectReachablePdfValues(model);
    const payloadFiles = new Map<PdfStreamValue, PdfDictValue[]>();
    const filePayloads = new Map<PdfDictValue, PdfStreamValue[]>();
    const payloads = new Set(values.filter(isPdfStream).filter(value => pdfNameValue(value.dict.entries.Type) === 'EmbeddedFile'));
    for (const file of values) {
        if (!isPdfDict(file)) continue;
        const dictionary = model.resolve(file.entries.EF);
        if (!isPdfDict(dictionary)) continue;
        const streams = [...new Set(Object.values(dictionary.entries).map(value => model.resolve(value)).filter(isPdfStream))];
        if (!streams.length) continue;
        filePayloads.set(file, streams);
        for (const stream of streams) {
            payloads.add(stream);
            const files = payloadFiles.get(stream) ?? [];
            files.push(file);
            payloadFiles.set(stream, files);
        }
    }
    const groups: AttachmentGroup[] = [];
    const seen = new Set<PdfStreamValue>();
    for (const stream of payloads) {
        if (seen.has(stream)) continue;
        const group: AttachmentGroup = { id:'embedded-' + (groups.length+1), streams:new Set<PdfStreamValue>(), files:new Set<PdfDictValue>(), names:[] };
        const queue = [stream];
        while (queue.length) {
            const current = queue.pop();
            if (!current || seen.has(current)) continue;
            seen.add(current);
            group.streams.add(current);
            for (const file of payloadFiles.get(current) ?? []) {
                if (group.files.has(file)) continue;
                group.files.add(file);
                const filename = pdfStructureStringValue(model.resolve(file.entries.UF ?? file.entries.F));
                if (filename && !group.names.includes(filename)) group.names.push(filename);
                for (const sibling of filePayloads.get(file) ?? []) queue.push(sibling);
            }
        }
        groups.push(group);
    }
    const info = model.resolve(model.trailer.entries.Info);
    const xmp = model.resolve(model.catalog.entries.Metadata);
    return { values, groups, info:isPdfDict(info) ? info : undefined, xmp:isPdfStream(xmp) ? xmp : undefined };
}

function assertCanRewrite(model: PdfDocumentModel) {
    if (model.security.encrypted) throw new Error('Encrypted PDF copies require a writable security policy');
    if (countPdfSignatures(model)) throw new Error('A PDF full rewrite invalidates existing signatures');
}

export function pdfCleanCopyOptions(source: Source) {
    const model = isAst(source) ? source.model : source;
    if (model.security.encrypted) throw new Error('Encrypted PDF copies require a writable security policy');
    if (countPdfSignatures(model)) return {
        signatureImpact:'invalidated', metadataKeys:[], attachments:[], xmp:false, revisions:model.xref.revisions.length,
    };
    const { groups, info, xmp, values } = inspection(model);
    return {
        scopes:inspectCleanScope(model,values).counts,
        metadataKeys:Object.keys(info?.entries ?? {}).sort(), xmp:Boolean(xmp), revisions:model.xref.revisions.length,
        attachments:groups.map(({ id, names, streams }) => ({ id, names, streams:streams.size })),
    };
}

function selectedStrings<K extends string>(value: readonly string[] | undefined, known: ReadonlySet<K>, message: string) {
    const selected = new Set<K>();
    if (value === undefined) return selected;
    if (!isList(value)) throw new RangeError(message);
    const allowed: ReadonlySet<string> = known;
    const isAllowed = (key: unknown): key is K => typeof key === 'string' && allowed.has(key);
    for (const key of value) {
        if (!isAllowed(key) || selected.has(key)) throw new RangeError(message);
        selected.add(key);
    }
    return selected;
}

export function createPdfCleanCopy(source: Source, request: PdfCleanCopyRequest) {
    const ast = isAst(source) ? source : createPdfDocumentAst(source, { repairPageTree:false });
    assertCanRewrite(ast.model);
    const selected=selectedStrings(request.scopes,new Set(cleanScopes),'The PDF cleanup scope is stale');
    const candidate=selected.has('hiddenLayers') ? stripHiddenSections(ast) : ast;
    const result=compilePdfFullCopy(candidate, model => planCleanCopy(model, request, selected));
    const copy=parsePdfDocumentAst(result.bytes,{strictPageTree:true});
    const after=pdfCleanCopyOptions(copy);
    const audit=result.coverage;
    if(after.revisions!==1 || copy.model.objectReferences.unresolved.length ||
        after.metadataKeys.some(key=>request.metadataKeys?.includes(key)) || request.xmp && after.xmp ||
        after.attachments.length!==audit.remainingAttachments ||
        [...selected].some(scope=>after.scopes?.[scope]!==0))
        throw new Error('副本重开检查未通过，无法确认清理结果。');
    return {...result,coverage:{...audit,verified:true,remaining:after.scopes}};
}

function planCleanCopy(model: PdfDocumentModel, request: PdfCleanCopyRequest, selected: Set<Scope>) {
    const { values, groups, info, xmp } = inspection(model);
    const keys = selectedStrings(request.metadataKeys, new Set(Object.keys(info?.entries ?? {})), 'The PDF metadata selection is stale');
    const chosen = selectedStrings(request.attachmentIds, new Set(groups.map(group => group.id)), 'The PDF attachment selection is stale');
    if (request.xmp !== undefined && (typeof request.xmp !== 'boolean' || request.xmp && !xmp)) throw new RangeError('The PDF XMP selection is stale');
    const removed = new Set<PdfValue | undefined>();
    for (const group of groups) if (chosen.has(group.id)) {
        for (const file of group.files) removed.add(file);
        for (const stream of group.streams) removed.add(stream);
    }
    if (request.xmp) removed.add(xmp);
    if (chosen.size) {
        for (const value of values) if (isPdfDict(value) && pdfNameValue(value.entries.Subtype) === 'FileAttachment'
            && removed.has(model.resolve(value.entries.FS))) removed.add(value);
        for (const value of values) if (isPdfDict(value) && pdfNameValue(value.entries.Subtype) === 'Popup'
            && removed.has(model.resolve(value.entries.Parent))) removed.add(value);
    }
    const names = model.resolve(model.catalog.entries.Names);
    const embeddedValue = isPdfDict(names) ? names.entries.EmbeddedFiles : undefined;
    const embeddedTree = chosen.size ? model.resolve(embeddedValue) : undefined;
    const entries = embeddedTree ? collectPdfNameTree(model, embeddedValue).entries : [];
    const removedNames = new Set(entries.filter(({ value }) => removed.has(model.resolve(value))).map(({ name }) => name));
    if (chosen.size) {
        for (const value of values) {
            if (!isPdfDict(value)) continue;
            const action = pdfNameValue(model.resolve(value.entries.S));
            if (['GoToE','GoToR','Launch','SubmitForm','ImportData'].includes(action ?? '') && removed.has(model.resolve(value.entries.F))) {
                removed.add(value);
                continue;
            }
            if (action !== 'GoToE' || value.entries.F !== undefined) continue;
            const target = model.resolve(value.entries.T);
            if (isPdfDict(target) && pdfNameValue(model.resolve(target.entries.R)) === 'C'
                && removedNames.has(pdfStructureStringValue(model.resolve(target.entries.N)) ?? '')) removed.add(value);
        }
    }
    const remainingNames = entries.filter(({ value }) => !removed.has(model.resolve(value)))
        .sort((first, second) => Buffer.compare(Buffer.from(encodeFormValue(first.name),'latin1'), Buffer.from(encodeFormValue(second.name),'latin1')))
        .flatMap(({ name, value }) => [encodeFormValue(name),value]);
    const newInfo = info && keys.size ? Object.fromEntries(Object.entries(info.entries).filter(([key]) => !keys.has(key))) : undefined;
    const policy=cleanPolicy(model,values,selected,removed);
    const filter: PdfRewriteFilter = value => {
        if (removed.has(value)) return omitPdfValue;
        if (value === embeddedTree && embeddedTree) {
            return remainingNames.length ? { kind:'dict', entries:{ Names:remainingNames } } : omitPdfValue;
        }
        if (value === info && newInfo !== undefined) return Object.keys(newInfo).length ? { kind:'dict', entries:newInfo } : omitPdfValue;
        return policy.project(value);
    };
    const metadataCount=Object.keys(info?.entries??{}).length+Number(Boolean(xmp));
    const metadataRemoved=keys.size+Number(Boolean(request.xmp));
    const form=model.resolve(model.catalog.entries.AcroForm);
    const coverage={
        kind:'document-cleanup',checked:['history','metadata','embeddedFiles','attachmentReferences',...cleanScopes],
        handled:['history',...(metadataRemoved?['metadata']:[]),...(chosen.size?['embeddedFiles','attachmentReferences']:[]),...selected],
        retained:[...(metadataCount>metadataRemoved?['metadata']:[]),...(groups.length>chosen.size?['embeddedFiles','attachmentReferences']:[]),
            ...cleanScopes.filter(name=>!selected.has(name)&&policy.counts[name]>0)],
        uncovered:['page-text-and-images','ocr','non-javascript-actions','private-extensions','external-files','form-options',
            'metadata-outside-info-and-catalog-xmp',...(isPdfDict(form) && form.entries.XFA!==undefined?['xfa']:[])],
        counts:policy.counts,remainingAttachments:groups.length-chosen.size,
    };
    return { filter, report:{ coverage, removedMetadata:keys.size + Number(request.xmp === true),
        removedAttachments:chosen.size, originalRevisions:model.xref.revisions.length } };
}
