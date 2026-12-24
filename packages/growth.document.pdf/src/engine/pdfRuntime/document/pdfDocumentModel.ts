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
import type {
  PdfCrossReference, PdfXrefEntry, PdfDocumentHeader, PdfDocumentParseOptions,
  PdfIndirectObjectSource, PdfObjectReferenceIndex, PdfSecuritySnapshot,
} from '../pdfTypes.js';
import type { PdfDictValue, PdfIndirectObject, PdfRefValue, PdfValue } from '@mokrew/document/pdf/syntax/pdfValues';
import { PdfParseBudget } from '@mokrew/document/pdf/document/pdfParseBudget';
import { pdfNumericValue } from '@mokrew/document/pdf/syntax/pdfValueAccessors';
import { isPdfStream, isPdfDict, isPdfName, isPdfRef, objectKey, } from '@mokrew/document/pdf/syntax/pdfValues';
import { PdfObjectParser } from '@mokrew/document/pdf/syntax/objectParser/pdfObjectParser';
import { decodePdfEmbeddedStreamData } from '../filters/pdfEmbeddedStreamData.js';
import { effectivePdfVersion, parsePdfDocumentHeader } from '@mokrew/document/pdf/document/pdfVersion';
import { recoverPdfPageTree } from '@mokrew/document/pdf/document/pdfPageTree';
import { decryptPdfObjects, findPdfCatalog, indexPdfObjectReferences, parsePdfObjectGraphFromXref, } from '@mokrew/document/pdf/document/pdfObjectGraph';
import { expandPdfObjectStreams } from './pdfObjectStreams.js';
import { createPdfSecurityContext } from './pdfSecurity.js';
import { pdfSignatureCoverage } from './pdfSignatureCoverage.js';
import { parsePdfCrossReference, } from './pdfXref.js';
import { PdfSyntaxError } from '@mokrew/document/pdf/syntax/pdfSyntaxError';
import { inheritPdfDocumentContentStreams } from './pdfDocumentContentAst.js';
// Only the explicit recovery-copy planner may set this key. A normal open
// (including a read-only tool request) always checks every live xref entry.
const isolateZeroOffsets = Symbol('isolate zero-offset xref entries');
export function parsePdfZeroOffsetRecoveryModel(buffer: Buffer<ArrayBuffer>) {
    return new PdfDocumentModel(buffer, {
        [isolateZeroOffsets]: true,
        parseLimits: { inputBytes:64*1024*1024, sections:1, xrefEntries:100000, objects:100000, timeoutMs:15000 },
    });
}

function recoveryGraph(xref: PdfCrossReference) {
    const section = xref.sections[0];
    if (xref.sections.length !== 1 || section?.kind !== 'table' || xref.repairs?.length
        || xref.ending?.incompleteAt !== undefined || xref.trailer.entries.Encrypt !== undefined) {
        throw new Error('零偏移恢复只支持完整、未加密的单次经典交叉引用表。');
    }
    const entries: PdfCrossReference['entries'] = new Map<string, PdfXrefEntry>();
    let isolated = 0;
    for (const [key, entry] of xref.entries) {
        if (entry.kind === 'in-use' && entry.offset === 0) isolated++;
        else entries.set(key, entry);
    }
    if (!isolated) throw new Error('未发现需要隔离的零偏移对象。');
    if (isolated > 256) throw new Error('零偏移对象过多，无法安全恢复。');
    const root = xref.trailer.entries.Root;
    if (!isPdfRef(root) || entries.get(objectKey(root.objectNumber,root.generationNumber))?.kind!=='in-use')
        throw new Error('交叉引用表中的目录对象不可用，已停止恢复。');
    return { ...xref, entries };
}

type ConflictSource = PdfIndirectObjectSource | PdfCrossReference['sections'][number];
type DictionaryConflict = NonNullable<ConflictSource['duplicateKeys']>[number] & {
    owner: string; objectStream?: number;
};
type PageTreeRepair = ReturnType<typeof recoverPdfPageTree>['repairs'][number]['diagnostic'];
type ModelSeed = Pick<PdfDocumentModel, 'originalBytes' | 'header' | 'xref' | 'trailer' | 'objects' |
    'objectSources' | 'security' | 'catalog' | 'objectReferences' | 'dictionaryConflicts'> & { sourcePageTreeRepairs?: PageTreeRepair[] | undefined };

export class PdfDocumentModel {
    originalBytes: Buffer;
    header: PdfDocumentHeader;
    xref: PdfCrossReference;
    trailer: PdfDictValue;
    objects: Map<string, PdfIndirectObject>;
    objectSources: Map<string, PdfIndirectObjectSource>;
    objectReferences: PdfObjectReferenceIndex;
    security: PdfSecuritySnapshot;
    catalog: PdfDictValue;
    pageTree?: ReturnType<typeof recoverPdfPageTree>;
    sourcePageTreeRepairs: PageTreeRepair[] | undefined;
    dictionaryConflicts: DictionaryConflict[] = [];
    constructor(buffer: Buffer | ModelSeed, options: PdfDocumentParseOptions & { [isolateZeroOffsets]?: boolean } = {}) {
        if (!Buffer.isBuffer(buffer)) {
            const original=Object.getOwnPropertyDescriptor(buffer,'originalBytes');
            this.originalBytes=original?.get ? Buffer.alloc(0) : buffer.originalBytes;
            if (original?.get) Object.defineProperty(this,'originalBytes',original);
            this.header=buffer.header;
            this.xref=buffer.xref;
            this.trailer=buffer.trailer;
            this.objects=buffer.objects;
            this.objectSources=buffer.objectSources;
            this.security=buffer.security;
            this.catalog=buffer.catalog;
            this.objectReferences=buffer.objectReferences;
            this.dictionaryConflicts=buffer.dictionaryConflicts;
            this.sourcePageTreeRepairs=buffer.sourcePageTreeRepairs;
            return;
        }
        const budget = options.parseBudget ?? new PdfParseBudget(buffer.byteLength, options);
        this.originalBytes = buffer;
        this.header = parsePdfDocumentHeader(buffer);
        this.xref = parsePdfCrossReference(buffer, {...options,parseBudget:budget});
        this.trailer = this.xref.trailer;
        if (this.xref.sections.length === 0 || this.xref.entries.size === 0) {
            throw new Error('PDF cross-reference section was not found');
        }
        // Preserve original declarations for diagnostics. Never pass quarantined
        // offsets to the object reader or its indirect Length resolver.
        const graph = options[isolateZeroOffsets] ? recoveryGraph(this.xref) : this.xref;
        const objectGraph = parsePdfObjectGraphFromXref(buffer, graph, budget);
        budget.check('security','trailer');
        this.objects = objectGraph.objects;
        this.objectSources = objectGraph.objectSources;
        const securityContext = createPdfSecurityContext(this.objects, this.trailer, {
            ...options, originalBytes:buffer, attachedMacCoverage: reference => {
                if (reference===undefined) return;
                const key = reference.replace(':', ' ');
                const signature = this.objects.get(key)?.value;
                if (!isPdfDict(signature) || !isPdfName(signature.entries.Type) || signature.entries.Type.value !== 'Sig') return;
                return pdfSignatureCoverage(this, key, signature.entries.ByteRange);
            },
        });
        this.security = securityContext.snapshot;
        try { if (securityContext.decryptValue) decryptPdfObjects(this.objects, securityContext.decryptValue, securityContext.encryptObjectKey); }
        finally { securityContext.close?.(); }
        const locked = this.security.encrypted && this.security.decryption.status !== 'authenticated';
        if (!locked) {
            expandPdfObjectStreams(this.objects, this.xref, this.objectSources, budget);
            for (const [key,{value}] of this.objects) {
                if (!isPdfStream(value)) continue;
                const entries = value.dict.entries;
                const subtype = this.resolve(entries.Subtype);
                if (!isPdfName(subtype) || subtype.value !== 'Image') continue;
                const width = pdfNumericValue(this.resolve(entries.Width));
                const height = pdfNumericValue(this.resolve(entries.Height));
                if (width!==null && height!==null && width>0 && height>0) budget.add('imagePixels',width*height,'image',key+' R');
            }
        }
        budget.check('references','trailer');
        const root = this.trailer.entries.Root;
        // Preserve otherwise ambiguous keys on read-only opens. Compressed
        // offsets are in the decoded object stream, not file coordinates.
        const recordConflicts = (source: ConflictSource, owner: string) => {
            for (const duplicate of source.duplicateKeys ?? []) {
                const issue = {...duplicate,owner,
                    ...(source.kind==='compressed' ? {objectStream:source.objectStreamNumber} : {})};
                if (options.strictSyntax) {
                    const failure = new PdfSyntaxError('Repeated PDF dictionary key in '+owner+
                        ' (first occurrence at '+issue.firstOffset+')',issue.offset,'duplicate-key');
                    throw Object.assign(failure,{detail:issue});
                }
                this.dictionaryConflicts.push(issue);
            }
        };
        for (const section of this.xref.sections) if (section.duplicateKeys) recordConflicts(section,'trailer');
        for (const [key,source] of this.objectSources) if (source.duplicateKeys && (source.kind==='compressed' || source.sectionStartOffset !== source.offset)) {
            recordConflicts(source,key);
        }
        const rootEntry = isPdfRef(root) ? this.xref.entries.get(objectKey(root.objectNumber,root.generationNumber)) : undefined;
        this.catalog = locked && rootEntry?.kind === 'compressed' ? {kind:'dict' as const,entries:{}} : findPdfCatalog(this.objects, this.trailer);
        if (this.xref.sections.some(section => section.externalFile !== undefined) && !/^1\.[5-7]$/u.test(effectivePdfVersion(this) ?? '')) {
            throw new Error('External cross-reference streams require an effective PDF version from 1.5 to 1.7');
        }
        this.objectReferences = indexPdfObjectReferences(this.objects, this.trailer);
    }
    resolve(value: PdfValue, depth?: number): PdfValue;
    resolve(value: PdfValue | undefined, depth?: number): PdfValue | undefined;
    resolve(value: unknown, depth?: number): unknown;
    resolve(value: unknown, depth = 0): unknown {
        if (depth > 40) {
            return value;
        }
        if (isPdfRef(value)) {
            const object = this.objects.get(objectKey(value.objectNumber, value.generationNumber));
            return object ? this.resolve(object.value, depth + 1) : null;
        }
        return value;
    }
    inspectObjectSyntax(key: string) {
        const source = this.objectSources.get(key.replace(':', ' '));
        if (!source?.syntaxSpan) return undefined;
        const { syntaxSpan, valueSpan } = source;
        let bytes = this.originalBytes;
        let space = 'file';
        let objectStreamRef: string | undefined;
        if (source.kind === 'compressed') {
            const objStreamKey = objectKey(source.objectStreamNumber, source.objectStreamGenerationNumber);
            const stream = this.objects.get(objStreamKey)?.value;
            if (!isPdfStream(stream)) throw new Error('Missing PDF object stream '+objStreamKey);
            bytes = decodePdfEmbeddedStreamData(this.objects,stream);
            space = 'decoded-object-stream';
            objectStreamRef = objStreamKey.replace(' ', ':');
        }
        const parser = new PdfObjectParser(bytes.subarray(syntaxSpan.startOffset, syntaxSpan.endOffset).toString('latin1'), 0,
            { baseOffset: syntaxSpan.startOffset, trackSource: true });
        parser.readValue();
        parser.eof();
        return { space, valueSpan, objectStreamRef, tokens: parser.sourceLocations() };
    }
    getPageTree() {
        return this.pageTree ??= recoverPdfPageTree(this.objects, this.catalog);
    }
    getPages() {
        return this.getPageTree().pages;
    }
}
// A newly authored document has no input bytes, xref offsets, or earlier revision.
export function createAuthoredPdfModel(objects: Iterable<{ref: PdfRefValue; value: PdfValue}, void, void>, root: PdfRefValue, info?: PdfRefValue) {
    const graph = new Map<string, PdfIndirectObject>();
    let size = 1;
    for (const {ref,value} of objects) {
        if (!isPdfRef(ref) || !Number.isSafeInteger(ref.objectNumber) || ref.objectNumber <= 0
            || ref.generationNumber !== 0) throw new Error('新建 PDF 的对象引用无效');
        const key = objectKey(ref.objectNumber, 0);
        if (graph.has(key)) throw new Error('新建 PDF 存在重复对象');
        graph.set(key, {objectNumber:ref.objectNumber, generationNumber:0, value});
        size = Math.max(size, ref.objectNumber + 1);
    }
    const trailer: PdfDictValue = {kind:'dict', entries:{Root:root,...(info ? {Info:info} : {}),Size:size}};
    const model = new PdfDocumentModel({
        originalBytes:Buffer.alloc(0),header:{version:'1.7'},objects:graph,objectSources:new Map<string, PdfIndirectObjectSource>(),
        trailer,xref:{trailer,entries:new Map<string, PdfXrefEntry>(),sections:[],revisions:[],repairs:[]},
        security:createPdfSecurityContext(graph,trailer).snapshot,
        catalog:findPdfCatalog(graph,trailer),objectReferences:indexPdfObjectReferences(graph,trailer),
        dictionaryConflicts:[],
    });
    if (!model.getPages().length || model.getPageTree().repairs.length) throw new Error('新建 PDF 页树不完整');
    return model;
}

export function parsePdfDocumentModel(buffer: Buffer, options: PdfDocumentParseOptions = {}): PdfDocumentModel {
    return new PdfDocumentModel(buffer, options);
}

export function applyPdfMutationToDocumentModel(model: PdfDocumentModel, mutation: import('./pdfDocumentAst.js').AstMutation, { retainContentLineage = true, shareFrozenIndex = false } = {}) {
    if (shareFrozenIndex && Object.isFrozen(model) && !mutation.objects?.length && !Object.keys(mutation.trailerEntries ?? {}).length) {
        // A content program is stored separately per model. No object, page-tree
        // entry or incoming reference changed. Preserve read-only descriptors.
        const next = new PdfDocumentModel(model);
        Object.defineProperties(next, Object.getOwnPropertyDescriptors(model));
        if (retainContentLineage) inheritPdfDocumentContentStreams(model, next, mutation);
        return next;
    }
    const objects = new Map(model.objects);
    for (const object of mutation.objects ?? []) {
        objects.set(objectKey(object.ref.objectNumber, object.ref.generationNumber), {
            objectNumber: object.ref.objectNumber,
            generationNumber: object.ref.generationNumber,
            value: object.value,
        });
    }
    const trailer = {
        ...model.trailer,
        entries: { ...model.trailer.entries, ...(mutation.trailerEntries ?? {}) },
    };
    const original=Object.getOwnPropertyDescriptor(model,'originalBytes');
    const next = new PdfDocumentModel({
        originalBytes:original?.get ? Buffer.alloc(0) : model.originalBytes,
        header:model.header,xref:model.xref,trailer,objects,objectSources:new Map(model.objectSources),
        security:model.security,catalog:findPdfCatalog(objects,trailer),
        objectReferences:indexPdfObjectReferences(objects,trailer),dictionaryConflicts:model.dictionaryConflicts,
        ...(model.sourcePageTreeRepairs && {sourcePageTreeRepairs: model.sourcePageTreeRepairs}),
    });
    if (original?.get) Object.defineProperty(next,'originalBytes',original);
    if (retainContentLineage) inheritPdfDocumentContentStreams(model, next, mutation);
    return next;
}
