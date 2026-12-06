// @ts-nocheck
// Ported from Echo Ink Studio echoink.growth.document.pdf/src/pdfRuntime/document/pdfDocumentModel.mjs
import { isPdfDict, isPdfName, isPdfRef, objectKey, } from '../syntax/pdfValues.js';
import { PdfObjectParser } from '../syntax/objectParser/pdfObjectParser.js';
import { decodePdfEmbeddedStreamData } from '../filters/pdfEmbeddedStreamData.js';
import { effectivePdfVersion, parsePdfDocumentHeader } from './pdfDocumentHeader.js';
import { recoverPdfPageTree } from './pdfPageTree.js';
import { decryptPdfObjects, findPdfCatalog, indexPdfObjectReferences, parsePdfObjectGraphFromXref, } from './pdfObjectGraph.js';
import { expandPdfObjectStreams } from './pdfObjectStreams.js';
import { createPdfSecurityContext } from './pdfSecurity.js';
import { pdfSignatureCoverage } from './pdfSignatureCoverage.js';
import { parsePdfCrossReference, } from './pdfXref.js';
import { inheritPdfDocumentContentStreams } from './pdfDocumentContentAst.js';
export { createPdfIncrementalUpdate } from './pdfIncrementalUpdate.js';
export class PdfDocumentModel {
    originalBytes;
    header;
    xref;
    trailer;
    objects;
    objectSources;
    objectReferences;
    security;
    catalog;
    pageTree;
    sourcePageTreeRepairs;
    constructor(buffer, options = {}) {
        this.originalBytes = buffer;
        this.header = parsePdfDocumentHeader(buffer);
        this.xref = parsePdfCrossReference(buffer, options);
        this.trailer = this.xref.trailer;
        if (this.xref.sections.length === 0 || this.xref.entries.size === 0) {
            throw new Error('PDF cross-reference section was not found');
        }
        const objectGraph = parsePdfObjectGraphFromXref(buffer, this.xref);
        this.objects = objectGraph.objects;
        this.objectSources = objectGraph.objectSources;
        const securityContext = createPdfSecurityContext(this.objects, this.trailer, {
            ...options, originalBytes:buffer, attachedMacCoverage: reference => {
                const key = reference?.replace(':', ' ');
                const signature = this.objects.get(key)?.value;
                if (!isPdfDict(signature) || !isPdfName(signature.entries.Type) || signature.entries.Type.value !== 'Sig') return;
                return pdfSignatureCoverage(this, key, signature.entries.ByteRange);
            },
        });
        this.security = securityContext.snapshot;
        try { decryptPdfObjects(this.objects, securityContext.decryptValue, securityContext.encryptObjectKey); }
        finally { securityContext.close?.(); }
        const locked = this.security.encrypted && this.security.decryption.status !== 'authenticated';
        if (!locked) expandPdfObjectStreams(this.objects, this.xref, this.objectSources);
        const root = this.trailer.entries.Root;
        const rootEntry = isPdfRef(root) ? this.xref.entries.get(objectKey(root.objectNumber,root.generationNumber)) : undefined;
        this.catalog = locked && rootEntry?.kind === 'compressed' ? {kind:'dict',entries:{}} : findPdfCatalog(this.objects, this.trailer);
        if (this.xref.sections.some(section => section.externalFile !== undefined) && !/^1\.[5-7]$/u.test(effectivePdfVersion(this))) {
            throw new Error('External cross-reference streams require an effective PDF version from 1.5 to 1.7');
        }
        this.objectReferences = indexPdfObjectReferences(this.objects, this.trailer);
    }
    resolve(value, depth = 0) {
        if (depth > 40) {
            return value;
        }
        if (isPdfRef(value)) {
            const object = this.objects.get(objectKey(value.objectNumber, value.generationNumber));
            return object ? this.resolve(object.value, depth + 1) : null;
        }
        return value;
    }
    inspectObjectSyntax(key) {
        const source = this.objectSources.get(key.replace(':', ' '));
        if (!source?.syntaxSpan) return undefined;
        const { syntaxSpan, valueSpan } = source;
        let bytes = this.originalBytes;
        let space = 'file';
        let objectStreamRef;
        if (source.kind === 'compressed') {
            const objStreamKey = objectKey(source.objectStreamNumber, source.objectStreamGenerationNumber);
            const stream = this.objects.get(objStreamKey).value;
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
export function parsePdfDocumentModel(buffer, options = {}) {
    return new PdfDocumentModel(buffer, options);
}

export function applyPdfMutationToDocumentModel(model, mutation, { retainContentLineage = true } = {}) {
    const next = Object.create(PdfDocumentModel.prototype);
    next.originalBytes = model.originalBytes;
    next.header = model.header;
    next.xref = model.xref;
    next.objects = new Map(model.objects);
    next.objectSources = new Map(model.objectSources);
    for (const object of mutation.objects ?? []) {
        next.objects.set(objectKey(object.ref.objectNumber, object.ref.generationNumber), {
            objectNumber: object.ref.objectNumber,
            generationNumber: object.ref.generationNumber,
            value: object.value,
        });
    }
    next.trailer = {
        ...model.trailer,
        entries: { ...model.trailer.entries, ...(mutation.trailerEntries ?? {}) },
    };
    next.security = model.security;
    next.catalog = findPdfCatalog(next.objects, next.trailer);
    next.sourcePageTreeRepairs = model.sourcePageTreeRepairs;
    next.objectReferences = indexPdfObjectReferences(next.objects, next.trailer);
    if (retainContentLineage) inheritPdfDocumentContentStreams(model, next, mutation);
    return next;
}
