// @ts-nocheck
// Ported from Echo Ink Studio echoink.growth.document.pdf/src/pdfRuntime/document/pdfParsedDocument.mjs
import { analyzePdfDocumentCapabilities, } from './capabilities/pdfCapabilities.js';
import { parsePdfDocumentModel } from './pdfDocumentModel.js';
import { extractPdfDocumentStructure, } from './pdfDocumentStructure.js';
import { effectivePdfVersion } from './pdfDocumentHeader.js';
import { readPdfDocumentContentStreamAst } from './pdfDocumentContentAst.js';
export function createParsedPdfDocument(buffer, options = {}) {
    const document = parsePdfDocumentModel(buffer, options);
    return createParsedPdfDocumentFromModel(document);
}
export function createParsedPdfDocumentFromModel(document) {
    if (!document || typeof document.getPages !== 'function' || !(document.objects instanceof Map)) {
        throw new TypeError('PDF document model is required');
    }
    const pages = document.getPages();
    const version = effectivePdfVersion(document);
    return {
        version,
        objects: document.objects,
        objectSources: document.objectSources,
        objectReferences: document.objectReferences,
        readContentStreamAst: (stream, ref, compatibilityDepth) =>
            readPdfDocumentContentStreamAst(document, stream, { ref, compatibilityDepth }),
        catalog: document.catalog,
        capabilities: analyzePdfDocumentCapabilities(document),
        structure: extractPdfDocumentStructure(document),
        security: document.security,
        pages: pages.map((page) => ({
            pageNumber: page.pageNumber,
            pageRef: page.pageRef,
            dict: page.dict,
            resources: page.resources,
            mediaBox: page.mediaBox,
            cropBox: page.cropBox,
            bleedBox: page.bleedBox,
            trimBox: page.trimBox,
            artBox: page.artBox,
            userUnit: page.userUnit,
            rotation: page.rotation,
            inheritance: page.inheritance,
            contents: page.contents,
        })),
    };
}
