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
import { decodePdfEmbeddedStreamData } from '../filters/pdfEmbeddedStreamData.js';
import { pdfNameValue } from '@mokrew/document/pdf/syntax/pdfValueAccessors';
import { isPdfDict, isPdfRef, isPdfStream } from '@mokrew/document/pdf/syntax/pdfValues';
import { effectivePdfVersion } from '@mokrew/document/pdf/document/pdfVersion';
import { collectPdfNameTree, pdfStructureRefSnapshot, pdfStructureStringValue } from './pdfDocumentStructureHelpers.js';
import type { PdfDocumentModel } from './pdfDocumentModel.js';

const utf8 = new TextDecoder('utf-8', { fatal:true, ignoreBOM:true });
const maxSvgBytes = 1024 * 1024;

function virtualFilename(raw: string) {
    try {
        const name = utf8.decode(Buffer.from(raw, 'latin1'));
        return /^(?!\.{1,2}$)[^\u0000-\u001f\u007f:/\\]+$/u.test(name) ? name : undefined;
    } catch { return undefined; }
}

function alternatePresentations(document: PdfDocumentModel) {
    const version = effectivePdfVersion(document);
    const [major, minor] = String(version).split('.').map(Number);
    if (major === undefined || minor === undefined || !(major > 1 || major === 1 && minor >= 4)) return [];
    const names = document.resolve(document.catalog.entries.Names);
    if (!isPdfDict(names)) return [];
    return collectPdfNameTree(document, names.entries.AlternatePresentations, true).entries.flatMap(({ name, value }, index) => {
        const definition = document.resolve(value);
        if (!isPdfDict(definition)) return [];
        const read = (key: string) => document.resolve(definition.entries[key]);
        if (pdfNameValue(read('Type')) !== 'SlideShow' || pdfNameValue(read('Subtype')) !== 'Embedded') return [];
        const start = read('StartResource');
        const startResource = typeof start === 'string' ? virtualFilename(start) : undefined;
        const resources = collectPdfNameTree(document, definition.entries.Resources, true).entries;
        const resourceNames = resources.flatMap(resource => {
            const filename = virtualFilename(resource.name);
            return filename ? [filename] : [];
        });
        const matches = resources.filter(resource => resource.name === start);
        const root = matches.length === 1 ? document.resolve(matches[0]?.value) : undefined;
        const filesystem = isPdfDict(root) && pdfNameValue(document.resolve(root.entries.Type)) === 'Filespec'
            ? document.resolve(root.entries.FS) : undefined;
        const files = isPdfDict(root) && filesystem == null
            && pdfNameValue(document.resolve(root.entries.Type)) === 'Filespec' ? document.resolve(root.entries.EF) : undefined;
        const embedded = isPdfDict(files) && isPdfRef(files.entries.F) ? document.resolve(files.entries.F) : undefined;
        const svg = startResource && isPdfStream(embedded) && embedded.dict.entries.F == null
            && pdfNameValue(document.resolve(embedded.dict.entries.Type)) === 'EmbeddedFile'
            && pdfNameValue(document.resolve(embedded.dict.entries.Subtype)) === 'image/svg+xml' ? embedded : undefined;
        return [{
            id: `alternate-presentation:${index}`,
            ref: isPdfRef(value) ? pdfStructureRefSnapshot(value) : undefined,
            name: pdfStructureStringValue(name) ?? name,
            startResource, resourceNames, svg,
        }];
    });
}

export function extractPdfAlternatePresentations(document: PdfDocumentModel) {
    return alternatePresentations(document).map(({ svg, ...entry }) => ({ ...entry, previewable: Boolean(svg) }));
}

export function readPdfAlternatePresentation(document: PdfDocumentModel, id: string) {
    const svg = alternatePresentations(document).find(entry => entry.id === id)?.svg;
    if (!svg) return undefined;
    const bytes = decodePdfEmbeddedStreamData(document.objects, svg, { limits:{ maxDecodedBytes:maxSvgBytes } });
    return utf8.decode(bytes);
}
