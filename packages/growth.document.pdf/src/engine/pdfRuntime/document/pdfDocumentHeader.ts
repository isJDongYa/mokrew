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
import type { PdfDocumentModel } from './pdfDocumentModel.js';
import { isPdfDict } from '@mokrew/document/pdf/syntax/pdfValues';
import { pdfNameValue } from '@mokrew/document/pdf/syntax/pdfValueAccessors';
import { decodePdfTextString } from '@mokrew/document/pdf/syntax/pdfTextString';
import { inspectPdfLinearization } from './pdfLinearization.js';
import { effectivePdfVersion, pdfVersionDeclarations, versionParts, versionIsHigher } from '@mokrew/document/pdf/document/pdfVersion';


// PDF Association, publicly documented developer extensions as of December 2026.
type PublishedExtension = {
    name: string; publication?: number; revision?: string;
    support?: 'read-supported' | 'standalone-read-supported' | 'implemented';
};
const publishedExtensions: Readonly<Record<string, PublishedExtension>> = {
    'ISO_/2.0/32001': { name: 'ISO/TS 32001', publication: 45874, revision: ':2022' },
    'ISO_/2.0/32002': { name: 'ISO/TS 32002', publication: 45875, revision: ':2022' },
    'ISO_/2.0/32003': { name: 'ISO/TS 32003', publication: 45876, revision: ':2023', support: 'read-supported' },
    'ISO_/2.0/32004': { name: 'ISO/TS 32004', publication: 45877, revision: ':2024', support: 'standalone-read-supported' },
    'ISO_/2.0/24064': { name: 'ISO/TS 24064', publication: 77686, revision: '1:2023' },
    'ISO_/2.0/32007': { name: 'ISO/TS 32007', publication: 45880, revision: '1:2024' },
    'ESIC/1.7/1': { name: 'PAdES Document Security Store and Document Time-stamp' },
    'ESIC/1.7/2': { name: 'PAdES baseline signature' },
    'ESIX/1.7/1': { name: 'PAdES additional and XML signature profiles' },
    'PDFa/2.0/1': { name: 'Brotli compression in PDF 2.0', revision: '2026', support: 'implemented' },
    'ADBE/1.7/1': { name: 'Acrobat 8.1 implementation extension' },
    'ADBE/1.7/3': { name: 'Adobe Extension Level 3' },
    'ADBE/1.7/5': { name: 'Adobe Extension Level 5' },
    'ADBE/1.7/8': { name: 'PAdES Document Security Store and Document Time-stamp' },
};

// Strict ISO_ field checks are opt-in. Unknown declarations are retained by
// the general parser and never imply support for an extension.
export function validPdfIsoDeclaration(entry: import('@mokrew/document/pdf/syntax/pdfValues').PdfValue | undefined,version: number) {
    if (!isPdfDict(entry)) return false;
    const {Type, BaseVersion, ExtensionLevel, URL, ExtensionRevision} = entry.entries;
    if (pdfNameValue(Type)!=='DeveloperExtensions' || pdfNameValue(BaseVersion)!=='2.0' ||
        typeof ExtensionLevel!=='number' || !Number.isSafeInteger(ExtensionLevel)) return false;
    const spec=publishedExtensions[('ISO_/2.0/'+ExtensionLevel)];
    if (!spec) return false;
    if (version<2) return URL==null && ExtensionRevision==null;
    return URL==='https://www.iso.org/standard/'+spec.publication+'.html' &&
        typeof ExtensionRevision==='string' && decodePdfTextString(ExtensionRevision)===spec.revision;
}
export function pdfExtensionDeclarations(document: PdfDocumentModel, effectiveVersion = effectivePdfVersion(document)) {
    const declarations = document.catalog.entries.Extensions;
    const extensions: { prefix: string; baseVersion: string | null; level: number; revision: string | undefined; url: string | undefined; standard: string | undefined; versionMatches: boolean; revisionMatches: boolean | undefined; support: string; }[] = [];
    if (isPdfDict(declarations)) {
        for (const [prefix, group] of Object.entries(declarations.entries)) {
            if (prefix === 'Type') continue;
            for (const entry of isList(group) ? group : [group]) {
                if (!isPdfDict(entry)) continue;
                const baseVersion = pdfNameValue(entry.entries.BaseVersion);
                const level = entry.entries.ExtensionLevel;
                if (!baseVersion || !versionParts(baseVersion) || typeof level!=='number' || !Number.isSafeInteger(level)) continue;
                const published = publishedExtensions[(prefix + '/' + baseVersion + '/' + level)];
                const revision = decodePdfTextString(entry.entries.ExtensionRevision);
                const versionMatches = effectiveVersion !== null && !versionIsHigher(baseVersion, effectiveVersion);
                const revisionMatches = published?.revision === revision || published?.revision === undefined;
                extensions.push({
                    prefix, baseVersion, level,
                    revision,
                    url: decodePdfTextString(entry.entries.URL),
                    standard: published?.name,
                    versionMatches,
                    revisionMatches: published ? revisionMatches : undefined,
                    support: versionMatches && revisionMatches ? published?.support ?? 'unimplemented' : 'unimplemented',
                });
            }
        }
    }
    return extensions;
}
export function extractPdfSyntax(document: PdfDocumentModel) {
    const versions = pdfVersionDeclarations(document);
    const extensions = pdfExtensionDeclarations(document, versions.effectiveVersion);
    return {
        ...versions,
        headerSpan: document.header.span,
        ending:document.xref.ending,
        extensions,
        ...(document.dictionaryConflicts?.length ? {dictionaryConflicts:document.dictionaryConflicts} : {}),
        crossReferenceRepairs: document.xref.repairs,
        pageTreeRepairs: document.sourcePageTreeRepairs ?? document.getPageTree().repairs.map(repair => repair.diagnostic),
        linearization: inspectPdfLinearization(document),
    };
}
