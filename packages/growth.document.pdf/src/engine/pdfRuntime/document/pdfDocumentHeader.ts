// @ts-nocheck
// Ported from Echo Ink Studio echoink.growth.document.pdf/src/pdfRuntime/document/pdfDocumentHeader.mjs
import { isPdfDict } from '../syntax/pdfValues.js';
import { pdfNameValue } from '../syntax/pdfValueAccessors.js';
import { decodePdfTextString } from '../syntax/pdfTextString.js';
import { inspectPdfLinearization } from './pdfLinearization.js';

// PDF Association, publicly documented developer extensions as of December 2026.
const publishedExtensions = {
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

export function parsePdfDocumentHeader(buffer) {
    const source = buffer.toString('latin1', 0, Math.min(buffer.length, 1024));
    const marker = /(?:^|[\r\n])(%PDF-(\d+\.\d+))(?=[\x00\t\n\f\r ]|$)/u.exec(source);
    if (!marker) return { version: 'unknown' };
    const endOffset = marker.index + marker[0].length;
    return { version: marker[2], span: { startOffset: endOffset - marker[1].length, endOffset } };
}

function versionParts(value) {
    const parts = /^(\d+)\.(\d+)$/u.exec(value ?? '');
    return parts ? parts.slice(1).map(Number) : null;
}
function versionIsHigher(candidate, current) {
    const next = versionParts(candidate);
    const prior = versionParts(current);
    return next && (!prior || next[0] > prior[0] || next[0] === prior[0] && next[1] > prior[1]);
}
export function pdfVersionDeclarations(document) {
    const headerVersion = document.header.version;
    const catalogVersion = pdfNameValue(document.resolve(document.catalog.entries.Version));
    const fromCatalog = versionIsHigher(catalogVersion, headerVersion);
    return { headerVersion, catalogVersion,
        versionSource: fromCatalog ? 'catalog' : 'header',
        effectiveVersion: fromCatalog ? catalogVersion : headerVersion };
}
export function effectivePdfVersion(document) {
    return pdfVersionDeclarations(document).effectiveVersion;
}
// Strict ISO_ field checks are opt-in. Unknown declarations are retained by
// the general parser and never imply support for an extension.
export function validPdfIsoDeclaration(entry,version) {
    if (!isPdfDict(entry)) return false;
    const {Type, BaseVersion, ExtensionLevel, URL, ExtensionRevision} = entry.entries;
    if (pdfNameValue(Type)!=='DeveloperExtensions' || pdfNameValue(BaseVersion)!=='2.0' ||
        !Number.isSafeInteger(ExtensionLevel)) return false;
    const spec=publishedExtensions['ISO_/2.0/'+ExtensionLevel];
    if (!spec) return false;
    if (version<2) return URL==null && ExtensionRevision==null;
    return URL==='https://www.iso.org/standard/'+spec.publication+'.html' &&
        typeof ExtensionRevision==='string' && decodePdfTextString(ExtensionRevision)===spec.revision;
}
export function pdfExtensionDeclarations(document, effectiveVersion = effectivePdfVersion(document)) {
    const declarations = document.catalog.entries.Extensions;
    const extensions = [];
    if (isPdfDict(declarations)) {
        for (const [prefix, group] of Object.entries(declarations.entries)) {
            if (prefix === 'Type') continue;
            for (const entry of Array.isArray(group) ? group : [group]) {
                if (!isPdfDict(entry)) continue;
                const baseVersion = pdfNameValue(entry.entries.BaseVersion);
                const level = entry.entries.ExtensionLevel;
                if (!versionParts(baseVersion) || !Number.isSafeInteger(level)) continue;
                const published = publishedExtensions[prefix + '/' + baseVersion + '/' + level];
                const revision = decodePdfTextString(entry.entries.ExtensionRevision);
                const versionMatches = !versionIsHigher(baseVersion, effectiveVersion);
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
export function extractPdfSyntax(document) {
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
