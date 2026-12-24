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
import type { PdfDocumentModel } from './pdfDocumentModel.js';
import {
    pdfBooleanValue, pdfDictValue, pdfIntegerValue, pdfNameArray, pdfNameValue, pdfNumberArray, resolvePdfValue,
} from '@mokrew/document/pdf/syntax/pdfValueAccessors';
import { effectivePdfVersion } from '@mokrew/document/pdf/document/pdfVersion';
import { pdfStructureResolvedDict } from './pdfDocumentStructureHelpers.js';

const PDF_PAGE_LAYOUTS = new Set([
    'SinglePage',
    'OneColumn',
    'TwoColumnLeft',
    'TwoColumnRight',
    'TwoPageLeft',
    'TwoPageRight',
]);
const PDF_PAGE_MODES = new Set(['UseNone', 'UseOutlines', 'UseThumbs', 'FullScreen', 'UseOC', 'UseAttachments']);

const PDF_READING_DIRECTIONS = new Set(['L2R', 'R2L']);
const PDF_NON_FULL_SCREEN_PAGE_MODES = new Set(['UseNone', 'UseOutlines', 'UseThumbs', 'UseOC', 'UseAttachments']);
const PDF_PAGE_BOUNDARIES = new Set(['MediaBox', 'CropBox', 'BleedBox', 'TrimBox', 'ArtBox']);
const PDF_DUPLEX_MODES = new Set(['Simplex', 'DuplexFlipShortEdge', 'DuplexFlipLongEdge']);

function pageBoundary(value: import('@mokrew/document/pdf/syntax/pdfValues').PdfValue | undefined) {
    const declared = pdfNameValue(value);
    return PDF_PAGE_BOUNDARIES.has(declared ?? '') ? declared : 'CropBox';
}

function printPageRange(value: (import('@mokrew/document/pdf/syntax/pdfValues').PdfValue | undefined)[] | undefined) {
    const range = pdfNumberArray(value);
    if (!range || range.length % 2 !== 0 || range.some((entry) => !Number.isSafeInteger(entry) || entry < 1)) return [];
    for (let index = 0; index < range.length; index += 2) if (itemAt(range,index) > itemAt(range,index+1)) return [];
    return range;
}

// Preserve the authored preferences separately from settings usable by this reader.
// Absence of a duplex preference leaves the printer's own choice intact.
export function effectivePdfViewerSettings(document: PdfDocumentModel, preferences=extractPdfViewerPreferences(document)) {
    const version=Number(effectivePdfVersion(document));
    const mode=preferences.nonFullScreenPageMode;
    const active=preferences.pageMode==='FullScreen' && version>=1.2
        && (mode!=='UseAttachments' || version>=2) && (mode!=='UseOC' || version>=1.5);
    const available=version>=1.7;
    const ranges=available ? preferences.printPageRange : [];
    return {
        ...(active ? {exitFullScreenMode:mode} : {}),
        copies:available ? preferences.numCopies ?? 1 : 1,
        duplex:available && preferences.duplex ? preferences.duplex : 'printer',
        pages:ranges.length ? [...ranges] : 'all',
    };
}

export function extractPdfViewerPreferences(document: PdfDocumentModel) {
    const declaredPageLayout = pdfNameValue(pdfDictValue(document.objects, document.catalog, 'PageLayout'));
    const declaredPageMode = pdfNameValue(pdfDictValue(document.objects, document.catalog, 'PageMode'));
    const preferences = pdfStructureResolvedDict(document, document.catalog.entries.ViewerPreferences);
    const preference = (key: string) => pdfDictValue(document.objects, preferences, key);
    const entries = (key: string) => {
        const values = preference(key);
        return Array.isArray(values) ? values.map(value => resolvePdfValue(document.objects, value)) : undefined;
    };
    const declaredDirection = pdfNameValue(preference('Direction'));
    const declaredNonFullScreenPageMode = pdfNameValue(preference('NonFullScreenPageMode'));
    const declaredPrintScaling = pdfNameValue(preference('PrintScaling'));
    const declaredDuplex = pdfNameValue(preference('Duplex'));
    const declaredNumCopies = pdfIntegerValue(preference('NumCopies'));
    const hasPageLayout = PDF_PAGE_LAYOUTS.has(declaredPageLayout ?? '');
    return {
        pageLayout: hasPageLayout ? declaredPageLayout : 'SinglePage',
        pageLayoutSpecified: hasPageLayout,
        pageMode: PDF_PAGE_MODES.has(declaredPageMode ?? '') ? declaredPageMode : 'UseNone',
        direction: PDF_READING_DIRECTIONS.has(declaredDirection ?? '') ? declaredDirection : 'L2R',
        hideToolbar: pdfBooleanValue(preference('HideToolbar')) ?? false,
        hideMenubar: pdfBooleanValue(preference('HideMenubar')) ?? false,
        hideWindowUI: pdfBooleanValue(preference('HideWindowUI')) ?? false,
        fitWindow: pdfBooleanValue(preference('FitWindow')) ?? false,
        centerWindow: pdfBooleanValue(preference('CenterWindow')) ?? false,
        displayDocTitle: pdfBooleanValue(preference('DisplayDocTitle')) ?? false,
        nonFullScreenPageMode: PDF_NON_FULL_SCREEN_PAGE_MODES.has(declaredNonFullScreenPageMode ?? '')
            ? declaredNonFullScreenPageMode
            : 'UseNone',
        viewArea: pageBoundary(preference('ViewArea')),
        viewClip: pageBoundary(preference('ViewClip')),
        printArea: pageBoundary(preference('PrintArea')),
        printClip: pageBoundary(preference('PrintClip')),
        printScaling: declaredPrintScaling ?? 'AppDefault',
        ...(PDF_DUPLEX_MODES.has(declaredDuplex ?? '') ? { duplex: declaredDuplex } : {}),
        pickTrayByPDFSize: pdfBooleanValue(preference('PickTrayByPDFSize')) ?? false,
        printPageRange: printPageRange(entries('PrintPageRange')),
        ...(declaredNumCopies !== null && Number.isSafeInteger(declaredNumCopies) && declaredNumCopies > 0 ? { numCopies: declaredNumCopies } : {}),
        enforce: pdfNameArray(entries('Enforce')) ?? [],
    };
}
