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
import { optionalField } from '@mokrew/contracts/field-values';
import type {
  Pdf2ConformanceEntry, PdfCapabilityReport, PdfConformanceInput, PdfConformancePageInput,
  PdfDisplayConformanceAnalysis, PdfDisplayDiagnosticSnapshot, PdfDisplayDiagnosticSource,
} from '../pdfTypes.js';
import { findPdf2ConformanceEntry, pdf2ConformanceEntryForFeature, } from '../document/capabilities/pdf2ConformanceLedger.js';
const PDF2_STANDARD = 'ISO 32000-2:2020';
const PDF2_ERRATA = 'Errata Collection 3';
function addDiagnostic(diagnostics: PdfDisplayDiagnosticSnapshot[], diagnostic: PdfDisplayDiagnosticSnapshot): void {
    const key = [
        diagnostic.code,
        diagnostic.severity,
        diagnostic.source,
        diagnostic.pageNumber ?? '',
        diagnostic.objectNumber ?? '',
    ].join(':');
    if (diagnostics.some((entry) => [
        entry.code,
        entry.severity,
        entry.source,
        entry.pageNumber ?? '',
        entry.objectNumber ?? '',
    ].join(':') === key)) {
        return;
    }
    diagnostics.push(diagnostic);
}
function withPdf2Conformance(diagnostic: PdfDisplayDiagnosticSnapshot, entry: Pick<Pdf2ConformanceEntry,'id'|'clauses'> | undefined): PdfDisplayDiagnosticSnapshot {
    return entry
        ? {
            ...diagnostic,
            conformanceId: entry.id,
            standardClauses: [...entry.clauses],
        }
        : diagnostic;
}
function capabilityReportFromMetadata(metadata: PdfConformanceInput['metadata']): PdfCapabilityReport | null {
    const report = metadata.pdfCapabilities;
    if (!report || !Array.isArray(report.issues)) {
        return null;
    }
    return report;
}
function sourceForCapabilityIssue(feature: string): PdfDisplayDiagnosticSource {
    if (feature.startsWith('stream-filter:') || feature === 'image-xobject') {
        return 'pdf-image';
    }
    if (feature === 'interactive-forms' || feature === 'annotations') {
        return 'pdf-editor';
    }
    if (feature === 'graphics-state-transparency') {
        return 'pdf-imaging';
    }
    if (feature === 'optional-content') {
        return 'pdf-core';
    }
    if (feature === 'page-shading-patterns') {
        return 'pdf-imaging';
    }
    if (feature === 'font-type0-descendantfonts' || feature === 'font-glyph-outlines') {
        return 'pdf-font';
    }
    return 'pdf-core';
}
function diagnosticCodeForCapabilityIssue(feature: string): string {
    if (feature === 'image-xobject') {
        return 'pdf-image.image-xobject';
    }
    if (feature === 'font-type0-descendantfonts') {
        return 'pdf-font.type0-descendantfonts-invalid';
    }
    if (feature === 'font-glyph-outlines') {
        return 'pdf-font.glyph-outline-renderer-missing';
    }
    if (feature === 'graphics-state-transparency') {
        return 'pdf-imaging.transparency-model-missing';
    }
    if (feature === 'page-shading-patterns') {
        return 'pdf-imaging.shading-pattern-renderer-missing';
    }
    if (feature === 'optional-content') {
        return 'pdf-core.optional-content';
    }
    const source = sourceForCapabilityIssue(feature);
    return `${source}.${feature.replace(/:/g, '.').replace(/-/g, '.')}`;
}
function appendCapabilityDiagnostics(metadata: PdfConformanceInput['metadata'], diagnostics: PdfDisplayDiagnosticSnapshot[], pageDiagnostics: Map<number, PdfDisplayDiagnosticSnapshot[]>): void {
    const report = capabilityReportFromMetadata(metadata);
    if (!report) {
        return;
    }
    for (const issue of report.issues) {
        const diagnostic: PdfDisplayDiagnosticSnapshot = {
            code: diagnosticCodeForCapabilityIssue(issue.feature),
            severity: issue.status === 'unsupported' ? 'error' : 'warning',
            source: sourceForCapabilityIssue(issue.feature),
            message: issue.detail,
            ...optionalField('pageNumber', issue.pageNumber),
            ...optionalField('objectNumber', issue.objectNumber),
        };
        const conformanceDiagnostic = withPdf2Conformance(diagnostic, (pdf2ConformanceEntryForFeature(issue.feature) ?? findPdf2ConformanceEntry(diagnostic.code)));
        addDiagnostic(diagnostics, conformanceDiagnostic);
        if (typeof issue.pageNumber === 'number') {
            const pageEntries = pageDiagnostics.get(issue.pageNumber) ?? [];
            addDiagnostic(pageEntries, conformanceDiagnostic);
            pageDiagnostics.set(issue.pageNumber, pageEntries);
        }
    }
}
function appendPageCommandDiagnostic(diagnostics: PdfDisplayDiagnosticSnapshot[], pageDiagnostics: Map<number, PdfDisplayDiagnosticSnapshot[]>, pageNumber: number, diagnostic: Omit<PdfDisplayDiagnosticSnapshot, 'pageNumber'>): void {
    const pageDiagnostic: PdfDisplayDiagnosticSnapshot = {
        ...diagnostic,
        pageNumber,
    };
    const conformanceDiagnostic = withPdf2Conformance(pageDiagnostic, findPdf2ConformanceEntry(pageDiagnostic.code));
    addDiagnostic(diagnostics, conformanceDiagnostic);
    const pageEntries = pageDiagnostics.get(pageNumber) ?? [];
    addDiagnostic(pageEntries, conformanceDiagnostic);
    pageDiagnostics.set(pageNumber, pageEntries);
}
function appendRenderOpsDiagnostics(pages: PdfConformancePageInput[], diagnostics: PdfDisplayDiagnosticSnapshot[], pageDiagnostics: Map<number, PdfDisplayDiagnosticSnapshot[]>): void {
    for (const page of pages) {
        for (const diagnostic of page.diagnostics ?? []) {
            const { pageNumber: _pageNumber, ...diagnosticWithoutPage } = diagnostic;
            appendPageCommandDiagnostic(diagnostics, pageDiagnostics, page.pageNumber, diagnosticWithoutPage);
        }
        const textItems = page.textItems ?? [];
        const hasMissingGlyphOutlines = textItems.some((item) => {
            const status = typeof item === 'object' && item !== null && 'glyphOutlineStatus' in item
                ? item.glyphOutlineStatus
                : undefined;
            return status !== 'rendered' && status !== 'not-painted';
        });
        if (hasMissingGlyphOutlines) {
            appendPageCommandDiagnostic(diagnostics, pageDiagnostics, page.pageNumber, {
                code: 'pdf-font.glyph-outline-renderer-missing',
                severity: 'error',
                source: 'pdf-font',
                message: 'PDF text painting requires glyph outlines; fallback text rendering is disabled in the strict PDF renderer.',
            });
        }
        const substitutedFont = textItems.find((item) => {
            const source = typeof item === 'object' && item !== null && 'fontSource' in item
                ? item.fontSource
                : undefined;
            return source === 'system-substitute';
        });
        if (substitutedFont) {
            const substitution = typeof substitutedFont === 'object' && substitutedFont !== null && 'fontSubstitution' in substitutedFont
                ? substitutedFont.fontSubstitution
                : undefined;
            const record = substitution && typeof substitution === 'object' ? substitution : undefined;
            const requestedName = record && 'requestedName' in record && typeof record.requestedName==='string' ? record.requestedName : 'unembedded font';
            const substituteName = record && 'substituteName' in record && typeof record.substituteName==='string' ? record.substituteName : 'system font';
            appendPageCommandDiagnostic(diagnostics, pageDiagnostics, page.pageNumber, {
                code: 'pdf-font.system-substitution',
                severity: 'warning',
                source: 'pdf-font',
                message: `Unembedded PDF font ${requestedName} was rendered with controlled system substitute ${substituteName}.`,
            });
        }
    }
}
export function analyzePdfDisplayConformance(snapshot: PdfConformanceInput): PdfDisplayConformanceAnalysis {
    const diagnostics: PdfDisplayDiagnosticSnapshot[] = [];
    const pageDiagnostics = new Map<number, PdfDisplayDiagnosticSnapshot[]>();
    appendCapabilityDiagnostics(snapshot.metadata, diagnostics, pageDiagnostics);
    appendRenderOpsDiagnostics(snapshot.pages, diagnostics, pageDiagnostics);
    return {
        conformance: {
            standard: PDF2_STANDARD,
            errata: PDF2_ERRATA,
            mode: 'strict',
            diagnostics,
        },
        pageDiagnostics,
    };
}
