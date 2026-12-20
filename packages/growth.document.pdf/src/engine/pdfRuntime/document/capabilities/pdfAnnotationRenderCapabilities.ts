// @ts-nocheck
// Ported from Echo Ink Studio echoink.growth.document.pdf/src/pdfRuntime/document/capabilities/pdfAnnotationRenderCapabilities.mjs
import { pdfAnnotationHasNormalAppearance, pdfAnnotationIsVisible, pdfAnnotationIsWidget, pdfAnnotationRequiresPaintedAppearance, pdfAnnotationSupportsGeneratedAppearance, } from '../pdfAnnotationAppearanceResolver.js';
import { pdfArrayValue, pdfDictFromValue, resolvePdfValue, } from '@mokrew/document/pdf/syntax/pdfValueAccessors';
import { addUniqueCapabilityIssue } from './pdfCapabilityIssues.js';
export const PDF_ANNOTATION_APPEARANCE_GENERATION_DETAIL = 'Visible annotations without normal appearance streams require native appearance generation before strict rendering is complete.';
export const PDF_FORM_WIDGET_APPEARANCE_GENERATION_DETAIL = 'Visible form widgets without normal appearance streams require native appearance generation before strict rendering is complete.';
export const PDF_FORM_NEED_APPEARANCES_DETAIL = 'AcroForm NeedAppearances requires native field appearance generation before strict rendering is complete.';
function analyzePageAnnotationAppearances(document, pageAnnotations) {
    const analysis = {
        hasPageAnnotations: false,
        hasFormWidgets: false,
        missingAnnotationAppearance: false,
        missingWidgetAppearance: false,
    };
    for (const value of pdfArrayValue(resolvePdfValue(document.objects, pageAnnotations))) {
        const annotation = pdfDictFromValue(resolvePdfValue(document.objects, value));
        if (!annotation) {
            continue;
        }
        const widget = pdfAnnotationIsWidget(annotation);
        analysis.hasPageAnnotations = true;
        analysis.hasFormWidgets ||= widget;
        if (!pdfAnnotationIsVisible(annotation, 'View', document.objects)
            || !pdfAnnotationRequiresPaintedAppearance(document, annotation)
            || pdfAnnotationHasNormalAppearance(document.objects, annotation)
            || pdfAnnotationSupportsGeneratedAppearance(document, annotation)) {
            continue;
        }
        if (widget) {
            analysis.missingWidgetAppearance = true;
        }
        else {
            analysis.missingAnnotationAppearance = true;
        }
    }
    return analysis;
}
export function analyzePdfAnnotationRenderingCapabilities(document, pages, issues) {
    const acroForm = pdfDictFromValue(resolvePdfValue(document.objects, document.catalog.entries.AcroForm));
    const summary = {
        hasPageAnnotations: false,
        hasFormWidgets: false,
    };
    if (acroForm?.entries.NeedAppearances === true) {
        addUniqueCapabilityIssue(issues, {
            feature: 'interactive-forms',
            status: 'partial',
            detail: PDF_FORM_NEED_APPEARANCES_DETAIL,
        });
    }
    for (const page of pages) {
        const analysis = analyzePageAnnotationAppearances(document, page.dict.entries.Annots);
        summary.hasPageAnnotations ||= analysis.hasPageAnnotations;
        summary.hasFormWidgets ||= analysis.hasFormWidgets;
        if (analysis.missingAnnotationAppearance) {
            addUniqueCapabilityIssue(issues, {
                feature: 'annotations',
                status: 'partial',
                detail: PDF_ANNOTATION_APPEARANCE_GENERATION_DETAIL,
                pageNumber: page.pageNumber,
            });
        }
        if (analysis.missingWidgetAppearance) {
            addUniqueCapabilityIssue(issues, {
                feature: 'interactive-forms',
                status: 'partial',
                detail: PDF_FORM_WIDGET_APPEARANCE_GENERATION_DETAIL,
                pageNumber: page.pageNumber,
            });
        }
    }
    return summary;
}
