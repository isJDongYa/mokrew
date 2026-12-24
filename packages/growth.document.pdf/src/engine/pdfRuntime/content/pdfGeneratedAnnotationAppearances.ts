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
import type { ParsedPdfDocument, PdfAnnotationAppearanceCommandContext, PdfRenderOpSnapshot } from '../pdfTypes.js';
import type { PdfDictValue } from '@mokrew/document/pdf/syntax/pdfValues';
import { decodePdfTextString } from '@mokrew/document/pdf/syntax/pdfTextString';
import { parsePdfContentStreamAst } from './pdfContentStream.js';
import { inheritedPdfFormFieldValue, pdfAcroFormDefaultAppearance, pdfAcroFormDefaultResources, pdfAnnotationBorderWidth, pdfAnnotationIsWidget, pdfAnnotationSubtype, pdfAnnotationSupportsGeneratedAppearance, } from '../document/pdfAnnotationAppearanceResolver.js';
import { pdfDictFromValue, pdfNameValue, pdfNumericValue, resolvePdfValue } from '@mokrew/document/pdf/syntax/pdfValueAccessors';
import { normalizedRect, rgbColor } from './pdfAnnotationAppearanceCommands.js';
function appendRectAppearance(renderOps: PdfRenderOpSnapshot[], rect: { x: number; y: number; width: number; height: number }, fillColor: [number, number, number] | null, strokeColor: [number, number, number] | null, borderWidth: number): void {
    renderOps.push({ type: 'save' });
    if (borderWidth > 0) {
        renderOps.push({ type: 'setLineWidth', width: borderWidth });
    }
    if (fillColor) {
        renderOps.push({ type: 'setFillColor', color: fillColor });
    }
    if (strokeColor && borderWidth > 0) {
        renderOps.push({ type: 'setStrokeColor', color: strokeColor });
    }
    renderOps.push({ type: 'beginPath' }, { type: 'rectangle', x: rect.x, y: rect.y, width: rect.width, height: rect.height });
    if (fillColor && strokeColor && borderWidth > 0) {
        renderOps.push({ type: 'fillStroke', rule: 'nonzero' });
    }
    else if (fillColor) {
        renderOps.push({ type: 'fill', rule: 'nonzero' });
    }
    else if (strokeColor && borderWidth > 0) {
        renderOps.push({ type: 'stroke' });
    }
    else {
        renderOps.push({ type: 'endPath' });
    }
    renderOps.push({ type: 'restore' });
}
function pdfLiteralString(value: string): string {
    return `(${value
        .replace(/\\/g, '\\\\')
        .replace(/\(/g, '\\(')
        .replace(/\)/g, '\\)')
        .replace(/\r/g, '\\r')
        .replace(/\n/g, '\\n')})`;
}
function fieldValueText(document: ParsedPdfDocument, annotation: PdfDictValue): string {
    const value = resolvePdfValue(document.objects, inheritedPdfFormFieldValue(document, annotation, 'V'))
        ?? resolvePdfValue(document.objects, inheritedPdfFormFieldValue(document, annotation, 'DV'));
    if (typeof value === 'string') {
        return value;
    }
    if (typeof value === 'number' || typeof value === 'boolean') {
        return String(value);
    }
    const name = pdfNameValue(value);
    return name ?? '';
}
function inheritedFieldName(document: ParsedPdfDocument, annotation: PdfDictValue, key: string): string | null {
    return pdfNameValue(resolvePdfValue(document.objects, inheritedPdfFormFieldValue(document, annotation, key)));
}
function inheritedFieldNumber(document: ParsedPdfDocument, annotation: PdfDictValue, key: string): number | null {
    return pdfNumericValue(resolvePdfValue(document.objects, inheritedPdfFormFieldValue(document, annotation, key)));
}
function fieldDefaultAppearance(document: ParsedPdfDocument, annotation: PdfDictValue): string {
    const fieldAppearance = inheritedPdfFormFieldValue(document, annotation, 'DA');
    return typeof fieldAppearance === 'string'
        ? fieldAppearance
        : pdfAcroFormDefaultAppearance(document) ?? '/Helv 12 Tf 0 g';
}
function fontSizeFromDefaultAppearance(defaultAppearance: string): number {
    const ast = parsePdfContentStreamAst(defaultAppearance);
    for (const node of ast.nodes) {
        if (node.operator !== 'Tf' || node.operands.length < 2) {
            continue;
        }
        const size = node.operands[node.operands.length - 1];
        if (typeof size === 'number' && Number.isFinite(size) && size > 0) {
            return size;
        }
    }
    return 12;
}
function appendGeneratedTextWidgetAppearance(context: PdfAnnotationAppearanceCommandContext, annotation: PdfDictValue, rect: { x: number; y: number; width: number; height: number }): void {
    const backgroundColor = rgbColor(pdfDictFromValue(resolvePdfValue(context.document.objects, annotation.entries.MK))?.entries.BG);
    const borderColor = rgbColor(pdfDictFromValue(resolvePdfValue(context.document.objects, annotation.entries.MK))?.entries.BC)
        ?? rgbColor(annotation.entries.C);
    appendRectAppearance(context.renderOps, rect, backgroundColor, borderColor, pdfAnnotationBorderWidth(context.document, annotation));
    const raw = fieldValueText(context.document, annotation);
    const password = inheritedFieldName(context.document, annotation, 'FT')==='Tx'
        && Boolean((inheritedFieldNumber(context.document, annotation, 'Ff') ?? 0) & 8192);
    const text = password ? '*'.repeat(Array.from(decodePdfTextString(raw) ?? '').length) : raw;
    if (!text) {
        return;
    }
    const defaultAppearance = fieldDefaultAppearance(context.document, annotation);
    const fontSize = fontSizeFromDefaultAppearance(defaultAppearance);
    const padding = Math.min(3, Math.max(1, rect.width * 0.04));
    const baseline = rect.y + Math.max(padding + fontSize * 0.25, (rect.height - fontSize) / 2 + fontSize * 0.25);
    const textContent = [
        'BT',
        defaultAppearance,
        `1 0 0 1 ${Number((rect.x + padding).toFixed(4))} ${Number(baseline.toFixed(4))} Tm`,
        `${pdfLiteralString(text)} Tj`,
        'ET',
    ].join('\n');
    const resources = pdfDictFromValue(resolvePdfValue(context.document.objects, annotation.entries.DR))
        ?? pdfAcroFormDefaultResources(context.document)
        ?? context.currentResources();
    context.resourceStack.push(resources);
    try {
        context.processContent(textContent, undefined, { kind: 'generated-annotation-appearance' });
    }
    finally {
        context.resourceStack.pop();
    }
}
function checkboxIsChecked(document: ParsedPdfDocument, annotation: PdfDictValue): boolean {
    const state = pdfNameValue(annotation.entries.AS)
        ?? inheritedFieldName(document, annotation, 'V')
        ?? inheritedFieldName(document, annotation, 'DV');
    return Boolean(state && state !== 'Off');
}
function appendGeneratedCheckboxWidgetAppearance(context: PdfAnnotationAppearanceCommandContext, annotation: PdfDictValue, rect: { x: number; y: number; width: number; height: number }): void {
    const characteristics = pdfDictFromValue(resolvePdfValue(context.document.objects, annotation.entries.MK));
    const backgroundColor = rgbColor(characteristics?.entries.BG) ?? [1, 1, 1];
    const borderColor = rgbColor(characteristics?.entries.BC) ?? rgbColor(annotation.entries.C) ?? [0, 0, 0];
    const borderWidth = pdfAnnotationBorderWidth(context.document, annotation);
    appendRectAppearance(context.renderOps, rect, backgroundColor, borderColor, borderWidth);
    if (!checkboxIsChecked(context.document, annotation)) {
        return;
    }
    const inset = Math.max(2, Math.min(rect.width, rect.height) * 0.2);
    context.renderOps.push({ type: 'save' }, { type: 'setLineWidth', width: Math.max(1, borderWidth) }, { type: 'setStrokeColor', color: borderColor }, { type: 'beginPath' }, { type: 'moveTo', x: rect.x + inset, y: rect.y + rect.height * 0.5 }, { type: 'lineTo', x: rect.x + rect.width * 0.4, y: rect.y + inset }, { type: 'lineTo', x: rect.x + rect.width - inset, y: rect.y + rect.height - inset }, { type: 'stroke' }, { type: 'restore' });
}
function appendEllipsePath(renderOps: PdfRenderOpSnapshot[], centerX: number, centerY: number, radiusX: number, radiusY: number): void {
    const kappa = 0.5522847498307936;
    renderOps.push({ type: 'moveTo', x: centerX + radiusX, y: centerY }, {
        type: 'curveTo',
        x1: centerX + radiusX,
        y1: centerY + radiusY * kappa,
        x2: centerX + radiusX * kappa,
        y2: centerY + radiusY,
        x3: centerX,
        y3: centerY + radiusY,
    }, {
        type: 'curveTo',
        x1: centerX - radiusX * kappa,
        y1: centerY + radiusY,
        x2: centerX - radiusX,
        y2: centerY + radiusY * kappa,
        x3: centerX - radiusX,
        y3: centerY,
    }, {
        type: 'curveTo',
        x1: centerX - radiusX,
        y1: centerY - radiusY * kappa,
        x2: centerX - radiusX * kappa,
        y2: centerY - radiusY,
        x3: centerX,
        y3: centerY - radiusY,
    }, {
        type: 'curveTo',
        x1: centerX + radiusX * kappa,
        y1: centerY - radiusY,
        x2: centerX + radiusX,
        y2: centerY - radiusY * kappa,
        x3: centerX + radiusX,
        y3: centerY,
    }, { type: 'closePath' });
}
function appendGeneratedRadioWidgetAppearance(context: PdfAnnotationAppearanceCommandContext, annotation: PdfDictValue, rect: { x: number; y: number; width: number; height: number }): void {
    const characteristics = pdfDictFromValue(resolvePdfValue(context.document.objects, annotation.entries.MK));
    const backgroundColor = rgbColor(characteristics?.entries.BG) ?? [1, 1, 1];
    const borderColor = rgbColor(characteristics?.entries.BC) ?? rgbColor(annotation.entries.C) ?? [0, 0, 0];
    const borderWidth = pdfAnnotationBorderWidth(context.document, annotation);
    const centerX = rect.x + rect.width / 2;
    const centerY = rect.y + rect.height / 2;
    const radiusX = rect.width / 2;
    const radiusY = rect.height / 2;
    context.renderOps.push({ type: 'save' }, { type: 'setLineWidth', width: borderWidth }, { type: 'setFillColor', color: backgroundColor }, { type: 'setStrokeColor', color: borderColor }, { type: 'beginPath' });
    appendEllipsePath(context.renderOps, centerX, centerY, radiusX, radiusY);
    context.renderOps.push({ type: 'fillStroke', rule: 'nonzero' });
    if (checkboxIsChecked(context.document, annotation)) {
        context.renderOps.push({ type: 'beginPath' });
        appendEllipsePath(context.renderOps, centerX, centerY, radiusX * 0.45, radiusY * 0.45);
        context.renderOps.push({ type: 'fill', rule: 'nonzero' });
    }
    context.renderOps.push({ type: 'restore' });
}
export function appendGeneratedAnnotationAppearance(context: PdfAnnotationAppearanceCommandContext, annotation: PdfDictValue, rectValues: number[]): boolean {
    if (!pdfAnnotationSupportsGeneratedAppearance(context.document, annotation, context.usage)) {
        return false;
    }
    const rect = normalizedRect(rectValues);
    if (!rect) {
        return false;
    }
    if (pdfAnnotationIsWidget(annotation)) {
        const fieldType = inheritedFieldName(context.document, annotation, 'FT');
        if (fieldType === 'Tx') {
            appendGeneratedTextWidgetAppearance(context, annotation, rect);
        }
        else if (fieldType === 'Btn') {
            const flags = inheritedFieldNumber(context.document, annotation, 'Ff') ?? 0;
            if ((flags & 32768) !== 0) {
                appendGeneratedRadioWidgetAppearance(context, annotation, rect);
            }
            else {
                appendGeneratedCheckboxWidgetAppearance(context, annotation, rect);
            }
        }
        return true;
    }
    if (pdfAnnotationSubtype(annotation) === 'Square') {
        appendRectAppearance(context.renderOps, rect, rgbColor(annotation.entries.IC), rgbColor(annotation.entries.C) ?? [0, 0, 0], pdfAnnotationBorderWidth(context.document, annotation));
        return true;
    }
    return false;
}
