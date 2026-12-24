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
import { isBox } from '@mokrew/contracts/pdf-values';
import type { ParsedPdfDocument } from '../pdfTypes.js';
import type { PdfDictValue, PdfValue } from '@mokrew/document/pdf/syntax/pdfValues';
import { extractPdfAnnotationIconFit } from '../document/pdfAnnotationAppearanceDetails.js';
import { pdfAnnotationBorderWidth, pdfPushButtonAppearanceIcon } from '../document/pdfAnnotationAppearanceResolver.js';
import { enclosingPdfRectangle } from '../geometry/pdfAnnotationGeometry.js';
import { IDENTITY_PDF_MATRIX } from '../geometry/pdfGeometry.js';
import { pdfDictFromValue, pdfDictValue, pdfNameValue, pdfNumberArray, pdfNumericValue } from '@mokrew/document/pdf/syntax/pdfValueAccessors';

const defaultFit = { scaleWhen: 'A', scaleType: 'P', alignment: [.5, .5], fitBounds: false };
const dict = (entries: Record<string, PdfValue>) => ({ kind: 'dict' as const, entries });
const name = (value: string) => ({ kind: 'name' as const, value });
const operands = (numbers: number[]) => numbers.map(value => Number(value.toFixed(8))).join(' ');

function paintColor(value: unknown, stroke = false) {
    const components = pdfNumberArray(value);
    if (!components) return null;
    const operators:Record<number,string> = stroke ? { 1: 'G', 3: 'RG', 4: 'K' } : { 1: 'g', 3: 'rg', 4: 'k' };
    const operator = operators[components.length];
    return operator ? operands(components.map(value => Math.max(0, Math.min(1, value)))) + ' ' + operator : null;
}

export function createPdfPushButtonIconAppearance(document: ParsedPdfDocument, annotation: PdfDictValue, rect: number[], phase: string) {
    const icon = pdfPushButtonAppearanceIcon(document, annotation, phase);
    if (!icon || icon.value===undefined || !isBox(rect)) return null;
    const { objects } = document;
    const box = pdfNumberArray(pdfDictValue(objects, icon.stream.dict, 'BBox'));
    const declaredMatrix = pdfNumberArray(pdfDictValue(objects, icon.stream.dict, 'Matrix'));
    if (box?.length !== 4) return null;
    const matrix = declaredMatrix?.length === 6 ? declaredMatrix : IDENTITY_PDF_MATRIX;
    const [left, bottom, right, top] = enclosingPdfRectangle(matrix, box);
    const iconWidth = right - left, iconHeight = top - bottom;
    const widgetWidth = Math.abs(rect[2] - rect[0]), widgetHeight = Math.abs(rect[3] - rect[1]);
    if (![iconWidth, iconHeight, widgetWidth, widgetHeight].every(value => Number.isFinite(value) && value > 0)) return null;

    const { characteristics } = icon;
    const rotation = (pdfNumericValue(pdfDictValue(objects, characteristics, 'R')) ?? 0) % 360;
    const turns:Partial<Record<number, number[]>> = {
        90: [0, 1, -1, 0, widgetWidth, 0],
        180: [-1, 0, 0, -1, widgetWidth, widgetHeight],
        270: [0, -1, 1, 0, 0, widgetHeight],
    };
    const sideTurn = rotation === 90 || rotation === 270;
    const width = sideTurn ? widgetHeight : widgetWidth;
    const height = sideTurn ? widgetWidth : widgetHeight;
    const border = Math.min(pdfAnnotationBorderWidth(document, annotation), width / 2, height / 2);
    const style = pdfDictFromValue(pdfDictValue(objects, annotation, 'BS'));
    const stroke = paintColor(pdfDictValue(objects, characteristics, 'BC'), true);
    const fill = paintColor(pdfDictValue(objects, characteristics, 'BG'));
    const fit = extractPdfAnnotationIconFit(document, characteristics?.entries.IF) ?? defaultFit;
    const inset = fit.fitBounds || !stroke ? 0 : border;
    const availableWidth = width - 2 * inset, availableHeight = height - 2 * inset;
    if (availableWidth <= 0 || availableHeight <= 0) return null;

    const horizontal = availableWidth / iconWidth, vertical = availableHeight / iconHeight;
    const proportional = Math.min(horizontal, vertical);
    const shouldScale = fit.scaleWhen === 'A'
        || fit.scaleWhen === 'B' && proportional < 1
        || fit.scaleWhen === 'S' && horizontal > 1 && vertical > 1;
    const scaleX = shouldScale ? fit.scaleType === 'A' ? horizontal : proportional : 1;
    const scaleY = shouldScale ? fit.scaleType === 'A' ? vertical : proportional : 1;
    const [alignX=.5, alignY=.5] = fit.alignment;
    const x = inset + (availableWidth - iconWidth * scaleX) * alignX - left * scaleX;
    const y = inset + (availableHeight - iconHeight * scaleY) * alignY - bottom * scaleY;
    if (![scaleX, scaleY, x, y].every(Number.isFinite)) return null;

    const commands = ['q'];
    const turn=turns[rotation];
    if (turn) commands.push(operands(turn) + ' cm');
    if (fill) commands.push(fill, operands([0, 0, width, height]) + ' re f');
    commands.push('q', operands([inset, inset, availableWidth, availableHeight]) + ' re W n',
        operands([scaleX, 0, 0, scaleY, x, y]) + ' cm', '/Icon Do', 'Q');
    if (stroke && border > 0) {
        commands.push(stroke, operands([border]) + ' w');
        const borderType = pdfNameValue(pdfDictValue(objects, style, 'S'));
        const dash = pdfNumberArray(pdfDictValue(objects, style, 'D')) ?? [3];
        if (borderType === 'D' && dash.every(value => value >= 0) && dash.some(value => value > 0)) {
            commands.push('[' + operands(dash) + '] 0 d');
        }
        const half = border / 2;
        if (borderType === 'U') commands.push(operands([half, half]) + ' m', operands([width - half, half]) + ' l S');
        else commands.push(operands([half, half, width - border, height - border]) + ' re S');
    }
    commands.push('Q');
    return {
        kind: 'stream' as const,
        data: Buffer.from(commands.join('\n'), 'latin1'),
        dict: dict({ Type: name('XObject'), Subtype: name('Form'), BBox: [0, 0, widgetWidth, widgetHeight],
            Resources: dict({ XObject: dict({ Icon: icon.value }) }) }),
    };
}
