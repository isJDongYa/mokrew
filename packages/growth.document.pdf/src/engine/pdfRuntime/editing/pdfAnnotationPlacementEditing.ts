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
import type { PdfAnnotationInputs } from './pdfAnnotationCommands.js';
import type { PdfValue } from '@mokrew/document/pdf/syntax/pdfValues';
import type { PdfDocumentModel } from '../document/pdfDocumentModel.js';
import { pdfNameValue, pdfNumberArray } from '@mokrew/document/pdf/syntax/pdfValueAccessors';
import { readPdfAnnotationPath, supportsPdfAnnotationPath } from '../document/pdfAnnotationPath.js';
import { writablePdfAnnotationContext } from './pdfAnnotationEditingContext.js';
import { pdfFixedPrintWatermark } from '../geometry/pdfAnnotationGeometry.js';

export function planPdfAnnotationMove(model: PdfDocumentModel, page: ReturnType<PdfDocumentModel['getPages']>[number], command: PdfAnnotationInputs['pdf.moveAnnotation']) {
    const annotation = writablePdfAnnotationContext(model, page, command);
    if (!Number.isFinite(command.x) || !Number.isFinite(command.y)) throw new TypeError('PDF annotation position must contain two finite coordinates');
    const entries = { ...annotation.entries };
    const rect = pdfNumberArray(model.resolve(entries.Rect));
    if (rect?.length !== 4) throw new Error('The PDF annotation has no editable rectangle');
    const subtype = pdfNameValue(model.resolve(entries.Subtype));
    if (command.width !== undefined || command.height !== undefined) {
        if (subtype !== 'Stamp' || command.width === undefined || command.height === undefined
            || !Number.isFinite(command.width) || !Number.isFinite(command.height) || command.width<=0 || command.height<=0) {
            throw new TypeError('PDF stamp resizing requires a positive width and height');
        }
        const resized = [command.x, command.y, command.x + command.width, command.y + command.height];
        if (!resized.every(Number.isFinite)) throw new RangeError('PDF stamp bounds are outside representable page coordinates');
        entries.Rect = resized;
        return { ref: annotation.ref, entries };
    }
    const watermark = pdfFixedPrintWatermark(rect,annotation,page,value=>model.resolve(value));
    const location = watermark?.pageRect ?? rect;
    if(!isBox(location))throw new Error('无效的 PDF 批注位置。');
    const dx = command.x - Math.min(location[0], location[2]);
    const dy = command.y - Math.min(location[1], location[3]);
    if (watermark) {
        const [a,b,c,d] = watermark.toMedia;
        const [xx,xy,yx,yy,x,y] = watermark.matrix;
        if (xx===undefined || xy===undefined || yx===undefined || yy===undefined || x===undefined || y===undefined)
            throw new Error('The PDF watermark requires six matrix coefficients');
        const matrix = [xx,xy,yx,yy,x+a*dx+c*dy,y+b*dx+d*dy];
        if (!matrix.every(Number.isFinite)) throw new RangeError('PDF watermark position is outside representable page coordinates');
        entries.FixedPrint = { kind:'dict',entries:{...watermark.fixed.entries,Matrix:matrix} };
    }
    const translate = (points: PdfValue) => {
        const values = pdfNumberArray(model.resolve(points));
        if (!values || values.length % 2 !== 0) throw new TypeError('The PDF annotation has malformed coordinate pairs');
        const moved = values.map((value, index) => value + (index % 2 === 0 ? dx : dy));
        if (!moved.every(Number.isFinite)) throw new RangeError('PDF annotation position is outside representable page coordinates');
        return moved;
    };
    for (const key of ['Rect', 'QuadPoints', 'L', 'Vertices', 'CL']) if (entries[key] !== undefined) entries[key] = translate(entries[key]);
    if (entries.InkList !== undefined) {
        const paths = model.resolve(entries.InkList);
        if (!Array.isArray(paths)) throw new TypeError('The PDF annotation has an invalid ink path');
        entries.InkList = paths.map(translate);
    }
    if (entries.Path !== undefined && subtype && supportsPdfAnnotationPath(model,subtype)) {
        const path = readPdfAnnotationPath(entries.Path,value => model.resolve(value));
        if (!path) throw new TypeError('The PDF annotation has a malformed Path');
        entries.Path = path.map(translate);
    }
    return { ref: annotation.ref, entries };
}
