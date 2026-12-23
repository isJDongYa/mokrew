import type { PdfEditParameters } from '../pdfTypes.js';
import { readPdfAnnotationMeasurement } from '../document/pdfAnnotationMeasurement.js';
import { pdfDict as dict, pdfName as name } from '@mokrew/document/pdf/syntax/pdfObjectValues';

export function validateAnnotationCalibration(calibration: unknown, shapeType: string) {
    const { unit, unitPerPoint } = (calibration ?? {}) as Record<string, any>;
    if (!['Line', 'Polygon', 'PolyLine'].includes(shapeType) || typeof unit !== 'string' || !/^[a-z][a-z0-9-]{0,11}$/iu.test(unit)
        || !Number.isFinite(unitPerPoint) || unitPerPoint <= 0 || unitPerPoint > 1_000_000 || unitPerPoint < 0.000001) {
        throw new RangeError('PDF calibration requires a line or polygon, a unit abbreviation and a positive scale');
    }
}

export function pdfShapeMeasurement(command: PdfEditParameters, entries: Record<string, any>, shapeType: any, geometry: any,resolve: (...args: any[]) => any) {
    const calibration = command.calibration;
    const numberFormat = (U: string, C: number) => dict({ Type: name('NumberFormat'), U, C, D: 10000 });
    const measure = calibration ? dict({ Type: name('Measure'), Subtype: name('RL'), R: `72 pt = ${Number((calibration.unitPerPoint * 72).toPrecision(12))} ${calibration.unit}`,
        X: [numberFormat(calibration.unit, calibration.unitPerPoint)], D: [numberFormat(calibration.unit, 1)], A: [numberFormat(calibration.unit + '^2', 1)] }) : entries.Measure;
    const parsed = readPdfAnnotationMeasurement(measure, shapeType, geometry,resolve);
    if (calibration && !parsed) throw new RangeError('PDF measurement result is outside representable values');
    const formatted=parsed?.formatted;
    if (formatted && /^[ -~]+$/u.test(formatted)) return {measure,label:formatted};
    return parsed && /^[a-z0-9^-]+$/iu.test(parsed.unit) ? { measure, label: `${Number(parsed.value.toPrecision(8))} ${parsed.unit}` } : undefined;
}

export function appendPdfMeasurementCaption(commands: string[], style: Record<string, any>, width: number, height: number) {
    if (!style.measurement) return {};
    const caption = style.measurement.label;
    commands.push('0.13 0.18 0.24 rg', '/GS0 gs', 'BT /FMeasure 10 Tf',
        `1 0 0 1 ${Math.max(2, width / 2 - caption.length * 2.6).toFixed(4)} ${Math.max(2, height - 13).toFixed(4)} Tm`, `(${caption.replace(/[()\\]/gu,'\\$&')}) Tj`, 'ET');
    return { Font: dict({ FMeasure: dict({ Type: name('Font'), Subtype: name('Type1'), BaseFont: name('Helvetica'), Encoding: name('WinAnsiEncoding') }) }) };
}
