import type { PdfEnvironment } from '../pdfTypes.js';
import type { PdfShadingSnapshot } from '../pdfTypes.js';
import type { PdfDictValue, PdfIndirectObject, PdfValue } from '@mokrew/document/pdf/syntax/pdfValues';
import { pdfArrayValue, pdfDictFromValue, pdfDictValue, pdfNameValue, pdfNumberArray, pdfNumericValue, pdfStreamFromValue, resolvePdfValue, } from '@mokrew/document/pdf/syntax/pdfValueAccessors';
import { colorFromPdfPaintingSpace } from '../color/pdfColorspaces.js';
import { pdfColorComponentCount } from '../color/pdfColorComponents.js';
import { IDENTITY_PDF_MATRIX, multiplyPdfMatrix } from '../geometry/pdfGeometry.js';
import { resolvePdfMeshShading } from './pdfMeshShadings.js';
import { createPdfShadingColorContext, pdfShadingGradientStops, resolvePdfShadingColorSpace } from './pdfShadingColors.js';
function pdfBooleanPair(value: unknown): [boolean, boolean] {
    const values = pdfArrayValue(value);
    return [
        typeof values[0] === 'boolean' ? values[0] : false,
        typeof values[1] === 'boolean' ? values[1] : false,
    ];
}
function functionShading(objects: Map<string, PdfIndirectObject>, dict: PdfDictValue, functionValue: PdfValue, resources: PdfDictValue | null, metadata: Pick<PdfShadingSnapshot,'bbox'>, environmentBonds: PdfEnvironment | undefined, renderingIntent: string | undefined) {
    const space = resolvePdfShadingColorSpace(objects, pdfDictValue(objects, dict, 'ColorSpace'), resources!, environmentBonds, renderingIntent);
    const domain = pdfNumberArray(pdfDictValue(objects, dict, 'Domain')) ?? [0, 1, 0, 1];
    const matrix = pdfNumberArray(pdfDictValue(objects, dict, 'Matrix')) ?? [1, 0, 0, 1, 0, 0];
    if (!space || domain.length !== 4 || domain[0]! >= domain[1]! || domain[2]! >= domain[3]! || matrix.length !== 6) return null;
    const context = createPdfShadingColorContext(objects, environmentBonds, renderingIntent);
    const side = 48;
    const rgba = Buffer.alloc(side * side * 4, 255);
    for (let row = 0; row < side; row++) {
        const y = domain[3]! - (row + 0.5) * (domain[3]! - domain[2]!) / side;
        for (let col = 0; col < side; col++) {
            const x = domain[0]! + (col + 0.5) * (domain[1]! - domain[0]!) / side;
            const values = context.evaluateFunction(functionValue, [x,y]);
            if (!values) return null;
            const rgb = colorFromPdfPaintingSpace(context, space, values);
            const position = (row * side + col) * 4;
            for (let channel = 0; channel < 3; channel++) {
                rgba[position + channel] = Math.round(255 * Math.max(0, Math.min(1, rgb[channel]!)));
            }
        }
    }
    return { kind: 'function' as const, matrix:matrix as [number,number,number,number,number,number], domain:domain as [number,number,number,number], width: side, height: side, rgba: rgba.toString('base64'), interpolate: true, ...metadata };
}
export function resolvePdfShading(objects: Map<string, PdfIndirectObject>, value: PdfValue | undefined, resources: PdfDictValue | null, environmentBonds?: PdfEnvironment | undefined, renderingIntent?: string): PdfShadingSnapshot | null {
    const resolved = resolvePdfValue(objects, value);
    const dict = pdfStreamFromValue(resolved)?.dict ?? pdfDictFromValue(resolved);
    if (!dict) {
        return null;
    }
    const shadingType = pdfNumericValue(pdfDictValue(objects, dict, 'ShadingType'));
    const bbox = pdfNumberArray(pdfDictValue(objects, dict, 'BBox'));
    const metadata = bbox?.length === 4 ? { bbox: bbox as [number, number, number, number] } : {};
    if (shadingType!>=4 && shadingType!<=7) {
        try {
            const mesh=resolvePdfMeshShading(objects,value,resources,environmentBonds,renderingIntent);
            return mesh && {...mesh,...metadata};
        } catch { return null; }
    }
    const functionValue = pdfDictValue(objects, dict, 'Function');
    if (typeof functionValue === 'undefined') {
        return null;
    }
    if (shadingType === 1) return functionShading(objects, dict, functionValue, resources, metadata, environmentBonds, renderingIntent);
    const coords = pdfNumberArray(pdfDictValue(objects, dict, 'Coords')) ?? [];
    const extend = pdfBooleanPair(pdfDictValue(objects, dict, 'Extend'));
    const domain = pdfNumberArray(pdfDictValue(objects, dict, 'Domain')) ?? [0,1];
    if (domain.length !== 2 || !Number.isFinite(domain[1]!-domain[0]!)) return null;
    const stops = pdfShadingGradientStops(objects, pdfDictValue(objects, dict, 'ColorSpace'), functionValue, resources, domain, environmentBonds, renderingIntent);
    if (!stops || stops.length < 2) {
        return null;
    }
    if (shadingType === 2 && coords.length >= 4) {
        return {
            kind: 'axial',
            coords: coords.slice(0, 4) as [number, number, number, number],
            extend,
            stops,
            ...metadata,
        };
    }
    if (shadingType === 3 && coords.length >= 6) {
        return {
            kind: 'radial',
            coords: coords.slice(0, 6) as [number, number, number, number, number, number],
            extend,
            stops,
            ...metadata,
        };
    }
    return null;
}
export function resolvePdfShadingPattern(objects: Map<string, PdfIndirectObject>, value: PdfValue | undefined, resources: PdfDictValue | null, environmentBonds?: PdfEnvironment | undefined, renderingIntent?: string, baseCtm = IDENTITY_PDF_MATRIX): PdfShadingSnapshot | null {
    const dict = pdfDictFromValue(resolvePdfValue(objects, value));
    if (!dict || pdfNumericValue(pdfDictValue(objects, dict, 'PatternType')) !== 2) {
        return null;
    }
    const ext = pdfDictFromValue(pdfDictValue(objects, dict, 'ExtGState'));
    const intent = ext && pdfNameValue(pdfDictValue(objects, ext, 'RI'));
    const original = pdfDictValue(objects, dict, 'Shading');
    const shading = resolvePdfShading(objects, original, resources, environmentBonds, intent ?? renderingIntent);
    if (!shading) return null;
    const matrix = pdfNumberArray(pdfDictValue(objects, dict, 'Matrix'));
    const paint: NonNullable<PdfShadingSnapshot['patternPaint']> = { ctm: multiplyPdfMatrix(baseCtm, matrix?.length === 6 ? matrix : IDENTITY_PDF_MATRIX) };
    const shadingDictionary=pdfStreamFromValue(original)?.dict ?? pdfDictFromValue(original);
    const background=pdfNumberArray(pdfDictValue(objects,shadingDictionary,'Background'));
    if (background) {
        const space=resolvePdfShadingColorSpace(objects,pdfDictValue(objects,shadingDictionary,'ColorSpace'),resources!,environmentBonds,intent ?? renderingIntent);
        if (space && background.length===pdfColorComponentCount(space)) {
            paint.background=colorFromPdfPaintingSpace(createPdfShadingColorContext(objects,environmentBonds,intent ?? renderingIntent),space,background);
        }
    }
    if (ext) {
        const alpha = pdfNumericValue(pdfDictValue(objects, ext, 'ca'));
        if (typeof alpha === 'number') paint.alpha = Math.max(0, Math.min(1, alpha));
    }
    return { ...shading, patternPaint: paint };
}
