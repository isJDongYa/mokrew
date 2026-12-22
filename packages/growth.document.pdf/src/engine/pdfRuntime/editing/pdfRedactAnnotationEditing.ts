import type { PdfEditParameters } from '../pdfTypes.js';
import type { PdfDictValue, PdfValue } from '@mokrew/document/pdf/syntax/pdfValues';
import { setPdfNormalAppearance } from './pdfSessionMutationValues.js';
import { pdfAuthoredContentDraft } from './pdfAuthoredContentDraft.js';
import { validatePdfTextString } from './pdfEditingValidation.js';
import { pdfRedactionPath, pdfRedactionPolygons } from '../geometry/pdfRedactionGeometry.js';
import { encodeFormValue } from './pdfTextAppearanceEditing.js';
import { pdfAnnotationTimestampEntries } from './pdfAnnotationReviewEditing.js';

export function validatePdfRedactAnnotationCommand(command: PdfEditParameters, { update = false } = {}) {
    const geometryKeys = ['x', 'y', 'width', 'height'];
    const hasGeometry = geometryKeys.some((key) => command[key] !== undefined);
    if (!update || hasGeometry) {
        if (geometryKeys.some((key) => !Number.isFinite(command[key]))) {
            throw new TypeError('PDF Redact annotation geometry requires finite x, y, width, and height');
        }
        if (command.width <= 0 || command.height <= 0) {
            throw new RangeError('PDF Redact annotation size must be positive');
        }
    }
    if (command.text !== undefined) {
        if (typeof command.text !== 'string') throw new TypeError('PDF Redact annotation text must be a string');
        validatePdfTextString(command.text);
    }
    if (command.color !== undefined) validateRgb(command.color, 'color');
    if (command.fillColor !== undefined) validateRgb(command.fillColor, 'fill color');
    if (command.opacity !== undefined
        && (!Number.isFinite(command.opacity) || command.opacity < 0 || command.opacity > 1)) {
        throw new RangeError('PDF Redact annotation opacity must be from 0 through 1');
    }
    if (command.quadPoints !== undefined && command.quadPoints !== null) {
        validateRedactQuadPoints(command.quadPoints);
    }
    if (command.overlayText !== undefined && command.overlayText !== null) {
        if (typeof command.overlayText !== 'string') {
            throw new TypeError('PDF Redact annotation overlay text must be a string or null');
        }
        validatePdfTextString(command.overlayText);
    }
    if (command.repeatOverlayText !== undefined && typeof command.repeatOverlayText !== 'boolean') {
        throw new TypeError('PDF Redact annotation repeat overlay text must be a boolean');
    }
    if (command.defaultAppearance !== undefined && command.defaultAppearance !== null) {
        validateDefaultAppearance(command.defaultAppearance);
    }
    if (command.justification !== undefined && command.justification !== null
        && (!Number.isSafeInteger(command.justification) || command.justification < 0 || command.justification > 2)) {
        throw new RangeError('PDF Redact annotation justification must be 0, 1, 2, or null');
    }
    if (update && !hasGeometry && command.text === undefined && command.color === undefined
        && command.fillColor === undefined && command.opacity === undefined && command.quadPoints === undefined
        && command.overlayText === undefined && command.repeatOverlayText === undefined
        && command.defaultAppearance === undefined && command.justification === undefined) {
        throw new TypeError('PDF Redact update must change geometry, text, style, QuadPoints, or overlay-text properties');
    }
}

export function pdfRedactAnnotationStyle(command: PdfEditParameters, entries: Record<string, any> = {}) {
    return Object.freeze({
        rect: command.x === undefined
            ? normalizedRect(entries.Rect)
            : [command.x, command.y, command.x + command.width, command.y + command.height],
        text: command.text ?? (typeof entries.Contents === 'string' ? entries.Contents : ''),
        color: command.color ?? rgb(entries.C, [0.85, 0.1, 0.1]),
        fillColor: command.fillColor ?? rgb(entries.IC, [0, 0, 0]),
        opacity: command.opacity ?? (typeof entries.CA === 'number' ? entries.CA : 0.85),
        quadPoints: command.quadPoints !== undefined
            ? cloneOptionalArray(command.quadPoints)
            : cloneOptionalArray(entries.QuadPoints),
        overlayText: command.overlayText !== undefined
            ? command.overlayText
            : (typeof entries.OverlayText === 'string' ? entries.OverlayText : undefined),
        repeatOverlayText: command.repeatOverlayText !== undefined
            ? command.repeatOverlayText
            : (typeof entries.Repeat === 'boolean' ? entries.Repeat : undefined),
        defaultAppearance: command.defaultAppearance !== undefined
            ? command.defaultAppearance
            : (typeof entries.DA === 'string' ? entries.DA : undefined),
        justification: command.justification !== undefined
            ? command.justification
            : (Number.isSafeInteger(entries.Q) ? entries.Q : undefined),
    });
}

/**
 * Draws an unapplied redaction mark. The stored interior color belongs to the
 * future apply-redactions operation and is intentionally not painted here.
 */
export function createPdfRedactAnnotationAppearanceStream(style: Record<string, any>) {
    const width = style.rect[2] - style.rect[0];
    const height = style.rect[3] - style.rect[1];
    const color = style.color.map(formatNumber).join(' ');
    const [left, bottom] = style.rect;
    const polygons = pdfRedactionPolygons(style.rect, style.quadPoints);
    const commands = ['q', '/GS0 gs', `${color} RG`, '1.5 w', '[4 2] 0 d',
        ...polygons.map(points => pdfRedactionPath(points, left, bottom) + '\nS'), 'Q'];
    return pdfAuthoredContentDraft(commands.join('\n'), {
        Type: name('XObject'), Subtype: name('Form'), FormType: 1,
        BBox: [0, 0, width, height],
        Group: dict({ S: name('Transparency'), I: true, K: false }),
        Resources: dict({
            ExtGState: dict({ GS0: dict({ Type: name('ExtGState'), CA: style.opacity, ca: style.opacity }) }),
        }),
    });
}

export function addPdfRedactAnnotation({ command, annotationRef, pageRef, nextRef, addObject }: Record<string, any>) {
    const style = pdfRedactAnnotationStyle(command);
    const appearanceRef = nextRef();
    addObject(appearanceRef, createPdfRedactAnnotationAppearanceStream(style));
    addObject(annotationRef, dict({
        Type: name('Annot'), Subtype: name('Redact'), Rect: style.rect,
        ...(style.text ? { Contents: encodeFormValue(style.text) } : {}), F: 4,
        C: [...style.color], IC: [...style.fillColor], CA: style.opacity,
        ...(style.quadPoints ? { QuadPoints: pdfRedactionPolygons(style.rect!, style.quadPoints).flat(2) } : {}),
        ...(style.overlayText ? { OverlayText: encodeFormValue(style.overlayText) } : {}),
        ...(typeof style.repeatOverlayText === 'boolean' ? { Repeat: style.repeatOverlayText } : {}),
        ...(style.defaultAppearance ? { DA: style.defaultAppearance } : {}),
        ...(typeof style.justification === 'number' ? { Q: style.justification } : {}),
        P: pageRef, AP: dict({ N: appearanceRef }), ...pdfAnnotationTimestampEntries(command),
    }));
}

export function updatePdfRedactAnnotation({ model, command, entries, annotationRef, nextRef, addObject }: Record<string, any>) {
    const style = pdfRedactAnnotationStyle(command, entries);
    Object.assign(entries, { Rect: style.rect, C: [...style.color], IC: [...style.fillColor], CA: style.opacity });
    if (command.text !== undefined) {
        if (style.text) entries.Contents = encodeFormValue(style.text);
        else delete entries.Contents;
    }
    assignOptionalEntry(entries, 'QuadPoints', style.quadPoints);
    if (command.overlayText !== undefined) assignOptionalEntry(entries, 'OverlayText', style.overlayText ? encodeFormValue(style.overlayText) : style.overlayText);
    assignOptionalEntry(entries, 'Repeat', style.repeatOverlayText);
    assignOptionalEntry(entries, 'DA', style.defaultAppearance);
    assignOptionalEntry(entries, 'Q', style.justification);
    const appearanceRef = nextRef();
    addObject(appearanceRef, createPdfRedactAnnotationAppearanceStream(style));
    setPdfNormalAppearance(model, entries, appearanceRef);
    addObject(annotationRef, dict(entries));
}

function validateRedactQuadPoints(value: any[]) {
    if (!Array.isArray(value) || value.length === 0 || value.length % 8 !== 0
        || value.some((item) => !Number.isFinite(item))) {
        throw new TypeError('PDF Redact annotation QuadPoints must contain one or more groups of eight finite coordinates');
    }
    for (let index = 0; index < value.length; index += 8) {
        const points = value.slice(index, index + 8);
        const xs = [points[0], points[2], points[4], points[6]];
        const ys = [points[1], points[3], points[5], points[7]];
        if (Math.max(...xs) <= Math.min(...xs) || Math.max(...ys) <= Math.min(...ys)) {
            throw new RangeError('PDF Redact annotation QuadPoints must have positive width and height');
        }
    }
}

function validateDefaultAppearance(value: string) {
    if (typeof value !== 'string' || value.length > 4_096 || /[^\t\n\r\x20-\x7e]/u.test(value)) {
        throw new TypeError('PDF Redact annotation default appearance must be an ASCII PDF appearance program of at most 4096 characters or null');
    }
}

function cloneOptionalArray(value: any[]) {
    return Array.isArray(value) ? [...value] : undefined;
}

function assignOptionalEntry(entries: Record<string, PdfValue>, key: string, value: PdfValue | undefined) {
    if (value === undefined || value === null || value === '') delete entries[key];
    else entries[key] = Array.isArray(value) ? [...value] : value;
}

function normalizedRect(value: any[]): number[] | null {
    if (!Array.isArray(value) || value.length !== 4 || value.some((item) => !Number.isFinite(item))) {
        throw new Error('PDF Redact annotation has no editable Rect');
    }
    return [
        Math.min(value[0], value[2]), Math.min(value[1], value[3]),
        Math.max(value[0], value[2]), Math.max(value[1], value[3]),
    ];
}

function validateRgb(value: any[], label: string) {
    if (!Array.isArray(value) || value.length !== 3
        || value.some((item) => !Number.isFinite(item) || item < 0 || item > 1)) {
        throw new TypeError(`PDF Redact annotation ${label} must contain three numbers from 0 through 1`);
    }
}

function rgb(value: any[], fallback: number[]) {
    return Array.isArray(value) && value.length === 3 && value.every(Number.isFinite)
        ? [...value]
        : [...fallback];
}

function name(value: string) { return { kind: 'name' as const, value }; }
function dict(entries: Record<string, PdfValue>): PdfDictValue { return { kind: 'dict' as const, entries }; }
function formatNumber(value: number) { return Number.isInteger(value) ? String(value) : String(Number(value.toFixed(6))); }
