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
import { isList } from '@mokrew/contracts/field-values';
import { normalizedBox } from './pdfRedactionCoverage.js';
import type { PdfDocumentModel } from '../document/pdfDocumentModel.js';
import type { PdfDictValue, PdfValue, PdfRefValue } from '@mokrew/document/pdf/syntax/pdfValues';
import { setPdfNormalAppearance } from './pdfSessionMutationValues.js';
import { pdfAuthoredContentDraft } from './pdfAuthoredContentDraft.js';
import { validatePdfTextString } from './pdfEditingValidation.js';
import { pdfRedactionPath, pdfRedactionPolygons } from '../geometry/pdfRedactionGeometry.js';
import { encodeFormValue } from './pdfTextAppearanceEditing.js';
import { pdfAnnotationTimestampEntries } from './pdfAnnotationReviewEditing.js';

export type RedactionCommand = {
    x?:number; y?:number; width?:number; height?:number;
    text?:string; color?:number[]; fillColor?:number[]; opacity?:number;
    quadPoints?:number[]|null; overlayText?:string|null; repeatOverlayText?:boolean;
    defaultAppearance?:string|null; justification?:number|null;
    createdAt?:string; modifiedAt?:string;
};
type WriteContext = {
    command:RedactionCommand; annotationRef:PdfRefValue;
    nextRef:()=>PdfRefValue; addObject:(ref:PdfRefValue,value:PdfValue)=>void;
};
type Rect = [number,number,number,number];

export function validatePdfRedactAnnotationCommand(command: RedactionCommand, { update = false } = {}) {
    const geometryKeys = ['x', 'y', 'width', 'height'] as const;
    const hasGeometry = geometryKeys.some((key) => command[key] !== undefined);
    if (!update || hasGeometry) {
        if (geometryKeys.some((key) => !Number.isFinite(command[key]))) {
            throw new TypeError('PDF Redact annotation geometry requires finite x, y, width, and height');
        }
        if (command.width===undefined || command.height===undefined || command.width <= 0 || command.height <= 0) {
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

export function pdfRedactAnnotationStyle(command: RedactionCommand, entries: Record<string, PdfValue> = {}) {
    const {x,y,width,height}=command;
    let rect:Rect;
    if(x===undefined) rect=normalizedRect(entries.Rect);
    else {
        if(y===undefined||width===undefined||height===undefined) throw new TypeError('Incomplete PDF redaction geometry');
        rect=[x,y,x+width,y+height];
    }
    return Object.freeze({
        rect,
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
            : (typeof entries.Q==='number' && Number.isSafeInteger(entries.Q) ? entries.Q : undefined),
    });
}

/**
 * Draws an unapplied redaction mark. The stored interior color belongs to the
 * future apply-redactions operation and is intentionally not painted here.
 */
export function createPdfRedactAnnotationAppearanceStream(style: ReturnType<typeof pdfRedactAnnotationStyle>) {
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

export function addPdfRedactAnnotation({ command, annotationRef, pageRef, nextRef, addObject }: WriteContext & {pageRef:PdfRefValue}) {
    const style = pdfRedactAnnotationStyle(command);
    const appearanceRef = nextRef();
    addObject(appearanceRef, createPdfRedactAnnotationAppearanceStream(style));
    addObject(annotationRef, dict({
        Type: name('Annot'), Subtype: name('Redact'), Rect: style.rect,
        ...(style.text ? { Contents: encodeFormValue(style.text) } : {}), F: 4,
        C: [...style.color], IC: [...style.fillColor], CA: style.opacity,
        ...(style.quadPoints ? { QuadPoints: pdfRedactionPolygons(style.rect, style.quadPoints).flat(2) } : {}),
        ...(style.overlayText ? { OverlayText: encodeFormValue(style.overlayText) } : {}),
        ...(typeof style.repeatOverlayText === 'boolean' ? { Repeat: style.repeatOverlayText } : {}),
        ...(style.defaultAppearance ? { DA: style.defaultAppearance } : {}),
        ...(typeof style.justification === 'number' ? { Q: style.justification } : {}),
        P: pageRef, AP: dict({ N: appearanceRef }), ...pdfAnnotationTimestampEntries(command),
    }));
}

export function updatePdfRedactAnnotation({ model, command, entries, annotationRef, nextRef, addObject }: WriteContext & {model:PdfDocumentModel; entries:PdfDictValue['entries']}) {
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

function validateRedactQuadPoints(value: readonly number[]) {
    if (!isList(value) || value.length === 0 || value.length % 8 !== 0
        || value.some((item) => !Number.isFinite(item))) {
        throw new TypeError('PDF Redact annotation QuadPoints must contain one or more groups of eight finite coordinates');
    }
    for (let index = 0; index < value.length; index += 8) {
        const points = value.slice(index, index + 8);
        const xs = points.filter((_,i)=>i%2===0);
        const ys = points.filter((_,i)=>i%2===1);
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

function cloneOptionalArray(value: PdfValue | undefined) {
    return isList(value) ? [...value] : undefined;
}

function assignOptionalEntry(entries: Record<string, PdfValue>, key: string, value: PdfValue | undefined) {
    if (value === undefined || value === null || value === '') delete entries[key];
    else entries[key] = isList(value) ? [...value] : value;
}

function normalizedRect(value: PdfValue | undefined): Rect {
    const rect=normalizedBox(value);
    if (!rect) throw new Error('PDF Redact annotation has no editable Rect');
    return rect;
}

function validateRgb(value: readonly number[], label: string) {
    if (!isList(value) || value.length !== 3
        || value.some((item) => !Number.isFinite(item) || item < 0 || item > 1)) {
        throw new TypeError(`PDF Redact annotation ${label} must contain three numbers from 0 through 1`);
    }
}

function rgb(value: PdfValue | undefined, fallback: number[]) {
    return isList(value) && value.length === 3 && value.every((c): c is number=>typeof c==="number"&&Number.isFinite(c))
        ? [...value]
        : [...fallback];
}

function name(value: string) { return { kind: 'name' as const, value }; }
function dict(entries: Record<string, PdfValue>): PdfDictValue { return { kind: 'dict' as const, entries }; }
function formatNumber(value: number) { return Number.isInteger(value) ? String(value) : String(Number(value.toFixed(6))); }
