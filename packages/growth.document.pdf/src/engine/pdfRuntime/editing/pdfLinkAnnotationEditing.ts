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
import { itemAt, isList } from '@mokrew/contracts/field-values';
import { type Link, type LinkTarget } from './pdfAnnotationCommands.js';
import type { PdfDictValue, PdfRefValue, PdfValue } from '@mokrew/document/pdf/syntax/pdfValues';
import { validateCurrentPageNumber } from './pdfPageSequence.js';

const SAFE_URI_SCHEMES = new Set(['https:', 'http:', 'mailto:']);

export function validatePdfLinkAnnotationCommand(command: Link, { pageCount, update = false, namedDestinationNames = new Set<string>() }: { pageCount: number; update?: boolean; namedDestinationNames?: Set<string> }) {
    const values = [command.x, command.y, command.width, command.height];
    const hasGeometry = values.some((value) => value !== undefined);
    if (!update || hasGeometry) {
        if (values.some((value) => !Number.isFinite(value))) {
            throw new TypeError('PDF Link annotation geometry requires finite x, y, width, and height');
        }
        if ((command.width ?? 0) <= 0 || (command.height ?? 0) <= 0) {
            throw new RangeError('PDF Link annotation size must be positive');
        }
    }
    const quad = command.quadPoints;
    const hasQuadPoints = quad !== undefined;
    if (hasQuadPoints) validatePdfLinkQuadPoints(quad);
    if (command.x !== undefined && hasQuadPoints) {
        const bounds = pdfLinkQuadPointsRect(quad);
        const epsilon = 0.001;
        if (itemAt(bounds, 0) < command.x - epsilon || itemAt(bounds, 1) < command.y - epsilon
            || itemAt(bounds, 2) > command.x + command.width + epsilon || itemAt(bounds, 3) > command.y + command.height + epsilon) {
            throw new RangeError('PDF Link QuadPoints must be contained by the annotation rectangle');
        }
    }
    if (command.target !== undefined) validatePdfLinkTarget(command.target, pageCount, namedDestinationNames);
    if (!update && command.target === undefined) throw new TypeError('PDF Link annotation requires a target');
    if (update && !hasGeometry && !hasQuadPoints && command.target === undefined) {
        throw new TypeError('PDF Link update must change geometry, QuadPoints, or target');
    }
}

export function createPdfLinkAnnotationEntries(command: Link & import('./pdfAnnotationCommands.js').AnnotationBox & { target: LinkTarget }, pageRef: PdfRefValue, pages: import('@mokrew/document/pdf/syntax/pdfValues').ParsedPdfPage[]) {
    return {
        Type: name('Annot'),
        Subtype: name('Link'),
        Rect: [command.x, command.y, command.x + command.width, command.y + command.height],
        Border: [0, 0, 0],
        H: name('I'),
        F: 4,
        P: pageRef,
        ...(command.quadPoints ? { QuadPoints: [...command.quadPoints] } : {}),
        ...pdfLinkTargetEntries(command.target, pages),
    };
}

export function updatePdfLinkAnnotationEntries(source: Record<string, PdfValue>, command: Link, pages: import('../pdfTypes.js').PdfPageModel[]) {
    const entries = { ...source };
    if (command.x !== undefined) entries.Rect = [command.x, command.y, command.x + command.width, command.y + command.height];
    if (command.quadPoints !== undefined) {
        entries.QuadPoints = [...command.quadPoints];
        if (command.x === undefined) entries.Rect = pdfLinkQuadPointsRect(command.quadPoints);
    }
    if (command.target !== undefined) {
        Object.assign(entries, pdfLinkTargetEntries(command.target, pages));
        if (command.target.kind === 'uri') delete entries.Dest;
        else delete entries.A;
    }
    return entries;
}

function validatePdfLinkQuadPoints(value: number[]) {
    if (!isList(value) || value.length < 8 || value.length % 8 !== 0
        || value.some((coordinate) => !Number.isFinite(coordinate))) {
        throw new TypeError('PDF Link QuadPoints must contain one or more groups of eight finite coordinates');
    }
    for (let offset = 0; offset < value.length; offset += 8) {
        const quad = value.slice(offset, offset + 8);
        const xs = quad.filter((_item, index) => index % 2 === 0);
        const ys = quad.filter((_item, index) => index % 2 === 1);
        if (Math.max(...xs) <= Math.min(...xs) || Math.max(...ys) <= Math.min(...ys)) {
            throw new RangeError('PDF Link QuadPoints must describe non-zero quadrilaterals');
        }
    }
}

function pdfLinkQuadPointsRect(value: number[]) {
    const xs = value.filter((_item: unknown, index: number) => index % 2 === 0);
    const ys = value.filter((_item: unknown, index: number) => index % 2 === 1);
    return [Math.min(...xs), Math.min(...ys), Math.max(...xs), Math.max(...ys)];
}

function validatePdfLinkTarget(target: LinkTarget, pageCount: number, namedDestinationNames: Set<string>) {
    if (!target || typeof target !== 'object' || isList(target)) {
        throw new TypeError('PDF Link annotation requires a target');
    }
    if (target.kind === 'page') {
        validateCurrentPageNumber(target.pageNumber, pageCount);
        return;
    }
    if (target.kind === 'named') {
        if (typeof target.name !== 'string' || target.name.trim() !== target.name || target.name.length === 0) {
            throw new TypeError('PDF Link named destination must be a non-empty string');
        }
        if (!namedDestinationNames.has(target.name)) {
            throw new RangeError(`PDF Link named destination was not found: ${target.name}`);
        }
        return;
    }
    if (target.kind !== 'uri' || typeof target.uri !== 'string' || !target.uri.trim()) {
        throw new TypeError('PDF Link annotation target must be a URI or page');
    }
    if (/\p{Surrogate}/u.test(target.uri)) throw new TypeError('PDF Link annotation URI contains an invalid Unicode scalar value');
    let uri: URL;
    try { uri = new URL(target.uri); }
    catch { throw new TypeError('PDF Link annotation URI must be absolute'); }
    if (!SAFE_URI_SCHEMES.has(uri.protocol.toLocaleLowerCase('und'))) {
        throw new Error(`PDF Link annotation URI scheme is unsafe: ${uri.protocol}`);
    }
}

function pdfLinkTargetEntries(target: LinkTarget, pages: import('../pdfTypes.js').PdfPageModel[]): Record<string, PdfValue> {
    if (target.kind === 'uri') return { A: dict({ S: name('URI'), URI: target.uri }) };
    if (target.kind === 'named') return { Dest: target.name };
    const page = pages[target.pageNumber - 1];
    if (!page?.pageRef) throw new Error('PDF Link destination page is not an editable indirect object');
    return { Dest: [page.pageRef, name('Fit')] };
}

function name(value: string) { return { kind: 'name' as const, value }; }
function dict(entries: Record<string, PdfValue>): PdfDictValue { return { kind: 'dict' as const, entries }; }
