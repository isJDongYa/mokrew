import type { PdfEditParameters } from '../pdfTypes.js';
import type { PdfDictValue, PdfValue } from '@mokrew/document/pdf/syntax/pdfValues';
import { checkedPdfTimestamp } from '../syntax/pdfDate.js';
import { pdfAuthoredContentDraft } from './pdfAuthoredContentDraft.js';
import { pdfImportedImage } from './pdfImageReplacement.js';
import { isPdfName } from '@mokrew/document/pdf/syntax/pdfValues';
import { validatePdfTextString } from './pdfEditingValidation.js';

export const PDF_STANDARD_STAMP_NAMES = Object.freeze([
    'Approved', 'Experimental', 'NotApproved', 'AsIs', 'Expired',
    'NotForPublicRelease', 'Confidential', 'Final', 'Sold', 'Departmental',
    'ForComment', 'TopSecret', 'Draft', 'ForPublicRelease',
]);

export function validatePdfStampAnnotationCommand(command: PdfEditParameters, { update = false } = {}) {
    const geometry = ['x', 'y', 'width', 'height'];
    const hasGeometry = geometry.some((key) => command[key] !== undefined);
    if (!update || hasGeometry) {
        if (geometry.some((key) => !Number.isFinite(command[key]))) {
            throw new TypeError('PDF Stamp annotation geometry requires finite x, y, width, and height');
        }
        if (command.width <= 0 || command.height <= 0) {
            throw new RangeError('PDF Stamp annotation size must be positive');
        }
    }
    if (command.stampName === 'Custom' && !update) {
        if (command.mimeType !== 'image/png') throw new TypeError('A custom stamp requires a PNG image');
        pdfImportedImage(command);
    } else {
        if (!update || command.stampName !== undefined) validateStampName(command.stampName);
        if (command.dataBase64 !== undefined || command.mimeType !== undefined)
            throw new TypeError('A stamp image can only be supplied on creation of a custom stamp');
    }
    if (command.text !== undefined && typeof command.text !== 'string') {
        throw new TypeError('PDF Stamp annotation text must be a string');
    }
    if (command.text !== undefined) validatePdfTextString(command.text);
    if (!update && command.authorName !== undefined) {
        if (typeof command.authorName !== 'string' || !command.authorName.trim()) throw new TypeError('PDF Stamp author must be a name');
        validatePdfTextString(command.authorName);
    }
    if (!update) for (const value of [command.createdAt,command.modifiedAt]) {
        if (value !== undefined) checkedPdfTimestamp(value);
    }
    if (command.color !== undefined) validateRgb(command.color);
    if (command.opacity !== undefined && (!Number.isFinite(command.opacity) || command.opacity < 0 || command.opacity > 1)) {
        throw new RangeError('PDF Stamp annotation opacity must be from 0 through 1');
    }
    if (update && !hasGeometry && command.stampName === undefined && command.text === undefined
        && command.color === undefined && command.opacity === undefined) {
        throw new TypeError('PDF Stamp update must change geometry, stampName, text, color, or opacity');
    }
}

export function pdfStampAnnotationStyle(command: PdfEditParameters, entries: Record<string, any> = {}) {
    const rect = command.x === undefined
        ? normalizedRect(entries.Rect)
        : [command.x, command.y, command.x + command.width, command.y + command.height];
    const stampName = command.stampName ?? (isPdfName(entries.Name) ? entries.Name.value : 'Draft');
    if (stampName !== 'Custom') validateStampName(stampName);
    else if (!command.dataBase64 && (!entries.AP || command.color !== undefined || command.opacity !== undefined))
        throw new Error('Custom stamps require their saved appearance. Change the template for a different color or opacity.');
    return Object.freeze({
        rect,
        stampName,
        text: command.text ?? (typeof entries.Contents === 'string' ? entries.Contents : ''),
        color: command.color ?? rgb(entries.C, [0.8, 0.15, 0.12]),
        opacity: command.opacity ?? (typeof entries.CA === 'number' ? entries.CA : 1),
    });
}

export function createPdfStampAnnotationAppearanceStream(style: Record<string, any>, imageRef = undefined) {
    const width = style.rect[2] - style.rect[0];
    const height = style.rect[3] - style.rect[1];
    if (style.stampName === 'Custom') {
        if (!imageRef) throw new TypeError('Cannot reconstruct a custom stamp without its image');
        return pdfAuthoredContentDraft([
            'q', '/GS0 gs', `${formatNumber(width)} 0 0 ${formatNumber(height)} 0 0 cm`, '/Mark Do', 'Q',
        ].join('\n'), {
            Type: name('XObject'), Subtype: name('Form'), FormType: 1, BBox: [0, 0, width, height],
            Resources: dict({
                XObject: dict({ Mark: imageRef }),
                ExtGState: dict({ GS0: dict({ Type: name('ExtGState'), CA: style.opacity, ca: style.opacity }) }),
            }),
        });
    }
    const label = stampLabel(style.stampName);
    const fontSize = Math.max(6, Math.min(height * 0.46, width / Math.max(1, label.length * 0.62)));
    const textWidth = label.length * fontSize * 0.56;
    const textX = Math.max(3, (width - textWidth) / 2);
    const textY = Math.max(2, (height - fontSize) / 2 + fontSize * 0.18);
    const color = style.color.map(formatNumber).join(' ');
    const commands = [
        'q', '/GS0 gs', `${color} RG`, `${color} rg`, '2 w',
        `1 1 ${formatNumber(Math.max(0, width - 2))} ${formatNumber(Math.max(0, height - 2))} re`, 'S',
        'BT', `/HelvB ${formatNumber(fontSize)} Tf`, `${color} rg`,
        `1 0 0 1 ${formatNumber(textX)} ${formatNumber(textY)} Tm`, `(${label}) Tj`, 'ET', 'Q',
    ];
    return pdfAuthoredContentDraft(commands.join('\n'), {
        Type: name('XObject'), Subtype: name('Form'), FormType: 1, BBox: [0, 0, width, height],
        Resources: dict({
            Font: dict({ HelvB: dict({ Type: name('Font'), Subtype: name('Type1'), BaseFont: name('Helvetica-Bold'), Encoding: name('WinAnsiEncoding') }) }),
            ExtGState: dict({ GS0: dict({ Type: name('ExtGState'), CA: style.opacity, ca: style.opacity }) }),
        }),
    });
}

function normalizedRect(value: any[]): number[] | null {
    if (!Array.isArray(value) || value.length !== 4 || value.some((item) => !Number.isFinite(item))) {
        throw new Error('PDF Stamp annotation has no editable Rect');
    }
    return [Math.min(value[0], value[2]), Math.min(value[1], value[3]), Math.max(value[0], value[2]), Math.max(value[1], value[3])];
}
function validateStampName(value: string) {
    if (!PDF_STANDARD_STAMP_NAMES.includes(value)) {
        throw new RangeError(`PDF standard Stamp name must be one of ${PDF_STANDARD_STAMP_NAMES.join(', ')}`);
    }
}
function validateRgb(value: any[]) {
    if (!Array.isArray(value) || value.length !== 3 || value.some((item) => !Number.isFinite(item) || item < 0 || item > 1)) {
        throw new TypeError('PDF Stamp annotation color must contain three numbers from 0 through 1');
    }
}
function rgb(value: any[], fallback: number[]) { return Array.isArray(value) && value.length === 3 && value.every(Number.isFinite) ? [...value] : [...fallback]; }
function stampLabel(value: Record<string, any>) { return value.replace(/([a-z])([A-Z])/gu, '$1 $2').toLocaleUpperCase('en-US'); }
function name(value: string) { return { kind: 'name' as const, value }; }
function dict(entries: Record<string, PdfValue>): PdfDictValue { return { kind: 'dict' as const, entries }; }
function formatNumber(value: number) { return Number.isInteger(value) ? String(value) : String(Number(value.toFixed(6))); }
