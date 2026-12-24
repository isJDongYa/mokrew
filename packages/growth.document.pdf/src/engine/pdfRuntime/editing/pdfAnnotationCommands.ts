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
import type { PdfValue } from '@mokrew/document/pdf/syntax/pdfValues';
import type { RedactionCommand } from './pdfRedactAnnotationEditing.js';

export type AnnotationBox = { x: number; y: number; width: number; height: number };
type OptionalBox = AnnotationBox | { x?: undefined; y?: undefined; width?: undefined; height?: undefined };
type Page = { pageNumber: number };
type Existing = Page & { annotationId: string };
type Review = { authorName?: string; subject?: string; createdAt?: string; modifiedAt?: string };
type Mark = Review & { text?: string; color?: number[]; opacity?: number };
export type TextNote = OptionalBox & Mark & { open?: boolean };
export type Caret = OptionalBox & Mark & { symbol?: string; replacementQuads?: number[] };
export type Popup = OptionalBox & { parentAnnotationId?: string; open?: boolean };
export type Stamp = OptionalBox & Mark & {stampName?: string; mimeType?: string; dataBase64?: string};
export type FreeText = OptionalBox & Mark & {
    calloutElbow?: number[];
    calloutTarget?: number[];
    borderWidth?: number;
    borderStyle?: string;
    borderColor?: number[];
    fontSize?: number;
    fillColor?: number[];
    textColor?: number[];
};
export type Shape = Mark & {
    shapeType?: string;
    geometry?: number[];
    width?: number;
    borderStyle?: string;
    lineEndings?: string[];
    fillColor?: number[];
    cloudIntensity?: number;
    calibration?: { unit: string; unitPerPoint: number };
};
export type Ink = Mark & {inkList?: number[][]; pressure?: number[][]; width?: number};
export type TextMarkup = Mark & { markupType?: string; quadPoints?: number[] };
export type FileAttachment = OptionalBox & Review & {
    filename?: string;
    iconName?: string;
    dataBase64?: string;
    description?: string | null;
    contentType?: string | null;
    text?: string | null;
};
export type LinkTarget =
    | {kind:'uri'; uri:string}
    | {kind:'page'; pageNumber:number}
    | {kind:'named'; name:string};
export type Link = OptionalBox & {target?: LinkTarget; quadPoints?: number[]};
export type Reply = Mark & AnnotationBox & {
    parentAnnotationId: string;
    authorName: string;
    replyType: string;
    text: string;
    state?: string;
    stateModel?: string;
};

export interface PdfAnnotationInputs {
    'pdf.addTextAnnotation': Page & TextNote & AnnotationBox & {text: string};
    'pdf.updateTextAnnotation': Existing & TextNote;
    'pdf.addRedactAnnotation': Page & RedactionCommand & AnnotationBox;
    'pdf.updateRedactAnnotation': Existing & RedactionCommand;
    'pdf.addCaretAnnotation': Page & Caret & AnnotationBox & {symbol: string};
    'pdf.updateCaretAnnotation': Existing & Caret;
    'pdf.addPopupAnnotation': Page & Popup & AnnotationBox & {parentAnnotationId: string};
    'pdf.updatePopupAnnotation': Existing & Popup;
    'pdf.addStampAnnotation': Page & Stamp & AnnotationBox & {stampName: string};
    'pdf.updateStampAnnotation': Existing & Stamp;
    'pdf.addFreeTextAnnotation': Page & FreeText & AnnotationBox & {text: string};
    'pdf.updateFreeTextAnnotation': Existing & FreeText;
    'pdf.addShapeAnnotation': Page & Shape & {shapeType: string; geometry: number[]};
    'pdf.updateShapeAnnotation': Existing & Shape;
    'pdf.addInkAnnotation': Page & Ink & {inkList:number[][]};
    'pdf.updateInkAnnotation': Existing & Ink;
    'pdf.addTextMarkupAnnotation': Page & TextMarkup & {markupType:string; quadPoints:number[]};
    'pdf.updateTextMarkupAnnotation': Existing & TextMarkup;
    'pdf.addFileAttachmentAnnotation': Page & FileAttachment & AnnotationBox & {
        filename:string; iconName:string; dataBase64:string;
    };
    'pdf.updateFileAttachmentAnnotation': Existing & FileAttachment;
    'pdf.addLinkAnnotation': Page & Link & AnnotationBox & {target:LinkTarget};
    'pdf.updateLinkAnnotation': Existing & Link;
    'pdf.addReplyAnnotation': Page & Reply;
    'pdf.setAnnotationState': Existing & {stateModel:string; state:string; modifiedAt?:string};
    'pdf.setAnnotationFlags': Existing & {flags:number};
    'pdf.updateAnnotationReviewMetadata': Existing & {authorName?: string | null; subject?: string | null; modifiedAt?: string};
    'pdf.deleteAnnotation': Existing;
    'pdf.moveAnnotation': Existing & {x:number; y:number; width?:number; height?:number};
}

export function finiteArray(values: unknown): values is number[] {
    return isList(values) && values.every(value => typeof value === 'number' && Number.isFinite(value));
}
export function isRectangle(values: PdfValue | undefined): values is [number,number,number,number] {
    return finiteArray(values) && values.length === 4;
}
export function readRectangle(values: PdfValue | undefined): [number,number,number,number] | null {
    if (!isRectangle(values)) return null;
    const [x1, y1, x2, y2] = values;
    return [Math.min(x1,x2), Math.min(y1,y2), Math.max(x1,x2), Math.max(y1,y2)];
}
export type Rectangle = [number,number,number,number];
export function annotationRectangle(command: OptionalBox, previous: PdfValue | undefined, subtype: string): Rectangle {
    if (command.x !== undefined) return [command.x, command.y, command.x + command.width, command.y + command.height];
    const rect = readRectangle(previous);
    if (!rect) throw new Error('PDF ' + subtype + ' annotation has no editable Rect');
    return rect;
}
export function rgb(values: PdfValue | undefined, fallback: number[]): number[];
export function rgb(values: PdfValue | undefined): number[] | undefined;
export function rgb(values: PdfValue | undefined, fallback?: number[]) {
    return finiteArray(values) && values.length === 3 ? [...values] : fallback?.slice();
}
