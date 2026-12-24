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
import type { ParsedPdfPage, PdfDictValue, PdfPageModel, PdfValue } from '@mokrew/document/pdf/syntax/pdfValues';
import type { PdfDocumentModel } from './pdfDocumentModel.js';
import {pdfNameValue,pdfNumberArray} from '@mokrew/document/pdf/syntax/pdfValueAccessors';
import {pdfStructureRefKey,pdfStructureResolvedDict,pdfStructureResolvedValue,pdfStructureStringValue} from './pdfDocumentStructureHelpers.js';
import {normalPdfAnnotationAppearanceValue} from './pdfAnnotationAppearanceResolver.js';
import {isPdfRef,isPdfStream} from '@mokrew/document/pdf/syntax/pdfValues';

const spreadTolerance=0.01;
const boxNames=[['mediaBox','MediaBox'],['cropBox','CropBox'],['trimBox','TrimBox'],['bleedBox','BleedBox'],['artBox','ArtBox']] as const;
type Box = [number,number,number,number];
function boxCoordinates(input: PdfValue | undefined):Box|undefined {
    const rect=pdfNumberArray(input);
    if (rect?.length!==4 || !rect.every(Number.isFinite)) return undefined;
    const [x1,y1,x2,y2]=rect;
    if (x1===undefined || y1===undefined || x2===undefined || y2===undefined) return undefined;
    return [Math.min(x1,x2),Math.min(y1,y2),Math.max(x1,x2),Math.max(y1,y2)];
}
function reaches(value: number,left: number,right: number) {
    return left-spreadTolerance<=value && value<=right+spreadTolerance;
}
function relation(mark: Box,box: Box) {
    const alignedEdges: ('left'|'bottom'|'right'|'top')[]=[];
    if(reaches(box[0],mark[0],mark[2])) alignedEdges.push('left');
    if(reaches(box[1],mark[1],mark[3])) alignedEdges.push('bottom');
    if(reaches(box[2],mark[0],mark[2])) alignedEdges.push('right');
    if(reaches(box[3],mark[1],mark[3])) alignedEdges.push('top');
    const position=mark[0]>=box[0] && mark[1]>=box[1] && mark[2]<=box[2] && mark[3]<=box[3] ? 'inside'
        : mark[2]<box[0] || mark[3]<box[1] || mark[0]>box[2] || mark[1]>box[3] ? 'outside' : 'intersects';
    return {position,alignedEdges};
}
export function pdfPrinterMarkDetails(document: PdfDocumentModel,annotation: PdfDictValue,page: PdfPageModel & Partial<Pick<ParsedPdfPage,'trimBox'|'bleedBox'|'artBox'>>) {
    const entry=(key: string)=>pdfStructureResolvedValue(document,annotation.entries[key]);
    const markName=pdfNameValue(entry('MN'));
    const rect=boxCoordinates(entry('Rect'));
    const raw=normalPdfAnnotationAppearanceValue(document.objects,annotation);
    const form=pdfStructureResolvedValue(document,raw);
    const source=isPdfStream(form) ? form.dict : undefined;
    const markStyle=pdfStructureStringValue(pdfStructureResolvedValue(document,source?.entries.MarkStyle));
    const colorants=pdfStructureResolvedDict(document,source?.entries.Colorants);
    const linkedBoxes=page && rect ? boxNames.flatMap(([property,name])=>{
        const box=boxCoordinates(page[property]);
        return box ? [{name,rectangle:box,declaredHere:page.dict.entries[name]!==undefined,...relation(rect,box)}] : [];
    }) : [];
    return { ...(markName ? {markName} : {}),...(markStyle ? {markStyle} : {}),
        ...(rect ? {rectangle:rect} : {}),...(isPdfRef(raw) ? {appearanceRef:pdfStructureRefKey(raw)} : {}),
        ...(colorants ? {colorants:Object.keys(colorants.entries)} : {}),...(linkedBoxes.length ? {linkedBoxes} : {}) };
}
