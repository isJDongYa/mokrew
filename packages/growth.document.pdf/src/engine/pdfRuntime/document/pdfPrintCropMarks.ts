import type { PdfDictValue, PdfPageModel, PdfValue } from '@mokrew/document/pdf/syntax/pdfValues';
import type { PdfDocumentModel } from './pdfDocumentModel.js';
import {pdfNameValue,pdfNumberArray} from '@mokrew/document/pdf/syntax/pdfValueAccessors';
import {pdfStructureRefKey,pdfStructureResolvedDict,pdfStructureResolvedValue,pdfStructureStringValue} from './pdfDocumentStructureHelpers.js';
import {normalPdfAnnotationAppearanceValue} from './pdfAnnotationAppearanceResolver.js';
import {isPdfRef,isPdfStream} from '@mokrew/document/pdf/syntax/pdfValues';

const spreadTolerance=0.01;
const boxNames=[['mediaBox','MediaBox'],['cropBox','CropBox'],['trimBox','TrimBox'],['bleedBox','BleedBox'],['artBox','ArtBox']];
function boxCoordinates(input: PdfValue | undefined) {
    const rect=pdfNumberArray(input);
    if (rect?.length!==4 || !rect.every(Number.isFinite)) return undefined;
    return [Math.min(rect[0]!,rect[2]!),Math.min(rect[1]!,rect[3]!),Math.max(rect[0]!,rect[2]!),Math.max(rect[1]!,rect[3]!)];
}
function reaches(value: number,left: number,right: number) {
    return left-spreadTolerance<=value && value<=right+spreadTolerance;
}
function relation(mark: number[],box: number[]) {
    const alignedEdges=[];
    if(reaches(box[0]!,mark[0]!,mark[2]!)) alignedEdges.push('left');
    if(reaches(box[1]!,mark[1]!,mark[3]!)) alignedEdges.push('bottom');
    if(reaches(box[2]!,mark[0]!,mark[2]!)) alignedEdges.push('right');
    if(reaches(box[3]!,mark[1]!,mark[3]!)) alignedEdges.push('top');
    const position=mark[0]!>=box[0]! && mark[1]!>=box[1]! && mark[2]!<=box[2]! && mark[3]!<=box[3]! ? 'inside'
        : mark[2]!<box[0]! || mark[3]!<box[1]! || mark[0]!>box[2]! || mark[1]!>box[3]! ? 'outside' : 'intersects';
    return {position,alignedEdges};
}
export function pdfPrinterMarkDetails(document: PdfDocumentModel,annotation: PdfDictValue | null,page: PdfPageModel) {
    const entry=(key: string)=>pdfStructureResolvedValue(document,annotation!.entries[key]);
    const markName=pdfNameValue(entry('MN'));
    const rect=boxCoordinates(entry('Rect'));
    const raw=normalPdfAnnotationAppearanceValue(document.objects,annotation!);
    const form=pdfStructureResolvedValue(document,raw);
    const source=isPdfStream(form) ? form.dict : undefined;
    const markStyle=pdfStructureStringValue(pdfStructureResolvedValue(document,source?.entries.MarkStyle));
    const colorants=pdfStructureResolvedDict(document,source?.entries.Colorants);
    const linkedBoxes=page && rect ? boxNames.flatMap(([property,name])=>{
        const box=boxCoordinates((page as Record<string, any>)[property!]);
        return box ? [{name,rectangle:box,declaredHere:page.dict.entries[name!]!==undefined,...relation(rect,box)}] : [];
    }) : [];
    return { ...(markName ? {markName} : {}),...(markStyle ? {markStyle} : {}),
        ...(rect ? {rectangle:rect} : {}),...(isPdfRef(raw) ? {appearanceRef:pdfStructureRefKey(raw)} : {}),
        ...(colorants ? {colorants:Object.keys(colorants.entries)} : {}),...(linkedBoxes.length ? {linkedBoxes} : {}) };
}
