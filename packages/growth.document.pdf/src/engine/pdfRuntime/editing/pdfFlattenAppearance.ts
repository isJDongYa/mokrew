import type { PdfAnnotationSnapshot, PdfFormFieldSnapshot } from '../pdfTypes.js';
import type { PdfDictValue, PdfStreamValue, PdfValue } from '@mokrew/document/pdf/syntax/pdfValues';
import type { PdfDocumentModel } from '../document/pdfDocumentModel.js';
import { usePdfBorderStyle } from '../document/pdfAnnotationSemantics.js';
import { rgbColor } from '../content/pdfAnnotationAppearanceCommands.js';
import { normalPdfAnnotationAppearanceValue, pdfAnnotationBorderWidth, pdfAnnotationIsVisible, pdfAnnotationRequiresPaintedAppearance } from '../document/pdfAnnotationAppearanceResolver.js';
import { pdfAppearancePlacement } from '../geometry/pdfAnnotationGeometry.js';
import { pdfNameValue, pdfNumberArray } from '@mokrew/document/pdf/syntax/pdfValueAccessors';
import { isPdfRef, isPdfStream, objectKey } from '@mokrew/document/pdf/syntax/pdfValues';
import { createPdfAuthoredContentStreamAst, readEditedPdfContentStreams } from '../document/pdfDocumentContentAst.js';
import { copyPdfContentDraft } from './pdfAuthoredContentDraft.js';
import { createPdfShapeAnnotationAppearanceStream, pdfShapeAnnotationStyle } from './pdfShapeAnnotationEditing.js';
import { createFormTextAppearanceStream, formTextAppearancePlan } from './pdfTextAppearanceEditing.js';
import { pdfName, pdfStream } from '@mokrew/document/pdf/syntax/pdfObjectValues';

function linkFrame(model: PdfDocumentModel,annotation: PdfDictValue,rect: any){
    const read=(v: unknown)=>model.resolve(v);
    const style=usePdfBorderStyle(model,annotation.entries)?(read(annotation.entries.BS) as Record<string, any>).entries:undefined;
    const border=read(annotation.entries.Border);
    const width=pdfAnnotationBorderWidth(model,annotation);
    if(!(width>0)||rect.length!==4)return [];
    const color=(read(annotation.entries.C)??[0]) as Record<string, any>;
    if(Array.isArray(color)&&!color.length)return [];
    const op=({1:'G',3:'RG',4:'K'} as Record<string, string>)[color?.length];
    const kind=pdfNameValue(read(style?.S))??'S';
    if(!op||!Array.isArray(color)||color.some(x=>!Number.isFinite(x)||x<0||x>1)||!['S','U','D'].includes(kind)
        || (!style && border && ((border as Record<string, any>)[0]||(border as Record<string, any>)[1])))throw new Error('无法将此链接的边框样式转换为线条。');
    const dash=style ? kind==='D'?read(style.D)??[3]:[] : read((border as PdfValue[] | undefined)?.[3])??[];
    if(!Array.isArray(dash)||dash.length>64||dash.some(x=>!Number.isFinite(x)||x<0)||dash.length&&!dash.some(Boolean))
        throw new Error('链接边框的虚线间隔无效。');
    const [l,b,r,t]=rect;
    if(![l,b,r,t,width].every(Number.isFinite)||width>14400)throw new Error('链接边框的范围无效。');
    const numbers=(xs: number[])=>xs.map(x=>x.toFixed(8)).join(' ');
    return ['q',numbers(color)+' '+op,numbers([width])+' w','['+numbers(dash)+'] 0 d',
        kind==='U'?numbers([l,b])+' m '+numbers([r,b])+' l S':numbers([l,b,r-l,t-b])+' re S','Q'];
}

export function planPdfFlattenAppearance(model: PdfDocumentModel, annotation: PdfDictValue | null, field: PdfFormFieldSnapshot, snapshot: PdfAnnotationSnapshot,includeLinkBorder=false) {
    const read = (key: string) => model.resolve(annotation!.entries[key]);
    const sourceRect = pdfNumberArray(read('Rect'));
    const structParent = model.resolve(annotation!.entries.StructParent);
    const tagged = Number.isInteger(structParent) && (structParent! as number) >= 0;
    const rect = sourceRect ?? (tagged ? [0, 0, 1, 1] : []);
    if (!pdfAnnotationIsVisible(annotation!, 'View', model.objects)) {
        return tagged ? { stream: emptyAppearance(), fit: [1, 0, 0, 1, 0, 0], structParent } : undefined;
    }
    const subtype = pdfNameValue(read('Subtype'));
    const reference = normalPdfAnnotationAppearanceValue(model.objects, annotation!);
    const frame=subtype==='Link' && (includeLinkBorder||!reference)?linkFrame(model,annotation!,rect):[];
    let stream: ReturnType<typeof model.resolve> | ReturnType<typeof createFormTextAppearanceStream> = model.resolve(reference);
    if (!isPdfStream(stream)) {
        if (field && ['Tx', 'Ch'].includes(field.type!) && rect.length === 4) {
            const plan = formTextAppearancePlan(model, field, field.value ?? '');
            stream = createFormTextAppearanceStream(plan, { ...snapshot, rect });
        } else if (subtype==='Link' && frame.length) {
            stream=emptyAppearance();
        } else if (subtype === 'Square' && rect.length === 4) {
            const alpha = read('CA');
            stream = createPdfShapeAnnotationAppearanceStream(pdfShapeAnnotationStyle({ shapeType: 'Square', geometry: rect,
                color: rgbColor(read('C')) ?? [0, 0, 0], fillColor: rgbColor(read('IC')) ?? undefined,
                width: pdfAnnotationBorderWidth(model, annotation!), opacity: typeof alpha === 'number' ? alpha : 1 }));
        } else if (!pdfAnnotationRequiresPaintedAppearance(model, annotation!)) {
            return tagged ? { stream: emptyAppearance(), fit: [1, 0, 0, 1, 0, 0], structParent } : undefined;
        } else throw new Error(`PDF ${subtype} has no flattenable normal appearance`);
    }
    const bbox = pdfNumberArray(model.resolve((stream! as PdfStreamValue).dict.entries.BBox));
    const matrix = pdfNumberArray(model.resolve((stream! as PdfStreamValue).dict.entries.Matrix));
    const placement = bbox && pdfAppearancePlacement(rect, bbox, matrix!);
    if (!placement) throw new Error(`PDF ${subtype} has invalid appearance bounds`);
    return { stream, frame, ref: isPdfRef(reference) ? reference : undefined, fit: placement.fit,
        optionalContent: annotation!.entries.OC, ...(tagged ? { structParent } : {}) };
}

export function flattenAppearanceObject(model: PdfDocumentModel, placement: any, addObject: (...args: any[]) => any, addContentStream: (...args: any[]) => any, nextRef: (...args: any[]) => any) {
    const { ref, stream, structParent } = placement;
    if (ref && structParent === undefined && pdfNameValue(model.resolve(stream.dict.entries.Subtype)) === 'Form') return ref;
    const copy = nextRef();
    const entries = { ...stream.dict.entries, Type: pdfName('XObject'), Subtype: pdfName('Form') };
    if (structParent !== undefined) {
        delete entries.StructParents;
        entries.StructParent = structParent;
    }
    addObject(copy, copyPdfContentDraft(stream, entries));
    const content = ref && readEditedPdfContentStreams(model).get(objectKey(ref.objectNumber, ref.generationNumber));
    if (content) addContentStream(copy, createPdfAuthoredContentStreamAst(model, copy, content.nodes, content));
    return copy;
}

function emptyAppearance() {
    return pdfStream(Buffer.alloc(0), { Type: pdfName('XObject'), Subtype: pdfName('Form'), BBox: [0, 0, 1, 1] });
}
