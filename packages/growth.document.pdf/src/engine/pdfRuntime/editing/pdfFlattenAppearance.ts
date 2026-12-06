// @ts-nocheck
import { rgbColor } from '../content/pdfAnnotationAppearanceCommands.js';
import { normalPdfAnnotationAppearanceValue, pdfAnnotationBorderWidth, pdfAnnotationIsVisible, pdfAnnotationRequiresPaintedAppearance } from '../document/pdfAnnotationAppearanceResolver.js';
import { pdfAppearancePlacement } from '../geometry/pdfAnnotationGeometry.js';
import { pdfNameValue, pdfNumberArray } from '../syntax/pdfValueAccessors.js';
import { isPdfRef, isPdfStream, objectKey } from '../syntax/pdfValues.js';
import { createPdfAuthoredContentStreamAst, readEditedPdfContentStreams } from '../document/pdfDocumentContentAst.js';
import { copyPdfContentDraft } from './pdfAuthoredContentDraft.js';
import { createPdfShapeAnnotationAppearanceStream, pdfShapeAnnotationStyle } from './pdfShapeAnnotationEditing.js';
import { createFormTextAppearanceStream, formTextAppearancePlan } from './pdfTextAppearanceEditing.js';
import { pdfName, pdfStream } from './pdfSessionMutationValues.js';

export function planPdfFlattenAppearance(model, annotation, field, snapshot) {
    const read = key => model.resolve(annotation.entries[key]);
    const sourceRect = pdfNumberArray(read('Rect'));
    const structParent = model.resolve(annotation.entries.StructParent);
    const tagged = Number.isInteger(structParent) && structParent >= 0;
    const rect = sourceRect ?? (tagged ? [0, 0, 1, 1] : []);
    if (!pdfAnnotationIsVisible(annotation, 'View', model.objects)) {
        return tagged ? { stream: emptyAppearance(), fit: [1, 0, 0, 1, 0, 0], structParent } : undefined;
    }
    const subtype = pdfNameValue(read('Subtype'));
    const reference = normalPdfAnnotationAppearanceValue(model.objects, annotation);
    let stream = model.resolve(reference);
    if (!isPdfStream(stream)) {
        if (field && ['Tx', 'Ch'].includes(field.type) && rect.length === 4) {
            const plan = formTextAppearancePlan(model, field, field.value ?? '');
            stream = createFormTextAppearanceStream(plan, { ...snapshot, rect });
        } else if (subtype === 'Square' && rect.length === 4) {
            stream = createPdfShapeAnnotationAppearanceStream(pdfShapeAnnotationStyle({ shapeType: 'Square', geometry: rect,
                color: rgbColor(read('C')) ?? [0, 0, 0], fillColor: rgbColor(read('IC')) ?? undefined,
                width: pdfAnnotationBorderWidth(model, annotation), opacity: read('CA') ?? 1 }));
        } else if (!pdfAnnotationRequiresPaintedAppearance(model, annotation)) {
            return tagged ? { stream: emptyAppearance(), fit: [1, 0, 0, 1, 0, 0], structParent } : undefined;
        } else throw new Error(`PDF ${subtype} has no flattenable normal appearance`);
    }
    const bbox = pdfNumberArray(model.resolve(stream.dict.entries.BBox));
    const matrix = pdfNumberArray(model.resolve(stream.dict.entries.Matrix));
    const placement = bbox && pdfAppearancePlacement(rect, bbox, matrix);
    if (!placement) throw new Error(`PDF ${subtype} has invalid appearance bounds`);
    return { stream, ref: isPdfRef(reference) ? reference : undefined, fit: placement.fit,
        optionalContent: annotation.entries.OC, ...(tagged ? { structParent } : {}) };
}

export function flattenAppearanceObject(model, placement, addObject, addContentStream, nextRef) {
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
