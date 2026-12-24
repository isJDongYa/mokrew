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
import type { Entries, ObjectWriter } from './pdfCatalogWriter.js';
import type { AddContentStream } from './pdfFlattenAppearance.js';
import type { PdfFormFieldSnapshot, Pdf2DocumentEditCommand } from '../pdfTypes.js';
import type { PdfDictValue, PdfRefValue, PdfValue, PdfPageModel } from '@mokrew/document/pdf/syntax/pdfValues';
import type { PdfDocumentModel } from '../document/pdfDocumentModel.js';
import { extractPdfAcroFormFields } from '../document/pdfAcroformStructure.js';
import { createPdfAnnotationSnapshot } from '../document/pdfAnnotationStructure.js';
import { pdfStructureStringValue } from '../document/pdfDocumentStructureHelpers.js';
import { pdfNameValue } from '@mokrew/document/pdf/syntax/pdfValueAccessors';
import { isPdfDict, isPdfRef, isPdfStream, objectKey } from '@mokrew/document/pdf/syntax/pdfValues';
import { flattenAppearanceObject, planPdfFlattenAppearance } from './pdfFlattenAppearance.js';
import { pdfAuthoredContentDraft } from './pdfAuthoredContentDraft.js';
import { resolvePdfArray as array, resolvedPdfDict as dictionary } from './pdfSessionMutationValues.js';
import { pdfDict as dict } from '@mokrew/document/pdf/syntax/pdfObjectValues';

export type FieldSelection = {fieldIds:string[]};
export type AnnotationSelection = {annotationIds:string[]; pageNumber:number; includeLinkBorder?:boolean};
type Flatten = {kind:'pdf.flattenFields' | 'pdf.deleteFormFields'} & FieldSelection
    | {kind:'pdf.flattenAnnotations'} & AnnotationSelection;
type Selection = {value:PdfValue; placement?:ReturnType<typeof planPdfFlattenAppearance>};
type PageChange = {page:PdfPageModel; annotations:PdfValue[]; selected:Map<number,Selection>};
type Put = (ref:PdfValue|undefined, value:PdfValue)=>void;
const keyOf = (ref:PdfRefValue) => `${ref.objectNumber}:${ref.generationNumber}`;

export function isPdfFlattenCommand(command: Pdf2DocumentEditCommand): command is Extract<Pdf2DocumentEditCommand, Flatten> {
    return command.kind === 'pdf.deleteFormFields' || command.kind === 'pdf.flattenFields' || command.kind === 'pdf.flattenAnnotations';
}

export function planPdfFlatten(model: PdfDocumentModel, command: Flatten) {
    const deleting = command.kind === 'pdf.deleteFormFields';
    const flattenFields = command.kind !== 'pdf.flattenAnnotations';
    const ids = flattenFields ? command.fieldIds : command.annotationIds;
    if (!isList(ids) || !ids.length || new Set(ids).size !== ids.length || ids.some(id => typeof id !== 'string')) {
        throw new TypeError('Select distinct PDF fields or annotations to flatten');
    }
    const requested = new Set(ids);
    const pages = model.getPages();
    const fields = flattenFields ? extractPdfAcroFormFields(model) : [];
    const selectedFields = fields.filter(field => requested.has(field.id) && field.terminal && field.ref);
    const form = dictionary(model, model.catalog.entries.AcroForm);
    if (flattenFields && (selectedFields.length !== ids.length || !form || form.entries.XFA !== undefined)) {
        throw new Error('Select editable terminal fields from a PDF AcroForm');
    }
    const names=new Set(selectedFields.flatMap(field=>field.name ?? []));
    for (const field of fields) {
        if(requested.has(field.id)){
            if (field.type==='Sig' && (!deleting || field.signatureStatus!=='unsigned'))throw new Error('不能删除已签名字段或展平签名。');
            if (field.ref && field.widgets?.some(w=>w.signatureStatus==='signed'))throw new Error('签名控件不可移除。');
            continue;
        }
        if (!field.calculation)continue;
        const rule=field.calculation.rule;
        const unknown=!rule && field.additionalActions?.find(action=>action.event==='C')?.action?.script;
        if (rule?.names.some((name: string)=>names.has(name)) || unknown && [...names].some(name=>unknown.includes(name)))
            throw new Error('保留的计算字段 '+field.name+' 仍引用所选字段，请一并处理。');
    }
    const widgetOwners = new Map<string, PdfFormFieldSnapshot>();
    for (const field of selectedFields) for (const widget of field.widgets ?? []) {
        if (!widget.pageNumber || !widget.ref) throw new Error(`PDF field has a Widget without an editable page reference: ${field.name}`);
        widgetOwners.set(`${widget.pageNumber}:${widget.id}`, field);
    }
    if (!flattenFields && (!Number.isSafeInteger(command.pageNumber) || !pages[command.pageNumber - 1])) {
        throw new RangeError('Select a PDF page with annotations');
    }
    const changes = new Map<number, PageChange>();
    const removed = new Set<string>();
    const located = new Set<string>();
    for (const page of pages) {
        if (!flattenFields && page.pageNumber !== command.pageNumber) continue;
        const annotations = array(model, page.dict.entries.Annots);
        const selected = new Map<number, Selection>();
        let position = 0;
        for (const [index, value] of annotations.entries()) {
            const snapshot = createPdfAnnotationSnapshot(model, value, { pageNumber: page.pageNumber,
                pageRef: page.pageRef, fallbackIdIndex: position + 1 });
            if (!snapshot) continue;
            position++;
            const key = flattenFields ? `${page.pageNumber}:${snapshot.id}` : snapshot.id;
            const field = widgetOwners.get(key);
            if (!field && (flattenFields || snapshot.subtype === 'Widget' || !requested.has(key))) continue;
            const annotation = dictionary(model, value);
            if (!isPdfRef(page.pageRef)) throw new Error('PDF page has no editable indirect dictionary');
            if (!annotation) throw new Error('PDF annotation dictionary is missing');
            if (deleting && annotation.entries.StructParent!==undefined)throw new Error('不能删除仍与结构树关联的表单控件。');
            const placement = deleting ? undefined : planPdfFlattenAppearance(model, annotation, field, snapshot,!flattenFields && command.includeLinkBorder===true);
            selected.set(index, { value, placement });
            located.add(key);
            if (isPdfRef(value)) removed.add(keyOf(value));
        }
        if (selected.size) changes.set(page.pageNumber, { page, annotations, selected });
    }
    if (located.size !== (flattenFields ? widgetOwners.size : requested.size)) throw new Error('A selected PDF annotation was not found on its page');
    // Popups point at their source annotation. An open popup has no stable on-page placement.
    for (const page of pages) {
        const annotations = array(model, page.dict.entries.Annots);
        for (const [index, value] of annotations.entries()) {
            const item = dictionary(model, value);
            if (pdfNameValue(item?.entries.Subtype) !== 'Popup' || !isPdfRef(item?.entries.Parent) || !removed.has(keyOf(item.entries.Parent))) continue;
            const change = changes.get(page.pageNumber) ?? { page, annotations, selected: new Map<number,Selection>() };
            if (!change.selected.has(index)) change.selected.set(index, { value });
            changes.set(page.pageNumber, change);
            if (isPdfRef(value)) removed.add(keyOf(value));
        }
    }
    return { changes, removed, fields, selectedFields, form };
}

function removeFormFields(model: PdfDocumentModel, form: PdfDictValue | null, fields: PdfFormFieldSnapshot[], selected: PdfFormFieldSnapshot[], put: Put) {
    if (!form) throw new Error('PDF form dictionary is missing');
    const removed = new Set(selected.flatMap(field => field.ref ?? []));
    function prune(list: PdfValue[], ancestors = new Set<PdfDictValue>()): PdfValue[] {
        const kept: PdfValue[] = [];
        for (const value of list) {
            const key = isPdfRef(value) ? keyOf(value) : undefined;
            if (key && removed.has(key)) continue;
            const node = dictionary(model, value);
            if (!node?.entries.Kids || ancestors.has(node)) { kept.push(value); continue; }
            const current = array(model, node.entries.Kids);
            const kids = prune(current, new Set([...ancestors, node]));
            if (kids.length === current.length && kids.every((item, index) => item === current[index])) { kept.push(value); continue; }
            if (!kids.length && pdfNameValue(node.entries.Subtype) !== 'Widget') {
                if (key) removed.add(key);
                continue;
            }
            const replacement = dict({ ...node.entries, Kids: kids });
            if (key) { put(value, replacement); kept.push(value); }
            else kept.push(replacement);
        }
        return kept;
    }
    const entries: Entries = { ...form.entries, Fields: prune(array(model, form.entries.Fields)) };
    if (entries.CO !== undefined) entries.CO = array(model, entries.CO).filter(value => !isPdfRef(value) || !removed.has(keyOf(value)));
    const ref = model.catalog.entries.AcroForm;
    if (isPdfRef(ref)) put(ref, dict(entries));
    else put(model.trailer.entries.Root, dict({ ...model.catalog.entries, AcroForm: dict(entries) }));
    const names = new Set(fields.flatMap(field => field.ref && removed.has(field.ref) && field.name ? [field.name] : []));
    return { removed, names };
}

function updateReferences(model: PdfDocumentModel, source: PdfValue, tags: Map<string, PdfRefValue>, removed: Set<string>, fieldRefs: Set<string>, fieldNames: Set<string>) {
    function visit(value: PdfValue, depth: number): PdfValue {
        if (depth > 128) return value;
        if (isList(value)) {
            const edited = value.map(item => visit(item, depth + 1));
            return edited.some((item, index) => item !== value[index]) ? edited : value;
        }
        if (!isPdfDict(value)) return value;
        const entries: Entries = {};
        let changed = false;
        for (const [key, child] of Object.entries(value.entries)) {
            entries[key] = visit(child, depth + 1);
            changed ||= entries[key] !== child;
        }
        if (pdfNameValue(model.resolve(entries.Type)) === 'OBJR' && isPdfRef(entries.Obj)) {
            const replacement = tags.get(keyOf(entries.Obj));
            if (replacement) { entries.Obj = replacement; changed = true; }
        }
        if (isPdfRef(entries.IRT) && removed.has(keyOf(entries.IRT))) { delete entries.IRT; delete entries.RT; changed = true; }
        const action = pdfNameValue(model.resolve(entries.S));
        if (entries.Fields !== undefined && (action === 'ResetForm' || action === 'SubmitForm')) {
            const old = array(model, entries.Fields);
            const kept = old.filter(item => {
                const name=pdfStructureStringValue(model.resolve(item));
                return (!isPdfRef(item) || !fieldRefs.has(keyOf(item))) && (name === undefined || !fieldNames.has(name));
            });
            if (kept.length !== old.length) { entries.Fields = kept; changed = true; }
        }
        return changed ? dict(entries) : value;
    }
    return visit(source, 0);
}

export function writePdfFlatten(model: PdfDocumentModel, command: Flatten, addObject: ObjectWriter['addObject'], addContentStream: AddContentStream, nextRef: ObjectWriter['nextRef']) {
    const plan = planPdfFlatten(model, command);
    const edits = new Map<string,{ref:PdfRefValue; value:PdfValue}>();
    const put: Put = (ref, value) => {
        if (!isPdfRef(ref)) throw new Error('PDF appearance flattening requires an editable indirect dictionary');
        edits.set(objectKey(ref.objectNumber, ref.generationNumber), { ref, value });
    };
    const { removed, names } = plan.selectedFields.length ? removeFormFields(model, plan.form, plan.fields, plan.selectedFields, put)
        : { removed: new Set<string>(), names: new Set<string>() };
    const tags = new Map<string,PdfRefValue>();
    for (const { page, annotations, selected } of plan.changes.values()) {
        const entries = { ...page.dict.entries };
        const kept = annotations.filter((_, index) => !selected.has(index));
        if (kept.length) entries.Annots = kept;
        else delete entries.Annots;
        const resources = page.resources?.entries ?? {};
        const xobjects = { ...dictionary(model, resources.XObject)?.entries };
        const properties = { ...dictionary(model, resources.Properties)?.entries };
        const operations: string[] = [];
        let count = 0;
        for (const { value, placement } of selected.values()) {
            if (!placement) continue;
            const ref = flattenAppearanceObject(model, placement, put, addContentStream, nextRef);
            if (placement.structParent !== undefined && isPdfRef(value)) tags.set(keyOf(value), ref);
            let alias: string;
            do { alias = 'MokrewFlatten' + ++count; } while (alias in xobjects || alias in properties);
            xobjects[alias] = ref;
            if (placement.optionalContent !== undefined) {
                properties[alias] = placement.optionalContent;
                operations.push(`/OC /${alias} BDC`);
            }
            operations.push('q', `${placement.fit.map((number: number) => Number(number.toFixed(10))).join(' ')} cm`, `/${alias} Do`, 'Q');
            if(placement.frame?.length)operations.push(...placement.frame);
            if (placement.optionalContent !== undefined) operations.push('EMC');
        }
        if (operations.length) {
            entries.Resources = dict({ ...resources, XObject: dict(xobjects), ...(Object.keys(properties).length ? { Properties: dict(properties) } : {}) });
            const raw = model.resolve(entries.Contents);
            const originals = isList(raw) ? raw : entries.Contents !== undefined && raw !== null ? [entries.Contents] : [];
            const previous = originals.filter(value => value != null).map(value => {
                if (!isPdfStream(value)) return value;
                const ref = nextRef(); put(ref, value); return ref;
            });
            const contentRef = nextRef();
            put(contentRef, pdfAuthoredContentDraft([...(previous.length ? ['Q'] : []), ...operations].join('\n')));
            if (previous.length) {
                const start = nextRef(); put(start, pdfAuthoredContentDraft('q'));
                entries.Contents = [start, ...previous, contentRef];
            } else entries.Contents = contentRef;
        }
        put(page.pageRef, dict(entries));
    }
    for (const [key, object] of model.objects) {
        const source = edits.get(key)?.value ?? object.value;
        const value = updateReferences(model, source, tags, plan.removed, removed, names);
        if (value !== source) put({ kind: 'ref', objectNumber: object.objectNumber, generationNumber: object.generationNumber }, value);
    }
    for (const { ref, value } of edits.values()) addObject(ref, value);
}
