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
import type { PdfRefValue, PdfValue } from '@mokrew/document/pdf/syntax/pdfValues';
import type { PdfDocumentModel } from './pdfDocumentModel.js';
import { createLinearizedPdf } from './pdfLinearizedWriter.js';
import { createPdfFile } from '@mokrew/document/pdf/document/pdfIncrementalUpdate';
import { isPdfDict, isPdfRef, isPdfStream, objectKey } from '@mokrew/document/pdf/syntax/pdfValues';

const keyOf = (ref: PdfRefValue) => objectKey(ref.objectNumber, ref.generationNumber);
export const omitPdfValue = Symbol('omit PDF value');

export function inspectReachablePdfValues(model: PdfDocumentModel, references = new Set<string>()) {
    const pending = [model.trailer.entries.Root, model.trailer.entries.Info];
    const visited = new Set<object>();
    const values: PdfValue[] = [];
    while (pending.length) {
        let value = pending.pop();
        if (isPdfRef(value)) {
            const key = keyOf(value);
            if (references.has(key)) continue;
            references.add(key);
            value = model.objects.get(key)?.value;
        }
        if (!value || typeof value !== 'object' || visited.has(value)) continue;
        visited.add(value);
        values.push(value);
        if (isList(value)) for (const item of value) pending.push(item);
        else if (isPdfDict(value)) for (const item of Object.values(value.entries)) pending.push(item);
        else if (isPdfStream(value)) pending.push(value.dict);
        else if (isPdfRef(value)) pending.push(value);
    }
    return values;
}

function getPageTreeOverrides(model: PdfDocumentModel) {
    const root = model.catalog.entries.Pages;
    const pages = model.getPages();
    const sourceRoot = model.resolve(root);
    if (!isPdfRef(root) || !isPdfDict(sourceRoot) || !pages.length) throw new Error('A PDF rewrite requires a valid non-empty page tree');
    const overrides = new Map<string, PdfValue>();
    const { Parent, Resources, MediaBox, CropBox, Rotate, ...preserved } = sourceRoot.entries;
    overrides.set(keyOf(root), { kind:'dict', entries:{ ...preserved, Kids:pages.map(page => page.pageRef), Count:pages.length } });
    for (const page of pages) {
        const { Resources, MediaBox, CropBox, Rotate, ...preserved } = page.dict.entries;
        overrides.set(keyOf(page.pageRef), { kind:'dict', entries:{
            ...preserved, Parent:root, Resources:Resources ?? page.resources,
            MediaBox:MediaBox ?? page.mediaBox, CropBox:CropBox ?? page.cropBox, Rotate:Rotate ?? page.rotation,
        } });
    }
    return { overrides, pages };
}

type MappedValue = PdfValue | typeof omitPdfValue;
export type PdfRewriteFilter = (value: PdfValue, entry: string) => MappedValue | undefined;
type RecordToWrite = { ref: PdfRefValue; value: PdfValue } & (
    | { entry: string; mapped?: false }
    | { mapped: true }
);

export function rewritePdfDocument(model: PdfDocumentModel, filter: PdfRewriteFilter = () => undefined,
    options: { preservePageTree?:boolean; linearized?:boolean } = {}) {
    if (model.security.encrypted || model.trailer.entries.Encrypt !== undefined) throw new Error('An encrypted PDF requires an explicit output encryption policy');
    const sourceRoot = model.trailer.entries.Root;
    if (!isPdfRef(sourceRoot)) throw new Error('A PDF rewrite requires an indirect Catalog');
    const { overrides, pages } = options.preservePageTree
        ? { overrides:new Map<string, PdfValue>(), pages:model.getPages() } : getPageTreeOverrides(model);
    const refs = new Map<string, PdfRefValue>();
    const records: RecordToWrite[] = [];
    const direct = (value: PdfValue, entry: string): MappedValue => {
        const replacement = filter(value, entry);
        if (replacement === omitPdfValue) return omitPdfValue;
        return replacement === undefined ? value : replacement;
    };
    const register = (ref: PdfRefValue, entry: string): PdfRefValue | typeof omitPdfValue => {
        const key = keyOf(ref);
        const known = refs.get(key);
        if (known) return known;
        const object = model.objects.get(key);
        if (!object) throw new Error('Unresolved reachable PDF reference ' + key);
        const value = direct(overrides.get(key) ?? object.value, entry);
        if (value === omitPdfValue) return omitPdfValue;
        const target = { kind:'ref' as const, objectNumber:records.length+1, generationNumber:0 };
        refs.set(key, target);
        records.push({ ref:target, value, entry });
        return target;
    };
    const mapEntries = (entries: Record<string, PdfValue>) => {
        const output: Record<string, PdfValue> = {};
        for (const [key,value] of Object.entries(entries)) {
            const remapped = map(value, key);
            if (remapped === omitPdfValue || (key === 'AF' || key === 'Annots') && isList(remapped) && !remapped.length) continue;
            Object.defineProperty(output, key, { value:remapped, enumerable:true });
        }
        return output;
    };
    function map(value: PdfValue, entry: string): MappedValue {
        if (isPdfRef(value)) {
            if (direct(model.resolve(value), entry) === omitPdfValue) return omitPdfValue;
            return register(value, entry);
        }
        return mapDirect(direct(value, entry), entry);
    }
    function mapDirect(value: MappedValue, entry: string): MappedValue {
        if (value === omitPdfValue) return value;
        if (isList(value)) return value.map(item => map(item, entry)).filter(item => item !== omitPdfValue);
        if (isPdfRef(value)) return map(value, entry);
        if (isPdfDict(value)) return { ...value, entries:mapEntries((value).entries) };
        if (isPdfStream(value)) {
            const { Length, ...preserved } = value.dict.entries;
            return { ...value, dict:{ ...value.dict, entries:mapEntries(preserved) } };
        }
        return value;
    }
    const root = map(sourceRoot, 'Root');
    if (!isPdfRef(root)) throw new Error('A PDF rewrite must retain the Catalog');
    const infoValue = model.trailer.entries.Info;
    let info = infoValue === undefined ? undefined : map(infoValue, 'Info');
    if (isPdfDict(info)) {
        const ref = { kind:'ref' as const, objectNumber:records.length+1, generationNumber:0 };
        // A tolerated direct Info dictionary becomes a valid indirect trailer entry in the copy.
        // It was already mapped, so its remapped references must not enter the source-register again.
        records.push({ ref, value:info, mapped:true });
        info = ref;
    }
    // Mapping one reference may register additional objects. Visit those in the same pass.
    for (const record of records) {
        if (record.mapped) continue;
        const mapped = mapDirect(record.value, record.entry);
        if (mapped === omitPdfValue) throw new Error('A PDF rewrite cannot omit an already assigned object');
        record.value = mapped;
    }
    if (info !== undefined && info !== omitPdfValue && info !== null && !isPdfRef(info)) throw new Error('Invalid PDF Info dictionary');
    const ids = model.resolve(model.trailer.entries.ID);
    const write=options.linearized ? createLinearizedPdf : createPdfFile;
    const bytes = write(records, root, isPdfRef(info) ? info : undefined, model.header.version, isList(ids) && typeof ids[0] === 'string' ? ids[0] : undefined);
    return { bytes, pages:pages.length, objects:records.length };
}
