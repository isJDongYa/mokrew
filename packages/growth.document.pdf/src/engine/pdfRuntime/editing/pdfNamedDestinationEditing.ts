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
import { omitUndefined } from '@mokrew/contracts/field-values';
import type { Pdf2DocumentEditCommand, PdfDocumentMutation } from '../pdfTypes.js';
import type { PdfIndirectObject, PdfRefValue, PdfValue } from '@mokrew/document/pdf/syntax/pdfValues';
import type { PdfDocumentModel } from '../document/pdfDocumentModel.js';
import { decodePdfTextString } from '@mokrew/document/pdf/syntax/pdfTextString';
import { editPdfNameTree, pdfNameTreeTextKey } from './pdfNameTreeEditing.js';
import { collectPdfNamedDestinationContexts } from '../document/pdfDestinationStructure.js';
import { isPdfDict, isPdfName, isPdfRef, isPdfStream, objectKey } from '@mokrew/document/pdf/syntax/pdfValues';
import { validateCurrentPageNumber } from './pdfPageSequence.js';
import { validatePdfTextString } from './pdfEditingValidation.js';

export interface DestinationView {fit?:string;parameters?:(number|null)[]}
type DestinationCommand=Extract<Pdf2DocumentEditCommand,{kind:'pdf.addNamedDestination'|'pdf.updateNamedDestination'|'pdf.deleteNamedDestination'}>;
type PendingObjects=ReadonlyMap<string,PdfDocumentMutation['objects'][number]>;
type DestinationWriter=Pick<import('./pdfCatalogWriter.js').ObjectWriter,'model'|'addObject'> & {objects:PendingObjects};
type DestinationPage={pageRef?:PdfRefValue};
interface DestinationEntry extends DestinationView {
    name:string;
    rawName?:string;
    pageNumber?:number;
    source:string;
    entryValue?:PdfValue;
    edited?:boolean;
}
type Resolved=(value:PdfValue | undefined)=>PdfValue | undefined;
type Rewritten={value:PdfValue;changed:boolean};

export function isDestinationCommand(command:Pdf2DocumentEditCommand):command is DestinationCommand {
    return command.kind==='pdf.addNamedDestination' || command.kind==='pdf.updateNamedDestination' || command.kind==='pdf.deleteNamedDestination';
}

const FIT_PARAMETER_COUNTS = new Map([
    ['Fit', 0], ['FitB', 0],
    ['FitH', 1], ['FitBH', 1], ['FitV', 1], ['FitBV', 1],
    ['XYZ', 3], ['FitR', 4],
]);

function validateDestinationName(value: string, field = 'name') {
    if (typeof value !== 'string' || value.trim() !== value || value.length === 0 || value.length > 1_024) {
        throw new TypeError(`PDF named destination ${field} must be a non-empty string of at most 1024 characters`);
    }
    validatePdfTextString(value);
}

function normalizedDestinationView(command: DestinationView, current?: DestinationView) {
    const fit = command.fit ?? current?.fit ?? 'Fit';
    if (!FIT_PARAMETER_COUNTS.has(fit)) throw new TypeError(`PDF named destination fit is unsupported: ${fit}`);
    const parameters = command.parameters ?? (command.fit === undefined ? current?.parameters : undefined) ?? [];
    const expected = FIT_PARAMETER_COUNTS.get(fit);
    if (!Array.isArray(parameters) || parameters.length !== expected) {
        throw new TypeError(`PDF named destination ${fit} requires ${expected} view parameters`);
    }
    if (parameters.some((value) => value !== null && !Number.isFinite(value))) {
        throw new TypeError('PDF named destination view parameters must be finite numbers or null');
    }
    if (fit === 'FitR') {
        const [left, bottom, right, top] = parameters;
        if (left==null || bottom==null || right==null || top==null || right <= left || top <= bottom) {
            throw new RangeError('PDF named destination FitR rectangle requires finite right > left and top > bottom');
        }
    }
    if (fit === 'XYZ' && parameters[2] != null && parameters[2] <= 0) {
        throw new RangeError('PDF named destination XYZ zoom must be positive or null');
    }
    return { fit, parameters: [...parameters] };
}

// Resolve only the scalar at the use site. Another entry may share this string
// without referring to a local destination (for example a remote GoToR action).
function localDestinationKeys(entries: Record<string, PdfValue>, target: string, resolve: Resolved) {
    const keys = ['Dest', 'OpenAction'];
    const subtype = resolve(entries.S);
    if (isPdfName(subtype) && subtype.value === 'GoTo') keys.push('D');
    return keys.filter(key => valueMatchesName(resolve(entries[key]), target));
}

function valueMatchesName(value: PdfValue | undefined, target: string) {
    return typeof value === 'string' ? decodePdfTextString(value) === target : isPdfName(value) && value.value === target;
}

function valueReferencesName(resolve: Resolved, value: PdfValue, target: string, path: string, references: string[], visited: Set<object>) {
    if (!value || typeof value !== 'object' || isPdfRef(value) || visited.has(value)) return;
    visited.add(value);
    if (Array.isArray(value)) {
        value.forEach((entry, index) => valueReferencesName(resolve, entry, target, `${path}[${index}]`, references, visited));
        return;
    }
    const dictionary = isPdfStream(value) ? value.dict : isPdfDict(value) ? value : null;
    if (!dictionary) return;
    for (const key of localDestinationKeys(dictionary.entries, target, resolve)) references.push(`${path}/${key}`);
    for (const [key, entry] of Object.entries(dictionary.entries)) {
        valueReferencesName(resolve, entry, target, `${path}/${key}`, references, visited);
    }
}

export function collectPdfNamedDestinationReferences(model: PdfDocumentModel, target: string) {
    const references: string[] = [];
    const resolve = (value: PdfValue | undefined) => isPdfRef(value) ? model.objects.get(objectKey(value.objectNumber, value.generationNumber))?.value : value;
    for (const [key, object] of model.objects) {
        valueReferencesName(resolve, object.value, target, `${key}`, references, new Set<object>());
    }
    return references;
}

export function validatePdfNamedDestinationCommand(model: PdfDocumentModel, command: DestinationCommand) {
    const destinations = collectPdfNamedDestinationContexts(model);
    if (command.kind === 'pdf.addNamedDestination') {
        validateDestinationName(command.name);
        validateCurrentPageNumber(command.pageNumber, model.getPages().length);
        normalizedDestinationView(command);
        if (destinations.some(({ name }) => name === command.name)) {
            throw new Error(`PDF named destination already exists: ${command.name}`);
        }
        return;
    }
    validateDestinationName(command.destinationName, 'destinationName');
    const current = destinations.find(({ name }) => name === command.destinationName);
    if (!current) throw new RangeError(`PDF named destination was not found: ${command.destinationName}`);
    if (command.kind === 'pdf.deleteNamedDestination') {
        const references = collectPdfNamedDestinationReferences(model, command.destinationName);
        if (references.length > 0) {
            throw new Error(`PDF named destination is referenced by a bookmark, link, or action: ${command.destinationName}`);
        }
        return;
    }
    const kind:string=command.kind;
    if (kind !== 'pdf.updateNamedDestination') {
        throw new TypeError(`Unsupported PDF named destination command: ${kind}`);
    }
    if (command.name===undefined && command.pageNumber===undefined && command.fit===undefined && command.parameters===undefined) {
        throw new TypeError('PDF named destination update must change at least one property');
    }
    if (command.name !== undefined) {
        validateDestinationName(command.name);
        if (destinations.some(({ name }) => name !== command.destinationName && name === command.name)) {
            throw new Error(`PDF named destination already exists: ${command.name}`);
        }
    }
    if (command.pageNumber !== undefined) validateCurrentPageNumber(command.pageNumber, model.getPages().length);
    normalizedDestinationView(command, current);
}

function pendingValue(model: PdfDocumentModel, objects: PendingObjects, value: PdfValue | undefined) {
    if (!isPdfRef(value)) return value;
    const key = objectKey(value.objectNumber, value.generationNumber);
    return objects.get(key)?.value ?? model.objects.get(key)?.value;
}

function pendingDict(model: PdfDocumentModel, objects: PendingObjects, value: PdfValue | undefined) {
    const resolved = pendingValue(model, objects, value);
    return isPdfDict(resolved) ? resolved : null;
}

function destinationArray(entry: DestinationEntry, pages: readonly DestinationPage[], name: string | undefined) {
    const page = entry.pageNumber===undefined ? undefined : pages[entry.pageNumber - 1];
    if (!page?.pageRef) throw new Error(`PDF named destination page is not an editable indirect object: ${name}`);
    if (!entry.fit || !entry.parameters) throw new Error('PDF named destination has no view');
    return [page.pageRef, { kind: 'name' as const, value: entry.fit }, ...entry.parameters];
}

function rewriteValue(resolve: Resolved, value: PdfValue, from: string, to: PdfValue, visited = new Map<object, Rewritten>()): Rewritten {
    if (!value || typeof value !== 'object' || isPdfRef(value)) return { value, changed: false };
    const existing=visited.get(value);
    if (existing) return existing;
    if (Array.isArray(value)) {
        const output: PdfValue[] = [];
        const result:Rewritten = { value: output, changed: false };
        visited.set(value, result);
        for (const entry of value) {
            const next = rewriteValue(resolve, entry, from, to, visited);
            output.push(next.value);
            result.changed ||= next.changed;
        }
        if (!result.changed) result.value = value;
        return result;
    }
    const dictionary = isPdfStream(value) ? value.dict : isPdfDict(value) ? value : null;
    if (!dictionary) return { value, changed: false };
    const entries = { ...dictionary.entries };
    let changed = false;
    for (const key of localDestinationKeys(entries, from, resolve)) {
        entries[key] = to;
        changed = true;
    }
    const result:Rewritten = { value, changed };
    visited.set(value, result);
    for (const [key, entry] of Object.entries(entries)) {
        const next = rewriteValue(resolve, entry, from, to, visited);
        if (next.changed) { entries[key] = next.value; changed = true; }
    }
    result.changed = changed;
    if (changed) {
        const nextDict = { kind: 'dict' as const, entries };
        result.value = isPdfStream(value) ? { ...value, dict: nextDict } : nextDict;
    }
    return result;
}

function rewriteReferences({ model, objects, addObject }: DestinationWriter, from: string, to: string) {
    const sources = new Map<string,PdfIndirectObject>(model.objects);
    for (const [key, object] of objects) sources.set(key, { objectNumber: object.ref.objectNumber, generationNumber: object.ref.generationNumber, value: object.value });
    const resolve:Resolved = value => pendingValue(model, objects, value);
    for (const object of sources.values()) {
        const rewritten = rewriteValue(resolve, object.value, from, to);
        if (rewritten.changed) {
            addObject({ kind: 'ref' as const, objectNumber: object.objectNumber, generationNumber: object.generationNumber }, rewritten.value);
        }
    }
}

export function writePdfNamedDestinations({ model, commands, pages, catalogRef, objects, addObject, replaceEntries, nextRef, dict }: DestinationWriter & {
    pages: readonly DestinationPage[];
    commands: readonly Pdf2DocumentEditCommand[];
    catalogRef:PdfRefValue|null;
    replaceEntries:import('./pdfCatalogWriter.js').PendingWriter['replaceEntries'];
    nextRef():PdfRefValue;
    dict:import('./pdfCatalogWriter.js').CatalogBuilders['dict'];
}) {
    const edits = commands.filter(isDestinationCommand);
    if (edits.length === 0) return;
    if (!catalogRef) throw new Error('PDF named destination editing requires an editable indirect Catalog');

    const contexts = collectPdfNamedDestinationContexts(model);
    const entries: DestinationEntry[] = contexts.map((context) => ({ ...context }));
    const renames: [string, string][] = [];
    for (const command of edits) {
        if (command.kind === 'pdf.addNamedDestination') {
            const view = normalizedDestinationView(command);
            entries.push({ name: command.name, source: 'name-tree', pageNumber: command.pageNumber, ...view });
            continue;
        }
        const index = entries.findIndex(({ name }) => name === command.destinationName);
        if (index < 0) throw new Error(`PDF named destination cannot be written: ${command.destinationName}`);
        if (command.kind === 'pdf.deleteNamedDestination') {
            entries.splice(index, 1);
            continue;
        }
        const current = entries[index];
        if (!current) throw new Error('PDF named destination is missing');
        const view = normalizedDestinationView(command, current);
        const nextName = command.name ?? current.name;
        const rawName=nextName === current.name ? current.rawName : pdfNameTreeTextKey(nextName);
        entries[index] = omitUndefined({
            ...current,
            name: nextName,
            rawName,
            pageNumber: command.pageNumber ?? current.pageNumber,
            ...view,
            edited: true,
        });
        if (nextName !== current.name && rawName!==undefined) renames.push([current.name, rawName]);
    }
    for (const [from, to] of renames) rewriteReferences({ model, objects, addObject }, from, to);

    const catalog = pendingDict(model, objects, catalogRef);
    if (!catalog) throw new Error('PDF Catalog is not an editable indirect dictionary');
    const catalogEntries = { ...catalog.entries };

    const legacyValue = catalogEntries.Dests;
    const legacy = { ...(pendingDict(model, objects, legacyValue)?.entries ?? {}) };
    for (const context of contexts.filter(({ source }) => source === 'catalog-dests')) delete legacy[context.name];
    for (const entry of entries.filter(({ source }) => source === 'catalog-dests')) {
        legacy[entry.name] = entry.edited || entry.entryValue===undefined
            ? destinationArray(entry, pages, entry.name)
            : entry.entryValue;
    }
    if (Object.keys(legacy).length === 0) delete catalogEntries.Dests;
    else if (isPdfRef(legacyValue)) {
        replaceEntries(legacyValue, legacy);
        catalogEntries.Dests = legacyValue;
    }
    else catalogEntries.Dests = dict(legacy);

    const namesValue = catalogEntries.Names;
    const names = { ...(pendingDict(model, objects, namesValue)?.entries ?? {}) };
    const destsValue = names.Dests;
    const nameTreeEntries = entries.filter(({ source }) => source === 'name-tree');
    if (nameTreeEntries.length === 0) delete names.Dests;
    else {
        const dests = editPdfNameTree({resolve:value=>pendingValue(model,objects,value),replaceEntries,nextRef},
            destsValue,nameTreeEntries.map(entry=>({
                name:entry.rawName ?? pdfNameTreeTextKey(entry.name),
                value:entry.edited || !entry.entryValue ? destinationArray(entry,pages,entry.name) : entry.entryValue,
            })));
        if (isPdfRef(destsValue)) {
            replaceEntries(destsValue, dests);
            names.Dests = destsValue;
        }
        else {
            const destsRef = nextRef();
            replaceEntries(destsRef, dests);
            names.Dests = destsRef;
        }
    }
    if (Object.keys(names).length === 0) delete catalogEntries.Names;
    else if (isPdfRef(namesValue)) {
        replaceEntries(namesValue, names);
        catalogEntries.Names = namesValue;
    }
    else catalogEntries.Names = dict(names);
    replaceEntries(catalogRef, catalogEntries);
}
