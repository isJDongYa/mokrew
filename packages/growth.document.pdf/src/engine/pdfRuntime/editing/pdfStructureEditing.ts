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
import type { PdfLogicalStructureSnapshot, PdfStructureElementSnapshot, Pdf2DocumentEditCommand } from '../pdfTypes.js';
import type { PdfDictValue, PdfRefValue, PdfValue } from '@mokrew/document/pdf/syntax/pdfValues';
import type { PdfDocumentModel } from '../document/pdfDocumentModel.js';
import { collectPdfNameTree } from '../document/pdfDocumentStructureHelpers.js';
import { editPdfNameTree } from './pdfNameTreeEditing.js';
import { isStandardPdfStructureRole } from '../document/pdfStructureRoles.js';
import { extractPdfLogicalStructure } from '../document/pdfLogicalStructure.js';
import { pdfNameValue } from '@mokrew/document/pdf/syntax/pdfValueAccessors';
import { isPdfDict, isPdfRef } from '@mokrew/document/pdf/syntax/pdfValues';
import { parseRefSnapshot, validatePdfTextString } from './pdfEditingValidation.js';
import { encodeFormValue } from './pdfTextAppearanceEditing.js';
import { samePdfRef } from './pdfSessionMutationValues.js';
import { maxPdfObjectNumber, pdfDict, pdfName, pdfRef } from '@mokrew/document/pdf/syntax/pdfObjectValues';


export type ElementEdit = {elementId:string; role?:string; alternateDescription?:string|null};
export type OrderEdit = {parentId:string; order:string[]};
export type HeadersEdit = {elementId:string; headerIds:string[]};
type Mutation = Extract<Pdf2DocumentEditCommand,{kind:'pdf.setStructureElement'|'pdf.setStructureOrder'|'pdf.setStructureTableHeaders'}>;

function requireDictionary(value: PdfValue | undefined): PdfDictValue {
    if (!isPdfDict(value)) throw new Error('Missing PDF structure dictionary');
    return value;
}

export function isPdfStructureMutation(command: Pdf2DocumentEditCommand): command is Mutation {
    return ['pdf.setStructureElement', 'pdf.setStructureOrder', 'pdf.setStructureTableHeaders'].includes(command.kind);
}

function referenceForElement(structure: PdfLogicalStructureSnapshot, id: string) {
    const item = structure.elements.find(item => item.id === id);
    if (!item?.ref || item.mismatchedParent) throw new Error('PDF structure edit requires a reachable indirect structure element');
    const ref = parseRefSnapshot(item.ref);
    if (!ref) throw new Error('Invalid PDF structure reference');
    return {item, ref};
}

function structureRoleAllowed(role: string, item: PdfStructureElementSnapshot, structure: PdfLogicalStructureSnapshot) {
    if (typeof role !== 'string' || !/^[A-Za-z][A-Za-z0-9_.-]{0,63}$/u.test(role)) return false;
    if (!item.namespace) return isStandardPdfStructureRole(role,'PDF1.7') || Object.hasOwn(structure.roleMap, role);
    if (item.namespace.standard?.startsWith('PDF')) return isStandardPdfStructureRole(role,item.namespace.standard);
    const namespace = structure.namespaces?.find(namespace => namespace.ref === item.namespace?.ref);
    return Boolean(namespace && Object.hasOwn(namespace.roleMap,role));
}

function editStructureElement(model: PdfDocumentModel, command: ElementEdit, structure: PdfLogicalStructureSnapshot) {
    const { ref, item } = referenceForElement(structure, command.elementId);
    const dict = requireDictionary(model.resolve(ref));
    const entries = { ...dict.entries };
    if (command.role === undefined && command.alternateDescription === undefined) throw new TypeError('PDF structure edit must change a role or alternate description');
    if (command.role !== undefined && command.role !== item.type) {
        if (!structureRoleAllowed(command.role,item,structure)) throw new RangeError('PDF structure role is not defined in its current namespace');
        entries.S = pdfName(command.role);
    }
    if (command.alternateDescription === null) delete entries.Alt;
    else if (command.alternateDescription !== undefined) {
        validatePdfTextString(command.alternateDescription);
        if (command.alternateDescription.length > 4_096) throw new RangeError('PDF alternate description exceeds 4096 characters');
        entries.Alt = encodeFormValue(command.alternateDescription);
    }
    return { ref, value:pdfDict(entries) };
}

function editStructureReadingOrder(model: PdfDocumentModel, command: OrderEdit, structure: PdfLogicalStructureSnapshot) {
    const rootRef = model.trailer.entries.Root;
    const treeRef = requireDictionary(model.resolve(rootRef)).entries.StructTreeRoot;
    const parentRef = command.parentId === 'root' ? treeRef : referenceForElement(structure,command.parentId).ref;
    if (!isPdfRef(parentRef)) throw new Error('PDF reading order edit requires an indirect structure parent');
    const parent = requireDictionary(model.resolve(parentRef));
    const current = model.resolve(parent.entries.K);
    if (!isList(current)) throw new Error('PDF reading order requires an array of sibling children');
    const element = (value: PdfValue) => {
        const dictionary = isPdfRef(value) && model.resolve(value);
        return dictionary && isPdfDict(dictionary) && [null,'StructElem'].includes(pdfNameValue(dictionary.entries.Type)) && Boolean(pdfNameValue(dictionary.entries.S));
    };
    const siblings = current.filter(element);
    if (!isList(command.order) || command.order.length < 2 || command.order.length !== siblings.length
        || new Set(command.order).size !== siblings.length) throw new RangeError('PDF reading order requires exactly the current sibling element IDs');
    const order = command.order.map(id => {
        const { ref } = referenceForElement(structure,id);
        if (!siblings.some(sibling => samePdfRef(sibling, ref))) throw new Error('PDF reading order must keep every element under its current parent');
        return ref;
    });
    if (new Set(order.map(ref => ref.objectNumber + ':' + ref.generationNumber)).size !== siblings.length) {
        throw new Error('PDF reading order cannot duplicate a child');
    }
    let position = 0;
    const children = current.map(child => {
        if (!element(child)) return child;
        const ref = order[position++];
        if (!ref) throw new Error('Incomplete PDF structure order');
        return ref;
    });
    return { ref:parentRef, value:pdfDict({ ...parent.entries, K:children }) };
}

function ancestorTable(structure: PdfLogicalStructureSnapshot, item: PdfStructureElementSnapshot) {
    const parents = new Map(structure.elements.map(element => [element.ref, element]));
    const seen = new Set<string>();
    let parent = item.parentRef ? parents.get(item.parentRef) : undefined;
    while (parent?.ref && !seen.has(parent.ref)) {
        if (parent.effectiveRole?.role === 'Table') return parent.ref;
        seen.add(parent.ref);
        parent = parent.parentRef ? parents.get(parent.parentRef) : undefined;
    }
    return undefined;
}

function tableHeaderAttributes(model: PdfDocumentModel, current: PdfValue | undefined, keys: string[]) {
    const resolved = model.resolve(current);
    const entries = isList(resolved) ? [...resolved] : current === undefined ? [] : [current];
    let updated = false;
    for (let index = entries.length - 1; index >= 0; index--) {
        const attributes = model.resolve(entries[index]);
        if (!isPdfDict(attributes) || pdfNameValue(attributes.entries.O) !== 'Table') continue;
        const values = { ...attributes.entries };
        if (keys.length) values.Headers = keys;
        else delete values.Headers;
        entries[index] = pdfDict(values);
        updated = true;
        break;
    }
    if (!updated && keys.length) entries.push(pdfDict({ O:pdfName('Table'), Headers:keys }));
    return entries.length > 1 ? entries : entries[0];
}

function editTableCellHeaders(model: PdfDocumentModel, command: HeadersEdit, structure: PdfLogicalStructureSnapshot) {
    const { ref:cellRef, item:cell } = referenceForElement(structure,command.elementId);
    const tableRef = ancestorTable(structure,cell);
    if (!tableRef || !cell.effectiveRole || !['TD','TH'].includes(cell.effectiveRole.role ?? '')) throw new Error('PDF header links require a table cell');
    if (!isList(command.headerIds) || command.headerIds.length > 128 || new Set(command.headerIds).size !== command.headerIds.length) {
        throw new TypeError('PDF table header links require distinct structure element IDs');
    }

    const rootRef = model.catalog.entries.StructTreeRoot;
    const root = requireDictionary(model.resolve(rootRef));
    const entries = new Map(collectPdfNameTree(model,root.entries.IDTree).entries.map(entry => [entry.name,entry.value]));
    const identified = new Set(structure.elements.flatMap(element => {
        const value = element.ref && model.resolve(parseRefSnapshot(element.ref));
        const id = isPdfDict(value) ? value.entries.ID : undefined;
        return typeof id === 'string' ? [id] : [];
    }));
    const objects: Array<import('@mokrew/document/pdf/syntax/pdfValues').PdfDocumentMutation['objects'][number]> = [];
    let dirtyTree = false;
    let objectNumber = maxPdfObjectNumber(model);
    const keys = command.headerIds.map(id => {
        const { ref, item } = referenceForElement(structure,id);
        if (item.effectiveRole?.role !== 'TH' || item.id === cell.id || ancestorTable(structure,item) !== tableRef) {
            throw new Error('PDF header links must identify different header cells in the same table');
        }
        const header = requireDictionary(model.resolve(ref));
        let key = header.entries.ID;
        if (typeof key !== 'string' || !key.length) {
            const prefix = 'header-' + ref.objectNumber + '-' + ref.generationNumber;
            key = prefix;
            for (let suffix = 2; entries.has(key) || identified.has(key); suffix++) key = prefix + '-' + suffix;
            identified.add(key);
            objects.push({ ref, value:pdfDict({ ...header.entries, ID:key }) });
        }
        if (entries.has(key) && !samePdfRef(entries.get(key),ref)) throw new Error('PDF table header ID already resolves to a different element');
        if (!entries.has(key)) { entries.set(key,ref); dirtyTree = true; }
        return key;
    });
    const cellEntries = { ...requireDictionary(model.resolve(cellRef)).entries };
    const attribute = tableHeaderAttributes(model,cellEntries.A,keys);
    if (attribute) cellEntries.A = attribute;
    else delete cellEntries.A;
    objects.push({ ref:cellRef, value:pdfDict(cellEntries) });
    if (dirtyTree) {
        if (!isPdfRef(rootRef)) throw new Error('PDF table header indexing requires an indirect structure tree');
        const ref = pdfRef(++objectNumber);
        const tree = editPdfNameTree({
            resolve:value=>model.resolve(value),
            nextRef:()=>pdfRef(++objectNumber),
            replaceEntries:(ref: PdfRefValue,entries: Record<string, PdfValue>)=>objects.push({ref,value:pdfDict(entries)}),
        },root.entries.IDTree,[...entries].map(([name,value])=>({name,value})));
        objects.push({ ref, value:pdfDict(tree) },{ ref:rootRef, value:pdfDict({ ...root.entries, IDTree:ref }) });
    }
    return { objects };
}

export function planPdfStructureMutation(model: PdfDocumentModel, command: Mutation) {
    const structure = extractPdfLogicalStructure(model);
    if (!structure) throw new Error('This PDF does not declare a structure tree');
    if (command.kind === 'pdf.setStructureTableHeaders') return editTableCellHeaders(model, command, structure);
    return { objects:[command.kind === 'pdf.setStructureOrder'
        ? editStructureReadingOrder(model,command,structure) : editStructureElement(model,command,structure)] };
}
