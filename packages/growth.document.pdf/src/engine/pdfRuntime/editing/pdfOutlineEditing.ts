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
import type { Pdf2DocumentEditCommand, PdfPageModel } from '../pdfTypes.js';
import type { PdfDictValue, PdfRefValue, PdfValue } from '@mokrew/document/pdf/syntax/pdfValues';
import type { PdfDocumentModel } from '../document/pdfDocumentModel.js';
import { isPdfDict, isPdfRef, objectKey } from '@mokrew/document/pdf/syntax/pdfValues';
import { encodeFormValue as encodeTextValue } from './pdfTextAppearanceEditing.js';
import {
    editableOutlineItemContext,
    editableOutlineRootContext,
    parseOutlineRef,
    validateOutlineTitle,
} from './pdfEditingValidation.js';

import type { PendingWriter, CatalogBuilders } from './pdfCatalogWriter.js';

type View={x:number|null; y:number|null; zoom:number|null};
type Placement={parentOutlineId?:string|null; position?:number};
export type NewBookmark=Placement & {title:string; pageNumber:number; view?:View};
export type MovedBookmark=Placement & {outlineId:string};
export type BookmarkChanges={outlineId:string; title?:string; pageNumber?:number; view?:View};
type OutlineCommand=Extract<Pdf2DocumentEditCommand,{kind:'pdf.addOutlineItem'|'pdf.updateOutlineItem'|'pdf.moveOutlineItem'|'pdf.deleteOutlineItem'|'pdf.setOutlineItemOpen'}>;

interface OutlineWriter extends PendingWriter, Pick<CatalogBuilders,'name'> {
    getRootRef(): PdfRefValue | null;
    createRoot():PdfRefValue;
    nextRef():PdfRefValue;
    virtualPages:PdfPageModel[];
    sameRef(left:PdfRefValue,right:PdfRefValue):boolean;
}

export function isOutlineCommand(command:Pdf2DocumentEditCommand):command is OutlineCommand {
    return command.kind==='pdf.addOutlineItem' || command.kind==='pdf.updateOutlineItem' ||
        command.kind==='pdf.moveOutlineItem' || command.kind==='pdf.deleteOutlineItem' || command.kind==='pdf.setOutlineItemOpen';
}

function unsupported(command:{kind:string}):never {
    throw new TypeError(`Unsupported PDF outline edit: ${command.kind}`);
}

function refKey(value: PdfValue | undefined): string | null {
    return isPdfRef(value) ? objectKey(value.objectNumber, value.generationNumber) : null;
}

function modelDict(model: PdfDocumentModel, value: PdfValue | undefined, label: string) {
    if (!isPdfRef(value)) throw new Error(`PDF ${label} must be an indirect dictionary`);
    const object = model.objects.get(objectKey(value.objectNumber,value.generationNumber));
    if (!isPdfDict(object?.value)) throw new Error(`PDF ${label} is not an editable indirect dictionary`);
    return object.value;
}

function sameRef(left: PdfValue | undefined, right: PdfValue | undefined) {
    return isPdfRef(left) && isPdfRef(right)
        && left.objectNumber === right.objectNumber
        && left.generationNumber === right.generationNumber;
}

function assertOutlineMember(model: PdfDocumentModel, item: ReturnType<typeof editableOutlineItemContext>, rootRef: PdfRefValue) {
    const visited = new Set<string>();
    let current = item.dict;
    while (true) {
        const parentRef = current.entries.Parent;
        if (sameRef(parentRef, rootRef)) return;
        const key = refKey(parentRef);
        if (!key || visited.has(key)) throw new Error('PDF outline item is not part of the Catalog outline tree');
        visited.add(key);
        current = modelDict(model, parentRef, 'outline ancestor');
    }
}

function outlineChildRefs(model: PdfDocumentModel, containerRef: PdfRefValue) {
    const container = modelDict(model, containerRef, 'outline container');
    const children: PdfRefValue[] = [];
    const visited = new Set<string | null>();
    let currentRef = container.entries.First;
    while (isPdfRef(currentRef)) {
        const key = refKey(currentRef);
        if (visited.has(key)) throw new Error('PDF outline sibling list contains a cycle');
        visited.add(key);
        const item = modelDict(model, currentRef, 'outline item');
        if (!sameRef(item.entries.Parent, containerRef)) {
            throw new Error('PDF outline sibling has an inconsistent Parent reference');
        }
        children.push(currentRef);
        currentRef = item.entries.Next;
    }
    return children;
}

function collectOutlineSubtreeKeys(model: PdfDocumentModel, itemRef: PdfRefValue, keys = new Set<string>()) {
    const key = refKey(itemRef);
    if (!key || keys.has(key)) throw new Error('PDF outline subtree contains a cycle');
    keys.add(key);
    for (const childRef of outlineChildRefs(model, itemRef)) collectOutlineSubtreeKeys(model, childRef, keys);
    return keys;
}

function validatedOutlineParent(model: PdfDocumentModel, parentOutlineId: string | undefined | null, rootRef: PdfRefValue) {
    if (parentOutlineId === undefined || parentOutlineId === null) return { ref: rootRef, item: null };
    const item = editableOutlineItemContext(model, parentOutlineId);
    assertOutlineMember(model, item, rootRef);
    return { ref: item.ref, item };
}

function validatePosition(value: number | undefined, maximum: number) {
    if (value === undefined) return;
    if (!Number.isSafeInteger(value) || value < 1 || value > maximum) {
        throw new RangeError(`PDF outline position must be from 1 through ${maximum}`);
    }
}

function validateOutlineView(command: NewBookmark | BookmarkChanges) {
    if (command.view === undefined) return;
    const { x, y, zoom } = command.view;
    if (command.pageNumber === undefined || ![x, y, zoom].every(value => value === null || Number.isFinite(value))
        || (zoom !== null && zoom <= 0)) {
        throw new RangeError('PDF bookmark view requires a page, finite coordinates and a positive zoom, or null for unchanged values');
    }
}

export function validatePdfOutlineCommand(model: PdfDocumentModel, command: OutlineCommand, pageCount: number, validatePageNumber: (pageNumber: number, pageCount: number) => void) {
    const allowMissingRoot = command.kind === 'pdf.addOutlineItem' && command.parentOutlineId == null;
    const root = editableOutlineRootContext(model, allowMissingRoot);
    if (command.kind === 'pdf.addOutlineItem') {
        validateOutlineTitle(command.title);
        validatePageNumber(command.pageNumber, pageCount);
        validateOutlineView(command);
        if (!root) {
            if (command.position !== undefined) validatePosition(command.position, 1);
            return;
        }
        const parent = validatedOutlineParent(model, command.parentOutlineId, root.rootRef);
        validatePosition(command.position, outlineChildRefs(model, parent.ref).length + 1);
        return;
    }
    if (!root) throw new Error('PDF outline tree is missing');
    const item = editableOutlineItemContext(model, command.outlineId);
    assertOutlineMember(model, item, root.rootRef);
    if (command.kind === 'pdf.updateOutlineItem') {
        validateOutlineView(command);
        if (command.title === undefined && command.pageNumber === undefined) {
            throw new TypeError('PDF outline update must change title or pageNumber');
        }
        if (command.title !== undefined) validateOutlineTitle(command.title);
        if (command.pageNumber !== undefined) validatePageNumber(command.pageNumber, pageCount);
        return;
    }
    if (command.kind === 'pdf.setOutlineItemOpen') {
        if (typeof command.open !== 'boolean') throw new TypeError('PDF outline open state must be boolean');
        if (outlineChildRefs(model, item.ref).length === 0) {
            throw new Error('PDF outline leaf items do not have an open state');
        }
        return;
    }
    if (command.kind === 'pdf.moveOutlineItem') {
        const parent = validatedOutlineParent(model, command.parentOutlineId, root.rootRef);
        if (sameRef(parent.ref, item.ref)) throw new Error('PDF outline item cannot parent itself');
        if (parent.item) {
            let current = parent.item.dict;
            const visited = new Set<string>();
            while (true) {
                const parentRef = current.entries.Parent;
                if (sameRef(parentRef, item.ref)) throw new Error('PDF outline item cannot move below its descendant');
                if (sameRef(parentRef, root.rootRef)) break;
                const key = refKey(parentRef);
                if (!key || visited.has(key)) throw new Error('PDF outline ancestor chain is invalid');
                visited.add(key);
                current = modelDict(model, parentRef, 'outline ancestor');
            }
        }
        const oldParentRef = item.dict.entries.Parent;
        const targetCount = outlineChildRefs(model, parent.ref)
            .filter((childRef) => !sameRef(childRef, item.ref) || !sameRef(oldParentRef, parent.ref))
            .length;
        validatePosition(command.position, targetCount + 1);
        return;
    }
    if (command.kind !== 'pdf.deleteOutlineItem') unsupported(command);
    const subtreeKeys = collectOutlineSubtreeKeys(model, item.ref);
    const allowedReferences = new Set([
        ...subtreeKeys,
        ...[item.dict.entries.Parent, item.dict.entries.Prev, item.dict.entries.Next]
            .map(refKey)
            .filter(Boolean),
    ]);
    for (const key of subtreeKeys) {
        const external = (model.objectReferences.incoming.get(key) ?? [])
            .filter(({ fromKey }) => !allowedReferences.has(fromKey));
        if (external.length > 0) {
            throw new Error('PDF outline deletion is blocked because the bookmark branch has external references');
        }
    }
}

function pendingChildRefs(context: OutlineWriter, containerRef: PdfRefValue) {
    const container = context.pendingDict(containerRef);
    if (!container) throw new Error('PDF outline container is not an editable indirect dictionary');
    const children: PdfRefValue[] = [];
    const visited = new Set<string | null>();
    let currentRef = container.entries.First;
    while (isPdfRef(currentRef)) {
        const key = refKey(currentRef);
        if (visited.has(key)) throw new Error('PDF outline sibling list contains a cycle');
        visited.add(key);
        const item = context.pendingDict(currentRef);
        if (!item) throw new Error('PDF outline item is not an editable indirect dictionary');
        children.push(currentRef);
        currentRef = item.entries.Next;
    }
    return children;
}

function replaceLink(context: OutlineWriter, itemRef: PdfRefValue, key: string, value: PdfRefValue | null) {
    const item = context.pendingDict(itemRef);
    if (!item) throw new Error('PDF outline item is not an editable indirect dictionary');
    const entries = { ...item.entries };
    if (value) entries[key] = value;
    else delete entries[key];
    context.replaceEntries(itemRef, entries);
}

function detachOutlineItem(context: OutlineWriter, itemRef: PdfRefValue) {
    const item = context.pendingDict(itemRef);
    if (!item || !isPdfRef(item.entries.Parent)) throw new Error('PDF outline item has no editable Parent');
    const parentRef = item.entries.Parent;
    const children = pendingChildRefs(context, parentRef);
    const index = children.findIndex((candidate) => context.sameRef(candidate, itemRef));
    if (index < 0) throw new Error('PDF outline item is absent from its Parent sibling list');
    const previousRef = children[index - 1] ?? null;
    const nextRef = children[index + 1] ?? null;
    if (previousRef) replaceLink(context, previousRef, 'Next', nextRef);
    if (nextRef) replaceLink(context, nextRef, 'Prev', previousRef);
    const parent = context.pendingDict(parentRef);
    if (!parent) throw new Error('PDF outline item has no editable Parent');
    const parentEntries = { ...parent.entries };
    if (index === 0) {
        if (nextRef) parentEntries.First = nextRef;
        else delete parentEntries.First;
    }
    if (index === children.length - 1) {
        if (previousRef) parentEntries.Last = previousRef;
        else delete parentEntries.Last;
    }
    context.replaceEntries(parentRef, parentEntries);
    const detachedEntries = { ...item.entries };
    delete detachedEntries.Prev;
    delete detachedEntries.Next;
    context.replaceEntries(itemRef, detachedEntries);
}

function attachOutlineItem(context: OutlineWriter, itemRef: PdfRefValue, parentRef: PdfRefValue, position: number | undefined) {
    const children = pendingChildRefs(context, parentRef);
    const insertionIndex = position === undefined ? children.length : position - 1;
    const previousRef = children[insertionIndex - 1] ?? null;
    const nextRef = children[insertionIndex] ?? null;
    const item = context.pendingDict(itemRef);
    if (!item) throw new Error('PDF outline item is not an editable indirect dictionary');
    const entries:PdfDictValue['entries'] = { ...item.entries, Parent: parentRef };
    if (previousRef) entries.Prev = previousRef;
    else delete entries.Prev;
    if (nextRef) entries.Next = nextRef;
    else delete entries.Next;
    context.replaceEntries(itemRef, entries);
    if (previousRef) replaceLink(context, previousRef, 'Next', itemRef);
    if (nextRef) replaceLink(context, nextRef, 'Prev', itemRef);
    const parent = context.pendingDict(parentRef);
    if (!parent) throw new Error('PDF outline item has no editable Parent');
    const parentEntries = { ...parent.entries };
    if (!previousRef) parentEntries.First = itemRef;
    if (!nextRef) parentEntries.Last = itemRef;
    context.replaceEntries(parentRef, parentEntries);
}

function recomputeOutlineCounts(context: OutlineWriter) {
    const rootRef = context.getRootRef();
    if (!rootRef) return;
    const visited = new Set<string>();
    const visit = (itemRef: PdfRefValue): {visible:number} => {
        const key = refKey(itemRef);
        if (!key || visited.has(key)) throw new Error('PDF outline tree contains a cycle');
        visited.add(key);
        const item = context.pendingDict(itemRef);
        if (!item) throw new Error('PDF outline item is not an editable indirect dictionary');
        const childMetrics = pendingChildRefs(context, itemRef).map(visit);
        // Count describes what expanding this item reveals. Descendants of a closed child stay hidden.
        const descendants = childMetrics.reduce((sum, child) => sum + child.visible, 0);
        const wasClosed = typeof item.entries.Count === 'number' && item.entries.Count < 0;
        const entries = { ...item.entries };
        if (descendants > 0) entries.Count = (wasClosed ? -1 : 1) * descendants;
        else delete entries.Count;
        context.replaceEntries(itemRef, entries);
        return { visible: 1 + (wasClosed ? 0 : descendants) };
    };
    const root = context.pendingDict(rootRef);
    if (!root) throw new Error('PDF outline root is not an editable indirect dictionary');
    const visible = pendingChildRefs(context, rootRef).map(visit)
        .reduce((sum, child) => sum + child.visible, 0);
    context.replaceEntries(rootRef, { ...root.entries, Count: visible });
}

export function writePdfOutlineCommand(context: OutlineWriter, command: OutlineCommand) {
    let rootRef = context.getRootRef();
    const destination = (page: PdfPageModel) => (command.kind==='pdf.addOutlineItem' || command.kind==='pdf.updateOutlineItem') && command.view ? [page.pageRef,context.name('XYZ'),command.view.x,command.view.y,command.view.zoom]
        : [page.pageRef,context.name('Fit')];
    if (command.kind === 'pdf.addOutlineItem') {
        if (!rootRef) rootRef = context.createRoot();
        const parentRef = command.parentOutlineId == null ? rootRef : parseOutlineRef(command.parentOutlineId);
        if (!parentRef) throw new Error('PDF outline parent cannot be written');
        const page = context.virtualPages[command.pageNumber - 1];
        if (!page?.pageRef) throw new Error('PDF outline destination page is not an editable indirect object');
        const itemRef = context.nextRef();
        context.replaceEntries(itemRef, {
            Title: encodeTextValue(command.title.trim()),
            Dest: destination(page),
        });
        attachOutlineItem(context, itemRef, parentRef, command.position);
    }
    else if (command.kind === 'pdf.updateOutlineItem') {
        const itemRef = parseOutlineRef(command.outlineId);
        const item = itemRef ? context.pendingDict(itemRef) : null;
        if (!itemRef || !item) throw new Error(`PDF outline item cannot be written: ${command.outlineId}`);
        const entries = { ...item.entries };
        if (command.title !== undefined) entries.Title = encodeTextValue(command.title.trim());
        if (command.pageNumber !== undefined) {
            const page = context.virtualPages[command.pageNumber - 1];
            if (!page?.pageRef) throw new Error('PDF outline destination page is not an editable indirect object');
            entries.Dest = destination(page);
            delete entries.A;
        }
        context.replaceEntries(itemRef, entries);
    }
    else if (command.kind === 'pdf.moveOutlineItem') {
        const itemRef = parseOutlineRef(command.outlineId);
        const parentRef = command.parentOutlineId == null ? rootRef : parseOutlineRef(command.parentOutlineId);
        if (!itemRef || !parentRef) throw new Error('PDF outline move references cannot be written');
        detachOutlineItem(context, itemRef);
        attachOutlineItem(context, itemRef, parentRef, command.position);
    }
    else if (command.kind === 'pdf.setOutlineItemOpen') {
        const itemRef = parseOutlineRef(command.outlineId);
        const item = itemRef ? context.pendingDict(itemRef) : null;
        if (!itemRef || !item || typeof item.entries.Count !== 'number' || item.entries.Count === 0) {
            throw new Error(`PDF outline item has no writable open state: ${command.outlineId}`);
        }
        context.replaceEntries(itemRef, {
            ...item.entries,
            Count: (command.open ? 1 : -1) * Math.abs(item.entries.Count),
        });
    }
    else if (command.kind === 'pdf.deleteOutlineItem') {
        const itemRef = parseOutlineRef(command.outlineId);
        if (!itemRef) throw new Error(`PDF outline item cannot be deleted: ${command.outlineId}`);
        detachOutlineItem(context, itemRef);
    }
    else {
        unsupported(command);
    }
    recomputeOutlineCounts(context);
}
