// @ts-nocheck
// Ported from Echo Ink Studio echoink.growth.document.pdf/src/pdfRuntime/editing/pdfPageSequence.mjs
import { isPdfDict, isPdfName, isPdfRef, objectKey } from '../syntax/pdfValues.js';
import { effectivePdfVersion } from '../document/pdfDocumentHeader.js';
import { readPdfLegacyPresentationHidden } from '../document/pdfPresentationStructure.js';

const PAGE_TREE_DEPTH_LIMIT = 256;
const PAGE_TREE_NODE_LIMIT = 100_000;
const INHERITABLE_PAGE_ENTRIES = Object.freeze(['Resources', 'MediaBox', 'CropBox', 'Rotate']);

export function validateCurrentPageNumber(pageNumber, pageCount) {
    if (!Number.isSafeInteger(pageNumber) || pageNumber < 1 || pageNumber > pageCount) {
        throw new RangeError(`PDF page is outside the document: ${pageNumber}`);
    }
}

export function validatePagePosition(position, maximum, operation) {
    if (!Number.isSafeInteger(position) || position < 1 || position > maximum) {
        throw new RangeError(`PDF page ${operation} position must be between 1 and ${maximum}: ${position}`);
    }
}

export function effectivePageCount(original, commands) {
    return commands.reduce((count, command) => ['pdf.insertBlankPage', 'pdf.duplicatePage'].includes(command.kind)
        ? count + 1
        : command.kind === 'pdf.keepPages' ? command.pageNumbers.length
        : command.kind === 'pdf.deletePage' ? count - 1 : count, original);
}

export function effectiveVirtualPages(originalPages, commands) {
    const pages = originalPages.map((page) => ({ ...page }));
    for (const command of commands) {
        if (command.kind === 'pdf.insertBlankPage') pages.splice(command.position - 1, 0, { blank: true });
        else if (command.kind === 'pdf.duplicatePage') {
            const source = pages[command.pageNumber - 1];
            pages.splice(command.position - 1, 0, { ...source, duplicated: true });
        }
        else if (command.kind === 'pdf.deletePage') pages.splice(command.pageNumber - 1, 1);
        else if (command.kind === 'pdf.movePage') {
            const [page] = pages.splice(command.pageNumber - 1, 1);
            pages.splice(command.position - 1, 0, page);
        }
        else if (command.kind === 'pdf.keepPages') {
            const current = [...pages];
            pages.splice(0, pages.length, ...command.pageNumbers.map((pageNumber) => current[pageNumber - 1]));
        }
    }
    return pages;
}

export function validatePdfPageSelection(pageNumbers, pageCount) {
    if (!Array.isArray(pageNumbers) || pageNumbers.length === 0) {
        throw new RangeError('PDF page selection must not be empty');
    }
    if (pageNumbers.length > pageCount) {
        throw new RangeError('PDF page selection cannot contain more pages than the document');
    }
    const seen = new Set();
    for (const pageNumber of pageNumbers) {
        validateCurrentPageNumber(pageNumber, pageCount);
        if (seen.has(pageNumber)) {
            throw new RangeError(`PDF page selection contains a duplicate page number: ${pageNumber}`);
        }
        seen.add(pageNumber);
    }
}

export function pdfPageObjectKey(page) {
    if (!page?.pageRef) throw new Error('PDF page does not have an editable indirect object');
    return objectKey(page.pageRef.objectNumber, page.pageRef.generationNumber);
}

export function editablePageTreeContext(model, pages) {
    const rootRef = model.catalog.entries.Pages;
    if (!isPdfRef(rootRef)) throw new Error('PDF page management requires an indirect Pages root');
    const nodes = new Map();
    const parentByPageKey = new Map();
    const orderedPageKeys = [];
    const visiting = new Set();
    const visited = new Set();
    let visitedCount = 0;

    const walk = (nodeRef, parentRef, depth) => {
        if (!isPdfRef(nodeRef)) throw new Error('PDF Page Tree Kids must contain indirect Page or Pages references');
        if (depth > PAGE_TREE_DEPTH_LIMIT) throw new Error(`PDF Page Tree exceeds depth limit ${PAGE_TREE_DEPTH_LIMIT}`);
        const key = refKey(nodeRef);
        if (visiting.has(key)) throw new Error('PDF Page Tree contains a cycle');
        if (visited.has(key)) throw new Error('PDF Page Tree contains a duplicate Page or Pages reference');
        visiting.add(key);
        visited.add(key);
        visitedCount += 1;
        if (visitedCount > PAGE_TREE_NODE_LIMIT) throw new Error(`PDF Page Tree exceeds node limit ${PAGE_TREE_NODE_LIMIT}`);
        const object = model.objects.get(key);
        if (!isPdfDict(object?.value)) throw new Error(`PDF Page Tree object is not an editable dictionary: ${key}`);
        const value = object.value;
        const type = isPdfName(value.entries.Type) ? value.entries.Type.value : undefined;
        if (parentRef && !sameRef(value.entries.Parent, parentRef)) {
            throw new Error(`PDF Page Tree Parent does not match its containing Kids array: ${key}`);
        }
        if (type === 'Page') {
            if (!parentRef) throw new Error('PDF Page Tree root cannot be a Page');
            parentByPageKey.set(key, parentRef);
            orderedPageKeys.push(key);
            visiting.delete(key);
            return 1;
        }
        if (type !== 'Pages') throw new Error(`PDF Page Tree node has unsupported Type: ${type ?? 'missing'}`);
        if (!Array.isArray(value.entries.Kids)) throw new Error(`PDF Pages node requires a Kids array: ${key}`);
        nodes.set(key, { ref: nodeRef, value });
        let count = 0;
        for (const kid of value.entries.Kids) count += walk(kid, nodeRef, depth + 1);
        if (!Number.isSafeInteger(value.entries.Count) || value.entries.Count !== count) {
            throw new Error(`PDF Pages Count does not match descendant pages: ${key}`);
        }
        visiting.delete(key);
        return count;
    };

    const count = walk(rootRef, null, 0);
    const expectedPageKeys = pages.map(pdfPageObjectKey);
    if (count !== pages.length || orderedPageKeys.some((key, index) => key !== expectedPageKeys[index])) {
        throw new Error('PDF Page Tree order does not match the parsed page sequence');
    }
    if (nodes.get(refKey(rootRef)).value.entries.Parent !== undefined) {
        throw new Error('PDF Page Tree root must not have a Parent');
    }
    assertPageTreeNodesHaveNoExternalReferences(model, rootRef, nodes, new Set([...nodes.keys(), ...orderedPageKeys]));
    return { rootRef, root: nodes.get(refKey(rootRef)).value, nodes, parentByPageKey };
}

export function materializePdfPageTreeLeafEntries(model, page, parentRef) {
    if (!isPdfDict(page?.dict)) throw new Error('PDF page does not have an editable dictionary');
    const entries = { ...page.dict.entries, Parent: parentRef };
    for (const key of INHERITABLE_PAGE_ENTRIES) {
        if (entries[key] !== undefined) continue;
        const sourceRef = page.inheritance?.attributes?.[key]?.objectRef;
        const source = isPdfRef(sourceRef) ? model.objects.get(refKey(sourceRef))?.value : undefined;
        if (isPdfDict(source) && source.entries[key] !== undefined) entries[key] = source.entries[key];
        else entries[key] = effectivePageEntry(page, key);
    }
    if (entries.Hid === undefined) {
        const hidden=readPdfLegacyPresentationHidden(model,page.dict,page.inheritance?.ancestors ?? [],effectivePdfVersion(model));
        if (hidden!==undefined) entries.Hid=hidden;
    }
    return entries;
}

export function assertPageCanBeDetached(model, pageTree, page) {
    if (page.blank || page.created) return;
    const key = pdfPageObjectKey(page);
    const parentRef = pageTree.parentByPageKey.get(key);
    const parentKey = parentRef ? refKey(parentRef) : undefined;
    const externalReferences = (model.objectReferences.incoming.get(key) ?? []).filter(({ fromKey }) => fromKey !== parentKey);
    if (externalReferences.length > 0) {
        throw new Error('PDF page deletion is blocked because the page has references outside its Page Tree parent');
    }
}

function assertPageTreeNodesHaveNoExternalReferences(model, rootRef, nodes, treeKeys) {
    const catalogRef = model.trailer.entries.Root;
    const catalogKey = isPdfRef(catalogRef) ? refKey(catalogRef) : undefined;
    const rootKey = refKey(rootRef);
    for (const [key] of nodes) {
        const external = (model.objectReferences.incoming.get(key) ?? [])
            .filter(({ fromKey, path }) => {
                if (fromKey === catalogKey) return key !== rootKey || path.length !== 1 || path[0] !== 'Pages';
                if (!treeKeys.has(fromKey)) return true;
                if (path.length === 1 && path[0] === 'Parent') return false;
                return !nodes.has(fromKey) || path.length !== 2 || path[0] !== 'Kids';
            });
        if (external.length > 0) {
            throw new Error(`PDF Page Tree canonicalization is blocked because a Pages node has external references: ${key}`);
        }
    }
}

function effectivePageEntry(page, key) {
    if (key === 'Resources') return page.resources ?? { kind: 'dict', entries: {} };
    if (key === 'MediaBox') return [...(page.mediaBox ?? [0, 0, 612, 792])];
    if (key === 'CropBox') return [...(page.cropBox ?? page.mediaBox ?? [0, 0, 612, 792])];
    return Number.isFinite(page.rotation) ? page.rotation : 0;
}

function refKey(value) {
    return objectKey(value.objectNumber, value.generationNumber);
}

function sameRef(left, right) {
    return isPdfRef(left) && isPdfRef(right)
        && left.objectNumber === right.objectNumber
        && left.generationNumber === right.generationNumber;
}
