// @ts-nocheck
import { isDeepStrictEqual } from 'node:util';
import { applyPdfDocumentAstMutation, readPdfAstContentStream, readPdfAstOperation } from '../document/pdfDocumentAst.js';
import { isPdfRef, objectKey } from '../syntax/pdfValues.js';
import { freezePdfDocumentCommand, preparePdfDocumentOperation } from './pdfDocumentCommand.js';

function conflict(message, code = 'PDF_AST_REVISION_CONFLICT') {
    return Object.assign(new Error(message), { code });
}

function checkRevision(base, selection) {
    if (selection.documentId !== undefined && selection.documentId !== base.documentId) {
        throw conflict('PDF AST target belongs to a different document', 'PDF_AST_INVALID_SELECTION');
    }
    if (selection.revision !== undefined && selection.revision !== base.revision) {
        throw conflict('PDF AST target revision is stale');
    }
}

function sameReference(left, right) {
    return isPdfRef(left) && isPdfRef(right)
        && left.objectNumber === right.objectNumber && left.generationNumber === right.generationNumber;
}

function pageContents(model, page) {
    const contents = page.dict.entries.Contents;
    const resolved = model.resolve(contents);
    return Array.isArray(resolved) ? resolved : [contents];
}

function normalizeAstTarget(base, staged, command) {
    checkRevision(base, command);
    const target = command.target;
    if (!target || typeof target !== 'object' || Array.isArray(target)) return command;
    checkRevision(base, target);
    if (target.nodeId === undefined) {
        if (target.documentId === undefined && target.revision === undefined) return command;
        const { documentId, revision, ...position } = target;
        return { ...command, target: position };
    }
    if (typeof target.nodeId !== 'string' || target.documentId === undefined || target.revision === undefined) {
        throw conflict('PDF AST target requires a document ID, revision, and node ID', 'PDF_AST_INVALID_SELECTION');
    }
    const original = readPdfAstOperation(base, target.nodeId);
    const selected = original && readPdfAstOperation(staged, target.nodeId);
    if (!selected?.ref) throw conflict('PDF AST target no longer identifies a live content node', 'PDF_AST_INVALID_SELECTION');
    const { ref, operatorIndex, operation } = selected;
    const { documentId, revision, nodeId, ...position } = target;
    let pageNumber = command.pageNumber;
    if (Number.isSafeInteger(pageNumber)) {
        const original = base.model.getPages()[pageNumber - 1];
        const pages = staged.model.getPages();
        const pageIndex = original && pages.findIndex(page => sameReference(page.pageRef, original.pageRef));
        if (pageIndex === undefined || pageIndex < 0) {
            throw conflict('PDF AST target page no longer exists', 'PDF_AST_INVALID_SELECTION');
        }
        pageNumber = pageIndex + 1;
        const current = pageContents(staged.model, pages[pageIndex]);
        const hits = current.flatMap((value, index) => sameReference(value, ref) ? [index] : []);
        if (hits.length === 0) {
            throw conflict('PDF AST target is outside the selected page', 'PDF_AST_INVALID_SELECTION');
        }
        if (position.streamIndex !== undefined) {
            const prior = pageContents(base.model, original);
            if (!sameReference(prior[position.streamIndex], ref)) {
                throw conflict('PDF AST target does not match its page occurrence', 'PDF_AST_INVALID_SELECTION');
            }
            if (hits.length === 1) position.streamIndex = hits[0];
            else if (!isDeepStrictEqual(prior, current)) {
                throw conflict('PDF AST target page occurrence changed', 'PDF_AST_INVALID_SELECTION');
            }
        }
    }
    if (command.kind === 'pdf.replaceText' && position.textOperandIndex === undefined && operation.operator !== 'TJ') {
        position.textOperandIndex = 0;
    }
    if (position.transformOperatorIndex !== undefined) {
        const transform = original.contentAst.nodes[position.transformOperatorIndex];
        position.transformOperatorIndex = selected.contentAst.nodes.findIndex(node => node.meta.nodeId === transform?.meta.nodeId);
    }
    if (position.startOperatorIndex !== undefined) {
        const start = original.contentAst.nodes[position.startOperatorIndex];
        position.startOperatorIndex = selected.contentAst.nodes.findIndex(node => node.meta.nodeId === start?.meta.nodeId);
    }
    if (position.start !== undefined) position.start = position.startOperatorIndex === undefined
        ? operation.sourceSpan.start : selected.contentAst.nodes[position.startOperatorIndex]?.sourceSpan.start;
    if (position.end !== undefined) position.end = operation.sourceSpan.end;
    return { ...command, pageNumber, target: { ...position, operatorIndex,
        streamObjectNumber: ref.objectNumber, streamGenerationNumber: ref.generationNumber } };
}

function operationState(node) {
    if (!node) return undefined;
    const { operator, operands, inlineImage } = node;
    return { operator, operands, inlineImage };
}

function contentChanges(before, after) {
    const previous = new Map((before?.nodes ?? []).map(node => [node.meta.nodeId, node]));
    const current = new Map((after?.nodes ?? []).map(node => [node.meta.nodeId, node]));
    const changes = [];
    for (const id of new Set([...previous.keys(), ...current.keys()])) {
        const oldNode = previous.get(id);
        const newNode = current.get(id);
        if (isDeepStrictEqual(operationState(oldNode), operationState(newNode))) continue;
        changes.push({ kind: oldNode ? newNode ? 'replace-operation' : 'remove-operation' : 'insert-operation', nodeId: id });
    }
    const surviving = nodes => nodes.map(node => node.meta.nodeId).filter(id => previous.has(id) && current.has(id));
    const from = surviving(before?.nodes ?? []);
    const to = surviving(after?.nodes ?? []);
    if (!isDeepStrictEqual(from, to)) {
        for (const [index, nodeId] of to.entries()) {
            if (nodeId !== from[index]) changes.push({ kind: 'move-operation', nodeId });
        }
    }
    return changes;
}

const editorOperationName = /^[a-z][A-Za-z0-9]*$/u;

// These commands describe persisted replay, which stays internal to the PDF editor.
export function pdfEditorIntent(command) {
    if (command.kind === 'document.batch') {
        return { operation: 'batch', edits: command.commands.map(pdfEditorIntent) };
    }
    const { kind, ...details } = command;
    if (typeof kind !== 'string' || !kind.startsWith('pdf.')) throw new TypeError('Expected a PDF editor operation');
    return { ...details, operation: kind.slice(4) };
}

export function resolvePdfEditorSelection(ast, edit) {
    return normalizeAstTarget(ast, ast, editorReplayInput(edit));
}

function editorReplayInput(edit, nested = false) {
    if (!edit || typeof edit !== 'object' || Array.isArray(edit) || typeof edit.operation !== 'string'
        || !editorOperationName.test(edit.operation) || Object.hasOwn(edit, 'kind')) {
        throw new TypeError('Expected a PDF editor operation');
    }
    const { operation, ...details } = edit;
    if (operation === 'setTextBlockGeometry') {
        const target = details.target;
        if (!target || typeof target !== 'object' || typeof target.documentId !== 'string'
            || typeof target.nodeId !== 'string' || !Number.isSafeInteger(target.revision)) {
            throw new TypeError('Select a text block from the current PDF AST');
        }
    }
    if (operation !== 'batch') return { ...details, kind: 'pdf.' + operation };
    const { edits, ...scope } = details;
    if (nested || !Array.isArray(edits) || edits.length === 0 || edits.length > 1_000) {
        throw new RangeError('A PDF edit batch requires 1 to 1,000 individual operations');
    }
    return { ...scope, kind: 'document.batch', commands: edits.map(item => editorReplayInput(item, true)) };
}

export function editPdfDocumentAst(before, edit, { clock, validateCommand, buildMutation, preflight, validateResult }) {
    const command = edit && Object.hasOwn(edit, 'operation') ? editorReplayInput(edit) : edit;
    if (!command || typeof command.kind !== 'string') throw new TypeError('PDF edit command requires a kind');
    checkRevision(before, command);
    const batch = command.kind === 'document.batch';
    const commands = batch ? command.commands : [command];
    if (!Array.isArray(commands) || commands.length === 0) throw new RangeError('PDF document batch commands must not be empty');
    if (commands.length > 1_000) throw new RangeError('PDF document batch cannot contain more than 1,000 commands');
    if (commands.some(operation => !operation || typeof operation.kind !== 'string' || operation.kind === 'document.batch')) {
        throw new TypeError('PDF document batch must contain non-batch edit commands');
    }
    preflight?.(commands);
    let after = before;
    const references = new Map();
    const content = new Set();
    const normalized = [];
    for (const operation of commands) {
        const resolved = normalizeAstTarget(before, after, operation);
        const prepared = preparePdfDocumentOperation(resolved, clock);
        validateCommand(after.model, prepared);
        const mutation = buildMutation(after.model, [prepared]);
        after = applyPdfDocumentAstMutation(after, mutation);
        for (const { ref } of mutation.objects ?? []) references.set(objectKey(ref.objectNumber, ref.generationNumber), ref);
        for (const { ref } of mutation.contentStreams ?? []) {
            const id = objectKey(ref.objectNumber, ref.generationNumber);
            references.set(id, ref);
            content.add(id);
        }
        // Saved history replays against the exact prefix that the resolved position was validated against.
        const { revision, documentId, ...replay } = prepared;
        normalized.push(replay);
    }
    const structuralChanges = [];
    for (const [id, ref] of references) {
        const oldObject = before.objectNodes.get(id);
        const newObject = after.objectNodes.get(id);
        const operations = content.has(id) ? contentChanges(
            readPdfAstContentStream(before, ref), readPdfAstContentStream(after, ref)) : [];
        if (operations.length === 0 && isDeepStrictEqual(oldObject?.value, newObject?.value)) continue;
        const { objectNumber, generationNumber } = ref;
        structuralChanges.push({ kind: 'replace-object', nodeId: `pdf:object:${objectNumber}:${generationNumber}`,
            objectNumber, generationNumber });
        structuralChanges.push(...operations);
    }
    if (!isDeepStrictEqual(before.model.trailer.entries, after.model.trailer.entries)) {
        structuralChanges.push({ kind: 'replace-trailer', nodeId: 'pdf:document' });
    }
    if (structuralChanges.length === 0) return { ast: before, structuralChanges };
    validateResult?.(after);
    return { ast: after, structuralChanges,
        replayCommand: freezePdfDocumentCommand(batch ? { kind: command.kind, commands: normalized } : normalized[0]) };
}
