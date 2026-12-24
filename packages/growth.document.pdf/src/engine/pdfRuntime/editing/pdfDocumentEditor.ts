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
import { itemAt, isList } from '@mokrew/contracts/field-values';
import type { ContentAst } from '../document/pdfDocumentContentAst.js';
import type { PdfEnvironment, Pdf2DocumentEditCommand } from '../pdfTypes.js';
import type { DocumentFields } from '@mokrew/contracts/document-engine';
import type { PdfReplayCommand } from './pdfDocumentCommand.js';
import { isCommandObject, isPdfCommand } from './pdfCommandInputs.js';
import type { PdfPageModel, PdfRefValue, PdfValue } from '@mokrew/document/pdf/syntax/pdfValues';
import type { PdfDocumentModel } from '../document/pdfDocumentModel.js';
import { extractPdfAcroFormFields } from '../document/pdfAcroformStructure.js';
import { pageLineage } from '../document/pdfChangeImpact.js';
import { verifyPdfTextClearance } from './pdfTextClearance.js';
import { planPdfObjectTransforms, readObjectTransform } from './pdfObjectTransform.js';
import { planPdfTableEdit } from './pdfTableCellEditing.js';
import { pdfSystemGlyphs } from '../font/pdfSystemGlyphs.js';
import { validatePdfDecoration } from './pdfPageDecorations.js';
import { resolveOcrCandidates } from '../document/pdfOcrCandidates.js';
import { isDeepStrictEqual } from 'node:util';
import { type PdfDocumentAst, applyPdfDocumentAstMutation, readPdfAstContentStream, readPdfAstOperation } from '../document/pdfDocumentAst.js';
import { isPdfRef, objectKey } from '@mokrew/document/pdf/syntax/pdfValues';
import { freezePdfDocumentCommand, preparePdfDocumentOperation } from './pdfDocumentCommand.js';

function conflict(message: string, code = 'PDF_AST_REVISION_CONFLICT') {
    return Object.assign(new Error(message), { code });
}

function checkRevision(base: Record<string, unknown>, selection: Record<string, unknown>) {
    if (selection.signedRevision!==undefined || selection.view==='signed-revision')
        throw conflict('PDF 签名历史修订只允许查看。','PDF_AST_INVALID_SELECTION');
    if (selection.documentId !== undefined && selection.documentId !== base.documentId) {
        throw conflict('PDF AST target belongs to a different document', 'PDF_AST_INVALID_SELECTION');
    }
    if (selection.revision !== undefined && selection.revision !== base.revision) {
        throw conflict('PDF AST target revision is stale');
    }
}

function sameReference(left: PdfValue | undefined, right: PdfRefValue) {
    return isPdfRef(left) && isPdfRef(right)
        && left.objectNumber === right.objectNumber && left.generationNumber === right.generationNumber;
}

function pageContents(model: PdfDocumentModel, page: PdfPageModel) {
    const contents = page.dict.entries.Contents;
    const resolved = model.resolve(contents);
    return isList(resolved) ? resolved : [contents];
}

export type PdfEditInput = DocumentFields | PdfReplayCommand;

// Only the external selection can refer to a page by ID, use relative rotation
// or omit stream coordinates. Resolve those references before decoding a command.
type Selection = DocumentFields & { kind: string };
function readSelection(value: unknown): Selection {
    if (!isCommandObject(value) || typeof value.kind !== 'string') throw new TypeError('PDF edit command requires a kind');
    return { ...value, kind: value.kind };
}

function selectionPath(value: unknown): value is DocumentFields[] {
    return isList(value) && value.length>0 && value.length<=16 && value.every(isCommandObject);
}

function selectionIndex(value: unknown): number {
    if (typeof value !== 'number' || !Number.isSafeInteger(value) || value<0)
        throw conflict('PDF AST target index is invalid', 'PDF_AST_INVALID_SELECTION');
    return value;
}

function normalizeAstTarget(base: PdfDocumentAst, staged: PdfDocumentAst, command: Selection): Selection {
    checkRevision(base, command);
    if (command.objectHandle!==undefined) {
        const handle=command.objectHandle;
        if (!isCommandObject(handle) || typeof handle.nodeId!=='string' || handle.revision===undefined || handle.documentId===undefined)
            throw conflict('PDF 对象编辑目标不完整','PDF_AST_INVALID_SELECTION');
        checkRevision(base,handle);
        let ref: string | undefined;
        if (command.kind==='pdf.setFormFieldValue') {
            const matches=extractPdfAcroFormFields(staged.model).filter(field=>field.terminal && field.name===command.fieldName);
            if (matches.length===1) ref=itemAt(matches, 0).ref;
        } else if (typeof command.annotationId==='string' && command.annotationId.startsWith('annot:')) {
            ref=command.annotationId.slice(6);
        }
        if (!ref || handle.nodeId!=='pdf:object:'+ref)
            throw conflict('PDF 编辑对象与查询目标不符','PDF_AST_INVALID_SELECTION');
        command={...command};
        delete command.objectHandle;
    }
    if (command.pageId!==undefined) {
        const original=base.pages.find(page=>page.meta.nodeId===command.pageId);
        const present=staged.pages.find(page=>page.meta.nodeId===command.pageId);
        if (!original || !present || (command.pageNumber!==undefined && command.pageNumber!==original.pageNumber)) {
            throw conflict('PDF page identity no longer matches its original position', 'PDF_AST_INVALID_SELECTION');
        }
        const pageNumber = isCommandObject(command.target) && command.target.nodeId ? original.pageNumber : present.pageNumber;
        command = {...command, pageNumber};
        delete command.pageId;
    }
    if (command.kind==='pdf.setPageGeometry' && command.rotationDelta!==undefined) {
        if (command.rotation!==undefined || typeof command.rotationDelta!=='number' || ![-270,-180,-90,90,180,270].includes(command.rotationDelta)) {
            throw new RangeError('旋转请选择绝对角度或一个直角倍数的相对转角。');
        }
        const page=typeof command.pageNumber === 'number' ? staged.pages[command.pageNumber-1] : undefined;
        if (!page) throw new RangeError('PDF 页码无效');
        command={...command, rotation:(page.rotation+command.rotationDelta+360)%360};
        delete command.rotationDelta;
    }
    if (!isCommandObject(command.target)) return command;
    let target = command.target;
    checkRevision(base, target);
    if (command.kind==='pdf.transformFormInstance' && target.formPath!==undefined) {
        const {formPath,...leaf}=target;
        const calls=isCommandObject(formPath) ? formPath.calls : undefined;
        if(!selectionPath(calls)||
           [...calls,leaf].some(part=>!part?.nodeId || part.documentId!==base.documentId ||
              part.revision!==base.revision || part.formPath!==undefined)) {
            throw conflict('PDF 表单对象需要当前修订的完整调用路径','PDF_AST_INVALID_SELECTION');
        }
        // Resolve the root against the selected page. The branch editor
        // validates each nested Do in its own stream before isolating it.
        target={...calls[0],formPath:{calls,leaf}};
    }
    if (target.formText!==undefined) {
        const {calls,leaf}=isCommandObject(target.formText) ? target.formText : {};
        if(command.kind!=='pdf.replaceText'||!target.nodeId||!selectionPath(calls)||!isCommandObject(leaf)||
            calls[0]?.nodeId!==target.nodeId||[...calls,leaf].some(item=>!item?.nodeId ||
              item.documentId!==base.documentId || item.revision!==base.revision))
            throw conflict('PDF 文字调用缺少当前修订的完整路径','PDF_AST_INVALID_SELECTION');
    }
    if(target.clip && command.kind==='pdf.setVectorVertices' && (!target.nodeId || !target.startNodeId))
        throw conflict('剪裁编辑需要完整的 AST 目标','PDF_AST_INVALID_SELECTION');
    if (target.nodeId === undefined) {
        if (target.documentId === undefined && target.revision === undefined) return command;
        const { documentId, revision, ...position } = target;
        return { ...command, target: position };
    }
    if (typeof target.nodeId !== 'string' || target.documentId === undefined || target.revision === undefined) {
        throw conflict('PDF AST target requires a document ID, revision, and node ID', 'PDF_AST_INVALID_SELECTION');
    }
    const original = readPdfAstOperation(base, target.nodeId);
    if (!original) throw conflict('PDF AST target no longer identifies a live content node', 'PDF_AST_INVALID_SELECTION');
    const selected = readPdfAstOperation(staged, target.nodeId);
    if (selected?.operation?.fragments) throw conflict('跨内容流的指令不能独立替换','PDF_AST_INVALID_SELECTION');
    if (!selected?.ref) throw conflict('PDF AST target no longer identifies a live content node', 'PDF_AST_INVALID_SELECTION');
    const { ref, operatorIndex, operation } = selected;
    const { documentId, revision, nodeId, ...position } = target;
    let pageNumber = command.pageNumber;
    if (typeof pageNumber === "number" && Number.isSafeInteger(pageNumber)) {
        const original = base.model.getPages()[pageNumber - 1];
        const pages = staged.model.getPages();
        const pageIndex = original && pages.findIndex((page: PdfPageModel) => sameReference(page.pageRef, original.pageRef));
        const matched = pageIndex === undefined ? undefined : pages[pageIndex];
        if (!original || !matched || pageIndex === undefined || pageIndex < 0) {
            throw conflict('PDF AST target page no longer exists', 'PDF_AST_INVALID_SELECTION');
        }
        pageNumber = pageIndex + 1;
        const current = pageContents(staged.model, matched);
        const hits = current.flatMap((value, index) => sameReference(value, ref) ? [index] : []);
        if (hits.length === 0) {
            throw conflict('PDF AST target is outside the selected page', 'PDF_AST_INVALID_SELECTION');
        }
        if (hits.length > 1 && command.kind === 'pdf.replaceText') {
            throw conflict('Cannot replace text in a repeated content stream without isolating its occurrence', 'PDF_AST_INVALID_SELECTION');
        }
        if (position.streamIndex !== undefined) {
            const prior = pageContents(base.model, original);
            if (!sameReference(prior[selectionIndex(position.streamIndex)], ref)) {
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
        const transform = original.contentAst.nodes[selectionIndex(position.transformOperatorIndex)];
        position.transformOperatorIndex = selected.contentAst.nodes.findIndex(node => node.meta.nodeId === transform?.meta.nodeId);
    }
    if (position.startOperatorIndex !== undefined) {
        const start = original.contentAst.nodes[selectionIndex(position.startOperatorIndex)];
        if(position.clip && position.startNodeId!==start?.meta.nodeId)
            throw conflict('剪裁路径起点已变化','PDF_AST_INVALID_SELECTION');
        position.startOperatorIndex = selected.contentAst.nodes.findIndex(node => node.meta.nodeId === start?.meta.nodeId);
    }
    if (position.start !== undefined) position.start = position.startOperatorIndex === undefined
        ? operation.sourceSpan.start : selected.contentAst.nodes[selectionIndex(position.startOperatorIndex)]?.sourceSpan.start;
    if (position.end !== undefined) position.end = operation.sourceSpan.end;
    return { ...command, pageNumber, target: { ...position, ...(position.clip?{nodeId}:{}), operatorIndex,
        streamObjectNumber: ref.objectNumber, streamGenerationNumber: ref.generationNumber } };
}

function operationState(node: ContentAst['nodes'][number] | undefined) {
    if (!node) return undefined;
    const { operator, operands, inlineImage } = node;
    return { operator, operands, inlineImage };
}

function contentChanges(before: ContentAst | undefined, after: ContentAst | undefined) {
    const previous = new Map((before?.nodes ?? []).map(node => [node.meta.nodeId, node]));
    const current = new Map((after?.nodes ?? []).map(node => [node.meta.nodeId, node]));
    const changes: { kind: string; nodeId: string; }[] = [];
    for (const id of new Set([...previous.keys(), ...current.keys()])) {
        const oldNode = previous.get(id);
        const newNode = current.get(id);
        if (isDeepStrictEqual(operationState(oldNode), operationState(newNode))) continue;
        changes.push({ kind: oldNode ? newNode ? 'replace-operation' : 'remove-operation' : 'insert-operation', nodeId: id });
    }
    const surviving = (nodes: ContentAst['nodes']) => nodes.map(node => node.meta.nodeId).filter(id => previous.has(id) && current.has(id));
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
export function pdfEditorIntent(command: PdfReplayCommand): DocumentFields {
    if (command.kind === 'document.batch') {
        return { operation: 'batch', edits: command.commands.map(pdfEditorIntent) };
    }
    const { kind, ...details } = command;
    if (typeof kind !== 'string' || !kind.startsWith('pdf.')) throw new TypeError('Expected a PDF editor operation');
    return { ...details, operation: kind.slice(4) };
}

export function resolvePdfEditorSelection(ast: PdfDocumentAst, edit: DocumentFields) {
    const {operation, ...details} = checkedEditorInput(edit);
    if (operation === 'batch') throw new TypeError('Select an individual PDF editor operation');
    const selection = normalizeAstTarget(ast, ast, {...details, kind:'pdf.' + operation});
    return decodeCommand(selection);
}

function checkedEditorInput<T extends Record<string, unknown>>(edit: T) {
    if (!edit || typeof edit !== 'object' || isList(edit) || typeof edit.operation !== 'string'
        || !editorOperationName.test(edit.operation) || Object.hasOwn(edit, 'kind')) {
        throw new TypeError('Expected a PDF editor operation');
    }
    const { operation, ...details } = edit;
    if (operation === 'setTextBlockGeometry') {
        const target = details.target;
        if (!target || typeof target !== 'object'
            || !('documentId' in target) || typeof target.documentId !== 'string'
            || !('nodeId' in target) || typeof target.nodeId !== 'string'
            || !('revision' in target) || !Number.isSafeInteger(target.revision)) {
            throw new TypeError('Select a text block from the current PDF AST');
        }
    }
    return { ...details, operation };
}

function editorReplayInput(edit: DocumentFields, nested = false): Selection {
    const {operation, ...details} = checkedEditorInput(edit);
    if (operation !== 'batch') return { ...details, kind: 'pdf.' + operation };
    const { edits, ...scope } = details;
    if (nested || !isList(edits) || edits.length === 0 || edits.length > 1_000) {
        throw new RangeError('A PDF edit batch requires 1 to 1,000 individual operations');
    }
    return { ...scope, kind: 'document.batch', commands: edits.map((item: unknown) => {
        if (!isCommandObject(item)) throw new TypeError('Expected a PDF editor operation');
        return editorReplayInput({...item}, true);
    }) };
}

function decodeCommand(input: Selection): Pdf2DocumentEditCommand {
    if (!isPdfCommand(input)) {
        if (input.kind === 'pdf.setMetadata' && input.syncXmp !== undefined && typeof input.syncXmp !== 'boolean')
            throw new TypeError('PDF Info synchronization requires a boolean');
        if (input.kind === 'pdf.setPageGeometry' && input.rotation !== undefined &&
            input.rotation !== 0 && input.rotation !== 90 && input.rotation !== 180 && input.rotation !== 270)
            throw new RangeError('PDF page rotation must be 0, 90, 180, or 270 degrees');
        if (input.kind === 'pdf.removePageDecoration' || input.kind === 'pdf.removePageWatermark')
            throw new TypeError('请指定有效的页面装饰类型、页码、组和节点。');
        if (input.kind === 'pdf.setFormAction') throw new RangeError('计算规则无效。');
        if (input.kind === 'pdf.addVectorShape' && (input.fillColor !== undefined || input.strokeColor !== undefined))
            throw new TypeError('PDF vector colors must contain three RGB components between zero and one');
        throw new TypeError('Invalid PDF edit command fields for ' + input.kind);
    }
    return input;
}

function batchCommands(value: unknown): Selection[] {
    if (!isList(value) || value.length === 0) throw new RangeError('PDF document batch commands must not be empty');
    if (value.length > 1_000) throw new RangeError('PDF document batch cannot contain more than 1,000 commands');
    return value.map((item: unknown) => {
        if (!isCommandObject(item) || typeof item.kind !== 'string' || item.kind === 'document.batch') {
            throw new TypeError('PDF document batch must contain non-batch edit commands');
        }
        return readSelection(item);
    });
}

export type PdfMutationBuilder = (
    model: PdfDocumentModel, commands: readonly Pdf2DocumentEditCommand[], environmentBonds?: PdfEnvironment,
) => import('../document/pdfDocumentAst.js').AstMutation & {
    pageOrigins?: import('../document/pdfChangeImpact.js').PageOrigin[];
};
type EditOptions = {
    clock?: { now(): Date };
    replay?: boolean;
    environmentBonds?: PdfEnvironment;
    validateCommand(model: PdfDocumentModel, command: Pdf2DocumentEditCommand): void;
    buildMutation: PdfMutationBuilder;
    preflight?(commands: readonly Selection[]): void;
    validateResult?(candidate: PdfDocumentAst): void;
};

export function editPdfDocumentAst(before: PdfDocumentAst, edit: PdfEditInput, { clock, replay = false, environmentBonds, validateCommand, buildMutation, preflight, validateResult }: EditOptions) {
    if (before.source.ending?.incompleteAt!==undefined) throw new Error('未完成的 PDF 修订只允许读取。');
    const command = isCommandObject(edit) && Object.hasOwn(edit, 'operation') ? editorReplayInput(edit) : readSelection(edit);
    checkRevision(before, command);
    const transforming=command.kind==='pdf.transformPageObjects';
    const batch = transforming || command.kind === 'document.batch';
    const commands = transforming ? planPdfObjectTransforms(before,readObjectTransform(command),environmentBonds).map(readSelection)
        : batch ? batchCommands(command.commands) : [command];
    if (transforming && !commands.length) return {ast:before,structuralChanges:[]};
    if (commands.length > 1_000) throw new RangeError('PDF document batch cannot contain more than 1,000 commands');
    preflight?.(commands);
    let after = before;
    const references = new Map<string, PdfRefValue>();
    const content = new Set<string>();
    const lineage=commands.some(c=>['pdf.duplicatePage','pdf.movePage','pdf.deletePage','pdf.keepPages','pdf.insertBlankPage','pdf.importPages','pdf.stitchPages'].includes(c.kind))
      ? pageLineage(before) : undefined;
    const normalized: Pdf2DocumentEditCommand[] = [];
    for (const [index, operation] of commands.entries()) {
      try {
        if (batch && operation.kind==='pdf.replaceTableCellText') throw new Error('推断表格修改需逐格确认。');
        const cellPlan=operation.kind==='pdf.replaceTableCellText' ? planPdfTableEdit(before,operation,environmentBonds) : undefined;
        const selection=normalizeAstTarget(before, after, cellPlan?.command ?? operation);
        const {revision, documentId, ...recorded}=selection;
        let resolved=decodeCommand(recorded);
        if (resolved.kind==='pdf.writeOcrTextLayer' || resolved.kind==='pdf.writeOcrEditableBlocks') {
            if (resolved.kind==='pdf.writeOcrEditableBlocks' && before!==after)
                throw new Error('先前编辑改变了 PDF 识别背景，请在新版本中复核后再写入可编辑文字');
            const channel=selection.ocrChannel;
            if (channel!==undefined && channel!=='agent' && channel!=='editor') throw new TypeError('Invalid OCR channel');
            resolved={...resolved,pages:resolveOcrCandidates(before,after,resolved.pages,channel)};
        }
        if(!replay&&resolved.kind==='pdf.appendText'){
            if(resolved.watermarkGlyphs!==undefined)throw new Error('水印字形只能由编辑器生成。');
            if(resolved.decoration?.role==='watermark'){
                validatePdfDecoration(resolved);
                if(resolved.decoration.face||/[^\x20-\xff]/u.test(resolved.text))
                    resolved={...resolved,watermarkGlyphs:pdfSystemGlyphs([resolved.text],environmentBonds,resolved.decoration.face)};
            }
        }
        const prepared = replay ? resolved : preparePdfDocumentOperation(resolved, clock);
        validateCommand(after.model, prepared);
        const mutation = buildMutation(after.model, [prepared]);
        const parent=after;
        after = applyPdfDocumentAstMutation(after, mutation);
        if (parent.revision===0 && after!==parent) {
            for (const [id,entry] of after.pendingObjects) {
                if (entry.maintenance) references.set(id,entry.ref);
            }
        }
        if (prepared.kind==='pdf.setTextBlockGeometry' || prepared.kind==='pdf.reflowTextBlock'
            || prepared.kind==='pdf.replaceText' || prepared.kind==='pdf.replaceTextWithFont')
            verifyPdfTextClearance(parent,after,prepared,environmentBonds);
        lineage?.step(parent,after,prepared,mutation.pageOrigins);
        cellPlan?.verify(after);
        for (const { ref } of mutation.objects ?? []) references.set(objectKey(ref.objectNumber, ref.generationNumber), ref);
        for (const { ref } of mutation.contentStreams ?? []) {
            const id = objectKey(ref.objectNumber, ref.generationNumber);
            references.set(id, ref);
            content.add(id);
        }
        // Saved history replays against the exact prefix that the resolved position was validated against.
        normalized.push(prepared);
      } catch (error) {
        if (!batch || !(error instanceof Error)) throw error;
        throw Object.assign(new Error('PDF 批量编辑第 ' + (index + 1) + ' 项失败，' + error.message, {cause:error}),
          { code:'code' in error ? error.code : undefined, operationIndex:index });
      }
    }
    const structuralChanges: { kind:string; nodeId:string; objectNumber?:number; generationNumber?:number }[] = [];
    for (const [id, ref] of references) {
        const oldObject = before.objectNodes.get(id);
        const newObject = after.objectNodes.get(id);
        const operations = content.has(id) ? contentChanges(
            readPdfAstContentStream(before, ref), readPdfAstContentStream(after, ref)) : [];
        if (operations.length === 0 && isDeepStrictEqual(oldObject?.value, newObject?.value)) continue;
        const { objectNumber, generationNumber } = ref;
        // Detaching a reference does not remove its object from an incremental revision.
        // Classify the object itself by membership in each AST snapshot.
        const kind = oldObject ? newObject ? 'replace-object' : 'remove-object' : 'insert-object';
        structuralChanges.push({ kind, nodeId: `pdf:object:${objectNumber}:${generationNumber}`,
            objectNumber, generationNumber });
        structuralChanges.push(...operations);
    }
    if (!isDeepStrictEqual(before.model.trailer.entries, after.model.trailer.entries)) {
        structuralChanges.push({ kind: 'replace-trailer', nodeId: 'pdf:document' });
    }
    if (structuralChanges.length === 0) return { ast: before, structuralChanges };
    validatePdfEditResult(before,after);
    validateResult?.(after);
    const first=normalized[0];
    if (!first) throw new RangeError('PDF document batch commands must not be empty');
    return { ast: after, structuralChanges, pageRelations:lineage?.finish(after),
        replayCommand: freezePdfDocumentCommand(batch ? { kind: 'document.batch', commands: normalized } : first) };
}

// An existing vendor extension may already refer to a missing object. An edit
// must never introduce a new unresolved edge or multiply page identities.
function validatePdfEditResult(before: PdfDocumentAst, after: PdfDocumentAst) {
    const signature=(edge: import('@mokrew/document/pdf/syntax/pdfValues').PdfObjectReference)=>JSON.stringify([edge.fromKey,edge.path,edge.toKey]);
    const missing=new Set(before.model.objectReferences.unresolved.map(signature));
    for(const edge of after.model.objectReferences.unresolved) {
        if (!missing.has(signature(edge))) throw conflict('PDF 候选修改出现未解析的引用 '+edge.toKey,'PDF_AST_DANGLING_REFERENCE');
    }
    const ids=new Set<string>();
    for (const page of after.pages) {
        if (ids.has(page.meta.nodeId) || !isPdfRef(page.pageRef) || !after.model.resolve(page.pageRef))
            throw conflict('PDF 候选页树包含无效页面','PDF_AST_INVALID_PAGE_TREE');
        ids.add(page.meta.nodeId);
    }
    if (!ids.size) throw conflict('PDF 候选页树没有可用页面','PDF_AST_INVALID_PAGE_TREE');
    for(const [key,program] of after.contentStreams) {
        if (before.contentStreams.get(key)===program) continue;
        if (program.opaque || !after.objectNodes.has(key)) throw conflict('PDF 候选内容流不可写','PDF_AST_INVALID_CONTENT');
    }
}
