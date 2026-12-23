import type { ContentAst } from '../document/pdfDocumentContentAst.js';
import type { PdfEnvironment, Pdf2DocumentEditCommand } from '../pdfTypes.js';
import type { PdfEditParameters, PdfOperation } from '../pdfTypes.js';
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
    return Array.isArray(resolved) ? resolved : [contents];
}

type EditableSelection = PdfOperation & {
    kind?: string;
    objectHandle?: import('../pdfTypes.js').PdfAstSelection;
    pageId?: string;
    rotationDelta?: number;
    fieldName?: string;
    annotationId?: string;
};
function normalizeAstTarget<T extends EditableSelection>(base: PdfDocumentAst, staged: PdfDocumentAst, command: T) {
    checkRevision(base, command);
    if (command.objectHandle!==undefined) {
        const handle=command.objectHandle;
        if (!handle || typeof handle.nodeId!=='string' || handle.revision===undefined || handle.documentId===undefined)
            throw conflict('PDF 对象编辑目标不完整','PDF_AST_INVALID_SELECTION');
        checkRevision(base,handle);
        let ref;
        if (command.kind==='pdf.setFormFieldValue') {
            const matches=extractPdfAcroFormFields(staged.model).filter(field=>field.terminal && field.name===command.fieldName);
            if (matches.length===1) ref=matches[0]!.ref;
        } else if (typeof command.annotationId==='string' && command.annotationId.startsWith('annot:')) {
            ref=command.annotationId.slice(6);
        }
        if (!ref || handle.nodeId!=='pdf:object:'+ref)
            throw conflict('PDF 编辑对象与查询目标不符','PDF_AST_INVALID_SELECTION');
        command={...command};
        delete command.objectHandle;
    }
    if ((command.kind==='pdf.writeOcrTextLayer'||command.kind==='pdf.writeOcrEditableBlocks') && Array.isArray(command.pages)) {
      if (command.kind==='pdf.writeOcrEditableBlocks' && base!==staged)
        throw new Error('先前编辑改变了 PDF 识别背景，请在新版本中复核后再写入可编辑文字');
      command={...command,pages:resolveOcrCandidates(base,staged,command.pages,command.ocrChannel)};
    }
    if (command.pageId!==undefined) {
        const original=base.pages.find(page=>page.meta.nodeId===command.pageId);
        const present=staged.pages.find(page=>page.meta.nodeId===command.pageId);
        if (!original || !present || (command.pageNumber!==undefined && command.pageNumber!==original.pageNumber)) {
            throw conflict('PDF page identity no longer matches its original position', 'PDF_AST_INVALID_SELECTION');
        }
        const pageNumber = command.target?.nodeId ? original.pageNumber : present.pageNumber;
        command = {...command, pageNumber};
        delete command.pageId;
    }
    if (command.kind==='pdf.setPageGeometry' && command.rotationDelta!==undefined) {
        if (command.rotation!==undefined || ![-270,-180,-90,90,180,270].includes(command.rotationDelta)) {
            throw new RangeError('旋转请选择绝对角度或一个直角倍数的相对转角。');
        }
        const page=command.pageNumber === undefined ? undefined : staged.pages[command.pageNumber-1];
        if (!page) throw new RangeError('PDF 页码无效');
        command={...command, rotation:(page.rotation+command.rotationDelta+360)%360};
        delete command.rotationDelta;
    }
    let target = command.target;
    if (!target || typeof target !== 'object' || Array.isArray(target)) return command;
    checkRevision(base, target);
    if (command.kind==='pdf.transformFormInstance' && target.formPath!==undefined) {
        const {formPath,...leaf}=target;
        const calls=formPath?.calls;
        if(!Array.isArray(calls)||!calls.length||calls.length>16||
           [...calls,leaf].some(part=>!part?.nodeId || part.documentId!==base.documentId ||
              part.revision!==base.revision || part.formPath!==undefined)) {
            throw conflict('PDF 表单对象需要当前修订的完整调用路径','PDF_AST_INVALID_SELECTION');
        }
        // Resolve the root against the selected page. The branch editor
        // validates each nested Do in its own stream before isolating it.
        target={...calls[0],formPath:{calls,leaf}};
    }
    if (target.formText!==undefined) {
        const {calls,leaf}=target.formText??{};
        if(command.kind!=='pdf.replaceText'||!target.nodeId||!Array.isArray(calls)||!calls.length||calls.length>16||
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
        if(position.clip && position.startNodeId!==start?.meta.nodeId)
            throw conflict('剪裁路径起点已变化','PDF_AST_INVALID_SELECTION');
        position.startOperatorIndex = selected.contentAst.nodes.findIndex(node => node.meta.nodeId === start?.meta.nodeId);
    }
    if (position.start !== undefined) position.start = position.startOperatorIndex === undefined
        ? operation.sourceSpan.start : selected.contentAst.nodes[position.startOperatorIndex]?.sourceSpan.start;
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
    const changes = [];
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
export function pdfEditorIntent(command: PdfOperation) {
    if (command.kind === 'document.batch') {
        return { operation: 'batch', edits: command.commands.map(pdfEditorIntent) };
    }
    const { kind, ...details } = command;
    if (typeof kind !== 'string' || !kind.startsWith('pdf.')) throw new TypeError('Expected a PDF editor operation');
    return { ...details, operation: kind.slice(4) };
}

export function resolvePdfEditorSelection<T extends EditableSelection>(ast: PdfDocumentAst, edit: T) {
    const {operation, ...details} = checkedEditorInput(edit);
    if (operation === 'batch') throw new TypeError('Select an individual PDF editor operation');
    return normalizeAstTarget(ast, ast, {...details, kind:'pdf.' + operation});
}

function checkedEditorInput<T extends Record<string, unknown>>(edit: T) {
    if (!edit || typeof edit !== 'object' || Array.isArray(edit) || typeof edit.operation !== 'string'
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

function editorReplayInput(edit: Record<string, unknown>, nested = false): EditableSelection & {
    kind: string;
    commands?: readonly EditableSelection[];
} {
    const {operation, ...details} = checkedEditorInput(edit);
    if (operation !== 'batch') return { ...details, kind: 'pdf.' + operation };
    const { edits, ...scope } = details;
    if (nested || !Array.isArray(edits) || edits.length === 0 || edits.length > 1_000) {
        throw new RangeError('A PDF edit batch requires 1 to 1,000 individual operations');
    }
    return { ...scope, kind: 'document.batch', commands: edits.map((item: unknown) => {
        if (!item || typeof item !== 'object' || Array.isArray(item)) throw new TypeError('Expected a PDF editor operation');
        return editorReplayInput({...item}, true);
    }) };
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
    preflight?(commands: readonly Pdf2DocumentEditCommand[]): void;
    validateResult?(candidate: PdfDocumentAst): void;
};

export function editPdfDocumentAst(before: PdfDocumentAst, edit: PdfEditParameters, { clock, replay = false, environmentBonds, validateCommand, buildMutation, preflight, validateResult }: EditOptions) {
    if (before.source.ending?.incompleteAt!==undefined) throw new Error('未完成的 PDF 修订只允许读取。');
    const command = edit && Object.hasOwn(edit, 'operation') ? editorReplayInput(edit) : edit;
    if (!command || typeof command.kind !== 'string') throw new TypeError('PDF edit command requires a kind');
    checkRevision(before, command);
    const transforming=command.kind==='pdf.transformPageObjects';
    const batch = transforming || command.kind === 'document.batch';
    const commands = transforming ? planPdfObjectTransforms(before,readObjectTransform(command),environmentBonds) : batch ? command.commands : [command];
    if (transforming && !commands.length) return {ast:before,structuralChanges:[]};
    if (!Array.isArray(commands) || commands.length === 0) throw new RangeError('PDF document batch commands must not be empty');
    if (commands.length > 1_000) throw new RangeError('PDF document batch cannot contain more than 1,000 commands');
    if (commands.some(operation => !operation || typeof operation.kind !== 'string' || operation.kind === 'document.batch')) {
        throw new TypeError('PDF document batch must contain non-batch edit commands');
    }
    preflight?.(commands);
    let after = before;
    const references = new Map<string, PdfRefValue>();
    const content = new Set<string>();
    const lineage=commands.some(c=>['pdf.duplicatePage','pdf.movePage','pdf.deletePage','pdf.keepPages','pdf.insertBlankPage','pdf.importPages','pdf.stitchPages'].includes(c.kind))
      ? pageLineage(before) : undefined;
    const normalized = [];
    for (const [index, operation] of commands.entries()) {
      try {
        if (batch && operation.kind==='pdf.replaceTableCellText') throw new Error('推断表格修改需逐格确认。');
        const cellPlan=operation.kind==='pdf.replaceTableCellText' ? planPdfTableEdit(before,operation,environmentBonds) : undefined;
        let resolved = normalizeAstTarget(before, after, cellPlan?.command ?? operation);
        if(!replay&&resolved.kind==='pdf.appendText'){
            if(resolved.watermarkGlyphs!==undefined)throw new Error('水印字形只能由编辑器生成。');
            if(resolved.decoration?.role==='watermark'){
                validatePdfDecoration(resolved);
                if(resolved.decoration.face||/[^\x20-\xff]/u.test(resolved.text))
                    resolved={...resolved,watermarkGlyphs:pdfSystemGlyphs([resolved.text],environmentBonds!,resolved.decoration.face)};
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
        verifyPdfTextClearance(parent,after,prepared as Parameters<typeof verifyPdfTextClearance>[2],environmentBonds);
        lineage?.step(parent,after,prepared as Parameters<NonNullable<typeof lineage>["step"]>[2],mutation.pageOrigins);
        cellPlan?.verify(after);
        for (const { ref } of mutation.objects ?? []) references.set(objectKey(ref.objectNumber, ref.generationNumber), ref);
        for (const { ref } of mutation.contentStreams ?? []) {
            const id = objectKey(ref.objectNumber, ref.generationNumber);
            references.set(id, ref);
            content.add(id);
        }
        // Saved history replays against the exact prefix that the resolved position was validated against.
        const { revision, documentId, ...recorded } = prepared;
        normalized.push(recorded);
      } catch (error) {
        if (!batch || !(error instanceof Error)) throw error;
        throw Object.assign(new Error('PDF 批量编辑第 ' + (index + 1) + ' 项失败，' + error.message, {cause:error}),
          { code:'code' in error ? error.code : undefined, operationIndex:index });
      }
    }
    const structuralChanges = [];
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
    return { ast: after, structuralChanges, pageRelations:lineage?.finish(after),
        replayCommand: freezePdfDocumentCommand((batch ? { kind: 'document.batch', commands: normalized } : normalized[0])!) };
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
