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
import { optionalField, itemAt, isList } from '@mokrew/contracts/field-values';
import type { PdfEnvironment } from '../pdfTypes.js';
import type { PdfFormLocation, PdfFormEdge, PdfMatrix, PdfNestedImagePath, PdfImageEdit, PdfTextEditTarget } from '../pdfTypes.js';
import type { PdfRefValue, PdfStreamValue, PdfValue } from '@mokrew/document/pdf/syntax/pdfValues';
import type { PdfDocumentModel } from '../document/pdfDocumentModel.js';
import { privateValue } from '../privateEntries.js';
import { createPdfAuthoredContentStreamAst, readEditedPdfContentStreams,
    readPdfDocumentContentStreamAst, replacePdfContentStreamAstNodes } from '../document/pdfDocumentContentAst.js';
import { pdfNameValue } from '@mokrew/document/pdf/syntax/pdfValueAccessors';
import { isPdfDict, isPdfRef, isPdfStream, objectKey } from '@mokrew/document/pdf/syntax/pdfValues';
import { samePdfRef } from './pdfSessionMutationValues.js';
import { maxPdfObjectNumber, pdfDict, pdfName, pdfRef, pdfStream } from '@mokrew/document/pdf/syntax/pdfObjectValues';
import { isolateVectorPaint, validatePdfVectorShape, vectorProgram } from './pdfPageVectorEditing.js';
import { pdfImageEditContext } from '../content/pdfImageCommands.js';
import { pdfImportedImage, addPdfImageObjects } from './pdfImageReplacement.js';
import { fitReplacement } from './pdfImagePlacementEditing.js';
import { localFormMatrix,localObjectMatrix,objectMatrix } from '../geometry/pdfObjectMatrix.js';
import { multiplyPdfMatrix } from '../geometry/pdfGeometry.js';
import { validateRgb } from './pdfEditingValidation.js';
import { isolatedFormTextNodes, type TextReplacement } from './pdfPageTextEditing.js';

const shapeMarker = 'MokrewReusableShape';
type FormTarget=Pick<PdfFormEdge,'operatorIndex'|'streamIndex'|'streamObjectNumber'|'streamGenerationNumber'
    |'start'|'end'|'formObjectNumber'|'formGenerationNumber'|'formName'> & {nodeId?:string};
type Selection={pageNumber:number;target:FormTarget};
type Transform={pageNumber:number;target:FormTarget & {formPath?:{calls:PdfFormEdge[]; leaf:FormTarget}};pageTransform:PdfMatrix};
export type ImageReplacement={
    pageNumber:number; imageName:string; dataBase64:string; mimeType:string; fit?:'preserve'|'contain'|'cover';
    target:(PdfImageEdit['target'] & {nested?:undefined}) | (PdfFormLocation & {nested:PdfNestedImagePath});
};
type Program=ReturnType<typeof readPdfDocumentContentStreamAst>;
type Commands=Parameters<typeof createPdfAuthoredContentStreamAst>[2];
type PageContext=ReturnType<typeof editingPage>;
type FormContext=ReturnType<typeof selectedForm>;
type FormWriter=ReturnType<typeof mutation>;
type Branch=
    | {kind:'text';path:NonNullable<PdfTextEditTarget['formText']>;command:TextReplacement;environmentBonds?:PdfEnvironment}
    | {kind:'image';path:PdfNestedImagePath;replacement:ReturnType<typeof pdfImportedImage>;fit?:ImageReplacement['fit']}
    | {kind:'transform';path:{calls:PdfFormEdge[];leaf:FormTarget};command:Transform};
const privateMarker = 'MokrewFormInstance';
const fillMarker = 'MokrewFormFill';
const operator = (operator: string, operands: PdfValue[] = []) => ({ operator, operands });

function editingPage(model: PdfDocumentModel, pageNumber: number) {
    const page = Number.isInteger(pageNumber) ? model.getPages()[pageNumber - 1] : undefined;
    if (!page || !isPdfRef(page.pageRef)) throw new RangeError('PDF Form edit requires an indirect page');
    const raw = page.dict.entries.Contents;
    const resolved = model.resolve(raw);
    const contents = isList(resolved) ? [...resolved] : raw == null ? [] : [raw];
    const resourceEntries = { ...page.resources.entries };
    const xobjects=model.resolve(resourceEntries.XObject);
    const xObjectEntries = isPdfDict(xobjects) ? {...xobjects.entries} : {};
    return { page, contents, resourceEntries, xObjectEntries };
}

function mutation(model: PdfDocumentModel, context: PageContext) {
    const { page, contents, resourceEntries, xObjectEntries } = context;
    let objectNumber = maxPdfObjectNumber(model);
    const objects: {ref:PdfRefValue; value:PdfValue}[] = [];
    const contentStreams: {ref:PdfRefValue; ast:Program}[] = [];
    const pending = new Map<string,PdfValue>();
    const next = () => pdfRef(++objectNumber);
    const put = (reference: PdfRefValue, value: PdfValue) => {
        pending.set(objectKey(reference.objectNumber, reference.generationNumber), value);
        objects.push({ ref: reference, value });
        return reference;
    };
    const resolve = (value: unknown) => (isPdfRef(value) ? pending.get(objectKey(value.objectNumber, value.generationNumber)) : undefined) ?? model.resolve(value);
    const setContent = (ref: PdfRefValue, ast: Program) => contentStreams.push({ ref, ast });
    const author = (ref: PdfRefValue, operations: Commands, source?: Program) => setContent(ref, createPdfAuthoredContentStreamAst(model, ref, operations, source));
    const stream = (program: Commands, metadata: Record<string, PdfValue> = {}) => {
        const reference = put(next(), pdfStream(Buffer.alloc(0), metadata));
        author(reference, program);
        return reference;
    };
    const attach = (reference: PdfRefValue) => {
        let suffix = 1;
        while (Object.hasOwn(xObjectEntries, 'MokrewForm' + suffix)) suffix += 1;
        const name = 'MokrewForm' + suffix;
        xObjectEntries[name] = reference;
        return name;
    };
    const persistPage = () => {
        resourceEntries.XObject = pdfDict(xObjectEntries);
        put(page.pageRef, pdfDict({ ...page.dict.entries, Resources:pdfDict(resourceEntries),
            Contents:contents.length === 1 ? itemAt(contents, 0) : contents }));
    };
    const place = (name: string, x: number, y: number) => {
        if (![x,y].every(value => Number.isFinite(value) && Math.abs(value) < 1e10)) {
            throw new RangeError('PDF Form placement needs finite coordinates');
        }
        isolateVectorPaint(contents, resolve, stream);
        contents.push(stream([operator('q'), operator('cm', [1, 0, 0, 1, Number(x.toFixed(6)), Number(y.toFixed(6))]),
            operator('Do', [pdfName(name)]), operator('Q')],
            { MokrewFormPlacement:true }));
    };
    return { changes: { objects, contentStreams }, next, put, setContent, author, stream, attach, place, persistPage };
}

export function planPdfAddReusableForm(model: PdfDocumentModel, command: Parameters<typeof validatePdfVectorShape>[0] & {pageNumber:number}) {
    validatePdfVectorShape(command);
    const context = editingPage(model, command.pageNumber);
    const native = mutation(model, context);
    // The stream's axis-aligned BBox is also a clip. Reserve room for the authored
    // stroke, including the initial miter limit, before referencing the same stream.
    const padding = command.strokeColor ? (command.strokeWidth ?? 0) * 5 : 0;
    const root = native.stream(vectorProgram({ ...command, x:0, y:0 }), {
        Type:pdfName('XObject'), Subtype:pdfName('Form'), FormType:1,
        BBox:[-padding, -padding, command.width + padding, command.height + padding],
        Resources:pdfDict({}), [shapeMarker]:pdfName(command.shape),
    });
    const name = native.attach(root);
    native.place(name, command.x, command.y);
    native.persistPage();
    return native.changes;
}

function selectedForm(model: PdfDocumentModel, command: Selection) {
    const context = editingPage(model, command.pageNumber);
    const target = command.target;
    if (!target || !Number.isSafeInteger(target.operatorIndex) || target.operatorIndex < 0) {
        throw new TypeError('PDF Form editing requires an occurrence target');
    }
    const expected = { kind:'ref' as const, objectNumber:target.streamObjectNumber, generationNumber:target.streamGenerationNumber };
    const position = target.streamIndex;
    if (!Number.isSafeInteger(position) || position < 0 || !samePdfRef(context.contents[position], expected)) {
        throw new Error('PDF Form edit needs a uniquely identifiable page occurrence');
    }
    const source = context.contents[position];
    const pageStream = model.resolve(source);
    if (!isPdfRef(source) || !isPdfStream(pageStream) || pageStream.dict.entries.F !== undefined) throw new Error('PDF Form edit needs a local page content stream');
    const ast = readPdfDocumentContentStreamAst(model, pageStream, {ref:source});
    const operation = ast.nodes[target.operatorIndex];
    const name = pdfNameValue(operation?.operands[0]);
    const reference = name && context.xObjectEntries[name];
    const form = model.resolve(reference);
    if (operation?.operator !== 'Do' || operation.operandError || !name || name !== target.formName
        || operation.sourceSpan.start !== target.start || operation.sourceSpan.end !== target.end
        || !isPdfRef(reference) || reference.objectNumber !== target.formObjectNumber || reference.generationNumber !== target.formGenerationNumber
        || !isPdfStream(form) || pdfNameValue(form.dict.entries.Subtype) !== 'Form' || form.dict.entries.F !== undefined) {
        throw new Error('PDF Form occurrence is stale or is not a local Form XObject');
    }
    return { ...context, source, pageStream, ast, operatorIndex: target.operatorIndex, operation, name, reference, form, position };
}

export function validatePdfFormInstanceTarget(model: PdfDocumentModel, {pageNumber,target}: {pageNumber:number;target:Partial<FormTarget>}) {
    const {streamIndex,operatorIndex,streamObjectNumber,streamGenerationNumber,formObjectNumber,formGenerationNumber,formName,start,end}=target;
    if (typeof streamIndex!=='number' || typeof operatorIndex!=='number' || typeof streamObjectNumber!=='number' ||
        typeof streamGenerationNumber!=='number' || typeof formObjectNumber!=='number' || typeof formGenerationNumber!=='number' ||
        typeof formName!=='string' || typeof start!=='number' || typeof end!=='number') {
        throw new TypeError('PDF Form editing requires an occurrence target');
    }
    selectedForm(model,{pageNumber,target:{streamIndex,operatorIndex,streamObjectNumber,streamGenerationNumber,
        formObjectNumber,formGenerationNumber,formName,start,end}});
}

export function planPdfPlaceReusableForm(model: PdfDocumentModel, command: Selection & {x:number; y:number}) {
    const context = selectedForm(model, command);
    if (!pdfNameValue(privateValue(context.form.dict.entries, shapeMarker))) throw new Error('The selected Form is not an authored reusable shape');
    const native = mutation(model, context);
    native.place(context.name, command.x, command.y);
    native.persistPage();
    return native.changes;
}

function resourceCopy(model: PdfDocumentModel, value: PdfValue, native: FormWriter, copies: Map<string, PdfRefValue>, depth = 0): PdfValue {
    if (depth > 96 || copies.size > 20_000) throw new RangeError('PDF Form resource graph exceeds editing limits');
    if (isPdfRef(value)) {
        const key = objectKey(value.objectNumber, value.generationNumber);
        const original = model.resolve(value);
        if (original === undefined) throw new Error('PDF Form resource refers to a missing object');
        const name=isPdfDict(original) ? pdfNameValue(original.entries.Type) : undefined;
        if (name==='OCG' || name==='OCMD') return value;
        const existing=copies.get(key);
        if (existing) return existing;
        const copy = native.next();
        copies.set(key, copy);
        native.put(copy, resourceCopy(model, original, native, copies, depth + 1));
        const edited = readEditedPdfContentStreams(model).get(key);
        if (edited) native.author(copy, edited.nodes, edited);
        return copy;
    }
    if (isList(value)) return value.map(item => resourceCopy(model, item, native, copies, depth + 1));
    if (isPdfStream(value) || isPdfDict(value)) {
        const data = isPdfStream(value) ? value.data : undefined;
        const dictionary = isPdfStream(value) ? value.dict : value;
        const { Length, ...entries } = dictionary.entries;
        const type = pdfNameValue(entries.Type);
        if (['Catalog', 'Page', 'Pages', 'StructTreeRoot', 'DPart', 'DPartRoot', 'Annot'].includes(type ?? '')
            || entries.StructParent !== undefined || entries.StructParents !== undefined || data && entries.F !== undefined) {
            throw new Error('PDF Form resource includes a document-level or external association');
        }
        const cloned = Object.fromEntries(Object.entries(data ? entries : dictionary.entries)
            .map(([key, field]) => [key, key === 'OC' ? field : resourceCopy(model, field, native, copies, depth + 1)]));
        return data ? pdfStream(data, cloned) : pdfDict(cloned);
    }
    return value;
}

export function planPdfDetachFormInstance(model: PdfDocumentModel, command: Selection) {
    const context = selectedForm(model, command);
    const { form, page } = context;
    const native = mutation(model, context);
    const formAst = readPdfDocumentContentStreamAst(model, form, { ref: context.reference });
    let localResources = model.resolve(form.dict.entries.Resources);
    if (!localResources) {
        const namedOperators = new Set(['Do', 'Tf', 'gs', 'sh', 'cs', 'CS', 'scn', 'SCN', 'BDC', 'DP']);
        if (formAst.nodes.some(node => namedOperators.has(node.operator)) || Object.hasOwn(page.resources.entries,'ColorSpace')) {
            throw new Error('This older Form requires inherited resources');
        }
        localResources = pdfDict({});
    }
    if (!isPdfDict(localResources)) throw new Error('PDF Form requires a valid resource dictionary');
    const root = native.next();
    const copies = new Map([[objectKey(context.reference.objectNumber, context.reference.generationNumber), root]]);
    const directColors = formAst.nodes.filter(node => node.operator === 'rg' && !node.operandError);
    const cloned = resourceCopy(model, pdfStream(form.data, { ...form.dict.entries, Resources:localResources,
        [privateMarker]:true, [fillMarker]:directColors.length === 1 }), native, copies);
    native.put(root, cloned);
    native.author(root, formAst.nodes, formAst);
    const name = native.attach(root);
    replaceFormInvocation(model, context, native, name);
    return native.changes;
}

function replaceFormInvocation(model: PdfDocumentModel, context: FormContext, native: FormWriter, replacementName?: string) {
    const { ast, operation, operatorIndex } = context;
    const operators = replacementName === undefined ? ast.nodes.toSpliced(operatorIndex, 1)
        : ast.nodes.toSpliced(operatorIndex, 1, { ...operation, operands: [pdfName(replacementName)] });
    commitFormProgram(model,context,native,operators);
}

function transformCall(ast: Program,i: number,matrix: PdfMatrix) {
    const nodes:Commands=ast.nodes,prior=nodes[i-1], selected=nodes[i];
    if(!selected) throw new Error('PDF 表单对象的调用路径已变化或无法安全分离');
    const isolated=nodes[i-2]?.operator==='q' && prior?.operator==='cm' && nodes[i+1]?.operator==='Q';
    return isolated ? nodes.toSpliced(i-1,1,{...prior,operands:objectMatrix(multiplyPdfMatrix(objectMatrix(prior.operands),matrix))}) :
        nodes.toSpliced(i,1,operator('q'),operator('cm',matrix),selected,operator('Q'));
}

export function planPdfTransformFormInstance(model: PdfDocumentModel,command: Transform) {
    const context=selectedForm(model,command);
    if(command.target.formPath)return isolateFormBranch(model,context,{kind:'transform',command,path:command.target.formPath});
    const native=mutation(model,context);
    const {ast,operatorIndex:i,page}=context;
    const matrix=localObjectMatrix(model,page,command.target,i,command.pageTransform);
    commitFormProgram(model,context,native,transformCall(ast,i,matrix));
    return native.changes;
}

function commitFormProgram(model: PdfDocumentModel,context: FormContext,native: FormWriter,operators: Commands) {
    const {ast,position,pageStream,contents,source,page}=context;
    const pageKey = objectKey(page.pageRef.objectNumber, page.pageRef.generationNumber);
    const incoming = model.objectReferences.incoming.get(objectKey(source.objectNumber, source.generationNumber)) ?? [];
    const exclusive = contents.filter((ref) => samePdfRef(ref, source)).length === 1 && incoming.every(owner => owner.fromKey === pageKey);
    if (!exclusive && page.dict.entries.StructParents !== undefined) throw new Error('PDF Form occurrence has shared tagged page content');
    if (exclusive) native.setContent(source, replacePdfContentStreamAstNodes(ast, operators));
    else {
        const { Length, ...entries } = pageStream.dict.entries;
        const reference = native.put(native.next(), pdfStream(pageStream.data, entries));
        native.author(reference, operators, ast);
        contents[position] = reference;
    }
    native.persistPage();
}

export function planPdfDeleteFormInstance(model: PdfDocumentModel, command: Selection) {
    const context = selectedForm(model, command);
    const native = mutation(model, context);
    replaceFormInvocation(model, context, native);
    return native.changes;
}

export function planPdfSetFormInstanceFill(model: PdfDocumentModel, command: Selection & {fillColor:number[]}) {
    validateRgb(command.fillColor);
    const context = selectedForm(model, command);
    const { form, reference } = context;
    if (privateValue(form.dict.entries, privateMarker) !== true || privateValue(form.dict.entries, fillMarker) !== true) {
        throw new Error('Copy the Form instance to its own resource before changing its fill');
    }
    if ((model.objectReferences.incoming.get(objectKey(reference.objectNumber, reference.generationNumber)) ?? []).length !== 1) {
        throw new Error('PDF Form fill requires independent resources');
    }
    const occurrences = context.contents.reduce<number>((count, source) => {
        const stream = model.resolve(source);
        if (!isPdfStream(stream) || stream.dict.entries.F !== undefined) throw new Error('PDF Form fill requires local content streams');
        return count + readPdfDocumentContentStreamAst(model, stream, isPdfRef(source) ? { ref: source } : {}).nodes.filter(node =>
            node.operator === 'Do' && pdfNameValue(node.operands[0]) === context.name).length;
    }, 0);
    if (occurrences !== 1) throw new Error('PDF Form resource is shared by multiple placements');
    const ast = readPdfDocumentContentStreamAst(model, form, { ref: reference });
    const colors = ast.nodes.filter(node => node.operator === 'rg' && !node.operandError);
    if (colors.length !== 1) throw new Error('The selected Form shape has no single editable RGB fill');
    const nodes = ast.nodes.map(node => node === colors[0]
        ? { ...node, operands: command.fillColor.map((value: number) => Number(value.toFixed(6))) } : node);
    return { objects: [], contentStreams: [{ ref: reference, ast: replacePdfContentStreamAstNodes(ast, nodes) }] };
}

export function pdfFormOccurrenceProperties(stream: PdfStreamValue) {
    return {
        reusableShape: pdfNameValue(privateValue(stream.dict.entries, shapeMarker)),
        privateResources: privateValue(stream.dict.entries, privateMarker) === true,
        editableFill: privateValue(stream.dict.entries, fillMarker) === true,
    };
}

// Isolate only the selected chain of Do operations. Untouched resource
// definitions (including very large image and mask streams) keep their refs.
export function planPdfNestedImageReplacement(model: PdfDocumentModel, command: ImageReplacement) {
    const path=command.target.nested;
    if (!path?.leaf || path.leaf.imageName!==command.imageName ||
        !['preserve','contain','cover'].includes(command.fit??'preserve')) throw new Error('PDF 嵌套图片路径已失效或无法安全分离');
    const context=selectedForm(model,{pageNumber:command.pageNumber,target:command.target});
    return isolateFormBranch(model,context,{kind:'image',path,replacement:pdfImportedImage(command),fit:command.fit});
}

export function planPdfFormTextReplacement(model: PdfDocumentModel,command: TextReplacement,environmentBonds: PdfEnvironment | undefined) {
    if (!command.target.formText) throw new Error('PDF 文字调用路径已失效或无法安全分离');
    const context=selectedForm(model,{pageNumber:command.pageNumber,target:command.target});
    return isolateFormBranch(model,context,{kind:'text',path:command.target.formText,command,...optionalField('environmentBonds', environmentBonds)});
}

function isolateFormBranch(model: PdfDocumentModel,context: FormContext,branch:Branch) {
    const {calls,leaf}=branch.path;
    const transform=branch.kind==='transform';
    const replacement=branch.kind==='image' ? branch.replacement : undefined;
    function reject():never {throw new Error(transform?'PDF 表单对象的调用路径已变化或无法安全分离':
        replacement?'PDF 嵌套图片路径已失效或无法安全分离':'PDF 文字调用路径已失效或无法安全分离');};
    if (!isList(calls) || !calls.length || calls.length>16 || !calls[0] || !leaf) reject();
    const outer = calls[0];
    if (outer.nodeId !== context.operation.meta?.nodeId || outer.operatorIndex !== context.operatorIndex ||
        outer.streamIndex !== context.position || outer.streamObjectNumber !== context.source.objectNumber ||
        outer.streamGenerationNumber !== context.source.generationNumber || outer.formName !== context.name) reject();
    const native = mutation(model,context);
    const visited = new Set<string>();
    function copy(ref: PdfRefValue, depth: number,delta: PdfMatrix | undefined): PdfRefValue | undefined {
        const call = calls[depth];
        const key = objectKey(ref.objectNumber,ref.generationNumber);
        if (!call || visited.has(key) || call.formObjectNumber !== ref.objectNumber ||
            call.formGenerationNumber !== ref.generationNumber) reject();
        visited.add(key);
        const form = model.resolve(ref);
        if (!isPdfStream(form) || pdfNameValue(form.dict.entries.Subtype) !== 'Form'
            || ['F','Ref','StructParent','StructParents','OPI'].some(k=>Object.hasOwn(form.dict.entries,k))) reject();
        const resources = model.resolve(form.dict.entries.Resources);
        if (!isPdfDict(resources)) reject();
        const xobjects=model.resolve(resources.entries.XObject);
        const ast = readPdfDocumentContentStreamAst(model,form,{ref});
        const last = depth+1 === calls.length;
        if (branch.kind==='text') {
            if (ast.opaque || ast.nodes.some(node=>node.operator==='W'||node.operator==='W*')) reject();
            if (last) {
                const nodes=isolatedFormTextNodes(model,context.page,ref,ast,branch.command,branch.environmentBonds);
                if (!nodes) return;
                const {Length,...metadata}=form.dict.entries;
                const clone=native.put(native.next(),pdfStream(form.data,metadata));
                native.author(clone,nodes,ast);
                return clone;
            }
        }
        if (!isPdfDict(xobjects)) reject();
        const next = last ? leaf : calls[depth+1];
        if (!next) reject();
        const index = next.operatorIndex;
        const node = ast.nodes[index];
        const name = 'imageName' in next ? next.imageName : 'formName' in next ? next.formName : undefined;
        if (!name) reject();
        if (ast.opaque || next.streamObjectNumber !== ref.objectNumber || next.streamGenerationNumber !== ref.generationNumber
            || !Number.isSafeInteger(index) || !node || node.operator !== 'Do' || node.operandError ||
            node.meta?.nodeId !== next.nodeId || node.operands.length!==1 || pdfNameValue(node.operands[0]) !== name) reject();
        const original = xobjects.entries[name];
        if (!isPdfRef(original)) reject();
        if (transform) {
            delta=localFormMatrix(ast,model.resolve(form.dict.entries.Matrix)??[1,0,0,1,0,0],index,delta);
            if(last) {
                const part=model.resolve(original);
                if(!isPdfStream(part) || pdfNameValue(part.dict.entries.Subtype)!=='Form' ||
                   !('formObjectNumber' in leaf) || original.objectNumber!==leaf.formObjectNumber || original.generationNumber!==leaf.formGenerationNumber ||
                   ['F','Ref','StructParent','StructParents','OPI'].some(k=>Object.hasOwn(part.dict.entries,k))) reject();
                const {Length,...metadata}=form.dict.entries;
                const clone=native.put(native.next(),pdfStream(form.data,metadata));
                native.author(clone,transformCall(ast,index,delta),ast);
                return clone;
            }
        }
        const entries = {...xobjects.entries};
        const nodes = [...ast.nodes];
        let child: PdfRefValue | undefined;
        if (last) {
            const image=model.resolve(original);
            const local=pdfImageEditContext(ref,index,nodes,name);
            if (!local || !replacement || !('imageObjectNumber' in leaf) || original.objectNumber!==leaf.imageObjectNumber || original.generationNumber!==leaf.imageGenerationNumber
                || !isPdfStream(image) || pdfNameValue(image.dict.entries.Subtype)!=='Image'
                || ['StructParent','Alternates','ImageMask','OPI','F'].some(k=>image.dict.entries[k]!==undefined)) reject();
            child = addPdfImageObjects(replacement,native.next,native.put,image,model);
        } else {
            child=copy(original,depth+1,delta);
            if (!child) return;
        }
        const prefix=last ? 'MokrewImage' : 'MokrewForm';
        let suffix=1;
        while (Object.hasOwn(entries,prefix+suffix)) suffix++;
        const alias=prefix+suffix;
        entries[alias]=child;
        nodes[index]={...node,operands:[pdfName(alias)]};
        if (last && branch.kind==='image' && (branch.fit==='contain' || branch.fit==='cover')) {
            const local=pdfImageEditContext(ref,index,ast.nodes,name);
            if(!local)reject();
            fitReplacement(nodes,{fit:branch.fit,target:local.target},branch.replacement);
        }
        const {Length,...metadata}=form.dict.entries;
        const cloned = native.put(native.next(),pdfStream(form.data,{...metadata,
            Resources:pdfDict({...resources.entries,XObject:pdfDict(entries)})}));
        native.author(cloned,nodes,ast);
        return cloned;
    }
    const delta=transform ? localObjectMatrix(model,context.page,branch.command.target,context.operatorIndex,branch.command.pageTransform) : undefined;
    const isolated = copy(context.reference,0,delta);
    if (isolated) replaceFormInvocation(model,context,native,native.attach(isolated));
    return native.changes;
}
