import type { PdfEnvironment } from '../pdfTypes.js';
import type { PdfOperation } from '../pdfTypes.js';
import type { PdfDictValue, PdfRefValue, PdfStreamValue } from '@mokrew/document/pdf/syntax/pdfValues';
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
import { isolatedFormTextNodes } from './pdfPageTextEditing.js';

const shapeMarker = 'MokrewReusableShape';
const privateMarker = 'MokrewFormInstance';
const fillMarker = 'MokrewFormFill';
const operator = (operator: string, operands: any[] = []) => ({ operator, operands });

function editingPage(model: PdfDocumentModel, pageNumber: number) {
    const page = Number.isInteger(pageNumber) ? model.getPages()[pageNumber - 1] : undefined;
    if (!page || !isPdfRef(page.pageRef)) throw new RangeError('PDF Form edit requires an indirect page');
    const raw = page.dict.entries.Contents;
    const resolved = model.resolve(raw);
    const contents = Array.isArray(resolved) ? [...resolved] : raw == null ? [] : [raw];
    const resourceEntries = { ...page.resources.entries };
    const xObjectEntries = { ...(model.resolve(resourceEntries.XObject) as PdfDictValue)?.entries };
    return { page, contents, resourceEntries, xObjectEntries };
}

function mutation(model: PdfDocumentModel, context: Record<string, any>) {
    const { page, contents, resourceEntries, xObjectEntries } = context;
    let objectNumber = maxPdfObjectNumber(model);
    const objects: any[] = [];
    const contentStreams: any[] = [];
    const pending = new Map();
    const next = () => pdfRef(++objectNumber);
    const put = (reference: PdfRefValue, value: unknown) => {
        pending.set(objectKey(reference.objectNumber, reference.generationNumber), value);
        objects.push({ ref: reference, value });
        return reference;
    };
    const resolve = (value: PdfRefValue) => (isPdfRef(value) ? pending.get(objectKey(value.objectNumber, value.generationNumber)) : undefined) ?? model.resolve(value);
    const setContent = (ref: PdfRefValue, ast: Record<string, unknown>) => contentStreams.push({ ref, ast });
    const author = (ref: PdfRefValue, operations: readonly any[], source?: Record<string, any>) => setContent(ref, createPdfAuthoredContentStreamAst(model, ref, operations, source as Parameters<typeof createPdfAuthoredContentStreamAst>[3]));
    const stream = (program: any, metadata: Record<string, unknown>) => {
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
            Contents:contents.length === 1 ? contents[0] : contents }));
    };
    const place = (name: string, x: number, y: number) => {
        if (![x,y].every(value => Number.isFinite(value) && Math.abs(value) < 1e10)) {
            throw new RangeError('PDF Form placement needs finite coordinates');
        }
        isolateVectorPaint(contents, resolve as Parameters<typeof isolateVectorPaint>[1], stream as Parameters<typeof isolateVectorPaint>[2]);
        contents.push(stream([operator('q'), operator('cm', [1, 0, 0, 1, Number(x.toFixed(6)), Number(y.toFixed(6))]),
            operator('Do', [pdfName(name)]), operator('Q')],
            { MokrewFormPlacement:true }));
    };
    return { changes: { objects, contentStreams }, next, put, setContent, author, stream, attach, place, persistPage };
}

export function planPdfAddReusableForm(model: PdfDocumentModel, command: PdfOperation) {
    validatePdfVectorShape(command as Parameters<typeof validatePdfVectorShape>[0]);
    const context = editingPage(model, command.pageNumber!);
    const native = mutation(model, context);
    // The stream's axis-aligned BBox is also a clip. Reserve room for the authored
    // stroke, including the initial miter limit, before referencing the same stream.
    const padding = command.strokeColor ? command.strokeWidth * 5 : 0;
    const root = native.stream(vectorProgram({ ...command, x:0, y:0 } as Parameters<typeof vectorProgram>[0]), {
        Type:pdfName('XObject'), Subtype:pdfName('Form'), FormType:1,
        BBox:[-padding, -padding, command.width + padding, command.height + padding],
        Resources:pdfDict({}), [shapeMarker]:pdfName(command.shape),
    });
    const name = native.attach(root);
    native.place(name, command.x, command.y);
    native.persistPage();
    return native.changes;
}

function selectedForm(model: PdfDocumentModel, command: PdfOperation) {
    const context = editingPage(model, command.pageNumber!);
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
    if (!isPdfStream(pageStream) || pageStream.dict.entries.F !== undefined) throw new Error('PDF Form edit needs a local page content stream');
    const ast = readPdfDocumentContentStreamAst(model, pageStream, isPdfRef(source) ? { ref: source } : {});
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

export function validatePdfFormInstanceTarget(model: PdfDocumentModel,command: PdfOperation) {
    selectedForm(model,command);
}

export function planPdfPlaceReusableForm(model: PdfDocumentModel, command: PdfOperation) {
    const context = selectedForm(model, command);
    if (!pdfNameValue(privateValue(context.form.dict.entries, shapeMarker))) throw new Error('The selected Form is not an authored reusable shape');
    const native = mutation(model, context);
    native.place(context.name, command.x, command.y);
    native.persistPage();
    return native.changes;
}

function resourceCopy(model: PdfDocumentModel, value: PdfStreamValue, native: Record<string, any>, copies: Map<string, PdfRefValue>, depth = 0): any {
    if (depth > 96 || copies.size > 20_000) throw new RangeError('PDF Form resource graph exceeds editing limits');
    if (isPdfRef(value)) {
        const key = objectKey((value as Record<string, any>).objectNumber, (value as Record<string, any>).generationNumber);
        const original = model.resolve(value);
        if (original === undefined) throw new Error('PDF Form resource refers to a missing object');
        if (['OCG', 'OCMD'].includes(pdfNameValue((original as PdfDictValue)?.entries?.Type)!)) return value;
        if (copies.has(key)) return copies.get(key);
        const copy = native.next();
        copies.set(key, copy);
        native.put(copy, resourceCopy(model, original as PdfStreamValue, native, copies, depth + 1));
        const edited = readEditedPdfContentStreams(model).get(key);
        if (edited) native.author(copy, edited.nodes, edited);
        return copy;
    }
    if (Array.isArray(value)) return value.map(item => resourceCopy(model, item, native, copies, depth + 1));
    if (isPdfStream(value) || isPdfDict(value)) {
        const data = isPdfStream(value) ? value.data : undefined;
        const dictionary = data ? value.dict : value;
        const { Length, ...entries } = (dictionary as PdfDictValue).entries;
        const type = pdfNameValue(entries.Type);
        if (['Catalog', 'Page', 'Pages', 'StructTreeRoot', 'DPart', 'DPartRoot', 'Annot'].includes(type!)
            || entries.StructParent !== undefined || entries.StructParents !== undefined || data && entries.F !== undefined) {
            throw new Error('PDF Form resource includes a document-level or external association');
        }
        const cloned = Object.fromEntries(Object.entries(data ? entries : (dictionary as PdfDictValue).entries)
            .map(([key, field]) => [key, key === 'OC' ? field : resourceCopy(model, field as PdfStreamValue, native, copies, depth + 1)]));
        return data ? pdfStream(data, cloned) : pdfDict(cloned);
    }
    return value;
}

export function planPdfDetachFormInstance(model: PdfDocumentModel, command: PdfOperation) {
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

function replaceFormInvocation(model: PdfDocumentModel, context: Record<string, any>, native: any, replacementName?: string) {
    const { ast, operation, operatorIndex } = context;
    const operators = replacementName === undefined ? ast.nodes.toSpliced(operatorIndex, 1)
        : ast.nodes.toSpliced(operatorIndex, 1, { ...operation, operands: [pdfName(replacementName)] });
    commitFormProgram(model,context,native,operators);
}

function transformCall(ast: Record<string, any>,i: number,matrix: any) {
    const nodes=ast.nodes,prior=nodes[i-1];
    const isolated=nodes[i-2]?.operator==='q' && prior?.operator==='cm' && nodes[i+1]?.operator==='Q';
    return isolated ? nodes.toSpliced(i-1,1,{...prior,operands:objectMatrix(multiplyPdfMatrix(prior.operands,matrix))}) :
        nodes.toSpliced(i,1,operator('q'),operator('cm',matrix),nodes[i],operator('Q'));
}

export function planPdfTransformFormInstance(model: PdfDocumentModel,command: PdfOperation) {
    const context=selectedForm(model,command);
    if(command.target.formPath)return isolateFormBranch(model,context,command,command.target.formPath);
    const native=mutation(model,context);
    const {ast,operatorIndex:i,page}=context;
    const matrix=localObjectMatrix(model,page,command.target,i,command.pageTransform);
    commitFormProgram(model,context,native,transformCall(ast,i,matrix));
    return native.changes;
}

function commitFormProgram(model: PdfDocumentModel,context: Record<string, any>,native: Record<string, any>,operators: any[]) {
    const {ast,position,pageStream,contents,source,page}=context;
    const pageKey = objectKey(page.pageRef.objectNumber, page.pageRef.generationNumber);
    const incoming = model.objectReferences.incoming.get(objectKey(source.objectNumber, source.generationNumber)) ?? [];
    const exclusive = contents.filter((ref: any) => samePdfRef(ref, source)).length === 1 && incoming.every(owner => owner.fromKey === pageKey);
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

export function planPdfDeleteFormInstance(model: PdfDocumentModel, command: PdfOperation) {
    const context = selectedForm(model, command);
    const native = mutation(model, context);
    replaceFormInvocation(model, context, native);
    return native.changes;
}

export function planPdfSetFormInstanceFill(model: PdfDocumentModel, command: PdfOperation) {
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
export function planPdfNestedImageReplacement(model: PdfDocumentModel, command: PdfOperation) {
    const context = selectedForm(model,command);
    const path=command.target.nested;
    if (!path?.leaf || path.leaf.imageName!==command.imageName ||
        !['preserve','contain','cover'].includes(command.fit??'preserve')) throw new Error('PDF 嵌套图片路径已失效或无法安全分离');
    return isolateFormBranch(model,context,command,path,pdfImportedImage(command));
}

export function planPdfFormTextReplacement(model: PdfDocumentModel,command: PdfOperation,environmentBonds: PdfEnvironment | undefined) {
    const context=selectedForm(model,command);
    return isolateFormBranch(model,context,command,command.target.formText,undefined,environmentBonds);
}

function isolateFormBranch(model: PdfDocumentModel,context: Record<string, any>,command: PdfOperation,path: Record<string, any>,replacement?: Record<string, any> | undefined,environmentBonds?: PdfEnvironment) {
    const {calls,leaf}=path;
    const transform=command.kind==='pdf.transformFormInstance';
    const reject=()=>{throw new Error(transform?'PDF 表单对象的调用路径已变化或无法安全分离':
        replacement?'PDF 嵌套图片路径已失效或无法安全分离':'PDF 文字调用路径已失效或无法安全分离');};
    if (!Array.isArray(calls) || !calls.length || calls.length>16 || !leaf) reject();
    const outer = calls[0];
    if (outer.nodeId !== context.operation.meta?.nodeId || outer.operatorIndex !== context.operatorIndex ||
        outer.streamIndex !== context.position || outer.streamObjectNumber !== context.source.objectNumber ||
        outer.streamGenerationNumber !== context.source.generationNumber || outer.formName !== context.name) reject();
    const native = mutation(model,context);
    const visited = new Set();
    function copy(ref: PdfRefValue, depth: number,delta: number[] | undefined) {
        const call = calls[depth];
        const key = objectKey(ref.objectNumber,ref.generationNumber);
        if (visited.has(key) || call.formObjectNumber !== ref.objectNumber ||
            call.formGenerationNumber !== ref.generationNumber) reject();
        visited.add(key);
        const form = model.resolve(ref);
        if (!isPdfStream(form) || pdfNameValue(form.dict.entries.Subtype) !== 'Form'
            || ['F','Ref','StructParent','StructParents','OPI'].some(k=>Object.hasOwn(form.dict.entries,k))) reject();
        const resources = model.resolve((form! as PdfStreamValue).dict.entries.Resources);
        const xobjects = model.resolve((resources as PdfDictValue)?.entries?.XObject) as PdfDictValue;
        if (!isPdfDict(resources)) reject();
        const ast = readPdfDocumentContentStreamAst(model,form as Parameters<typeof readPdfDocumentContentStreamAst>[1],{ref});
        const last = depth+1 === calls.length;
        if (!replacement && !transform) {
            if (ast.opaque || ast.nodes.some(node=>node.operator==='W'||node.operator==='W*')) reject();
            if (last) {
                const nodes=isolatedFormTextNodes(model,context.page,ref,ast,command,environmentBonds);
                if (!nodes) return;
                const {Length,...metadata}=(form! as PdfStreamValue).dict.entries;
                const clone=native.put(native.next(),pdfStream((form! as PdfStreamValue).data,metadata));
                native.author(clone,nodes,ast);
                return clone;
            }
        }
        if (!isPdfDict(xobjects)) reject();
        const next = last ? leaf : calls[depth+1];
        const index = next.operatorIndex;
        const node = ast.nodes[index];
        const name = last && !transform ? leaf.imageName : next.formName;
        if (ast.opaque || next.streamObjectNumber !== ref.objectNumber || next.streamGenerationNumber !== ref.generationNumber
            || !Number.isSafeInteger(index) || !node || node.operator !== 'Do' || node.operandError ||
            node.meta?.nodeId !== next.nodeId || node.operands.length!==1 || pdfNameValue(node.operands[0]) !== name) reject();
        const original: PdfRefValue = xobjects.entries[name]! as PdfRefValue;
        if (!isPdfRef(original)) reject();
        if (transform) {
            delta=localFormMatrix(ast,model.resolve((form! as PdfStreamValue).dict.entries.Matrix)??[1,0,0,1,0,0],index,delta);
            if(last) {
                const part=model.resolve(original);
                if(!isPdfStream(part) || pdfNameValue(part.dict.entries.Subtype)!=='Form' ||
                   original.objectNumber!==leaf.formObjectNumber || original.generationNumber!==leaf.formGenerationNumber ||
                   ['F','Ref','StructParent','StructParents','OPI'].some(k=>Object.hasOwn(part.dict.entries,k))) reject();
                const {Length,...metadata}=(form! as PdfStreamValue).dict.entries;
                const clone=native.put(native.next(),pdfStream((form! as PdfStreamValue).data,metadata));
                native.author(clone,transformCall(ast,index,delta),ast);
                return clone;
            }
        }
        const entries = {...xobjects.entries};
        const nodes = [...ast.nodes];
        let child;
        if (last) {
            const image=model.resolve(original);
            const local=pdfImageEditContext(ref,index,nodes,name);
            if (!local || original.objectNumber!==leaf.imageObjectNumber || original.generationNumber!==leaf.imageGenerationNumber
                || !isPdfStream(image) || pdfNameValue(image.dict.entries.Subtype)!=='Image'
                || ['StructParent','Alternates','ImageMask','OPI','F'].some(k=>image.dict.entries[k]!==undefined)) reject();
            child = addPdfImageObjects(replacement!,native.next,native.put,image,model);
        } else {
            child=copy(original,depth+1,delta);
            if (!child) return;
        }
        const prefix=last ? 'MokrewImage' : 'MokrewForm';
        let suffix=1;
        while (Object.hasOwn(entries,prefix+suffix)) suffix++;
        const alias=prefix+suffix;
        entries[alias]=child;
        nodes[index]={...node!,operands:[pdfName(alias)]};
        if (last && (command.fit==='contain' || command.fit==='cover')) {
            const local=pdfImageEditContext(ref,index,ast.nodes as Parameters<typeof pdfImageEditContext>[2],name);
            fitReplacement(nodes,{fit:command.fit,target:local!.target},replacement!);
        }
        const {Length,...metadata}=(form! as PdfStreamValue).dict.entries;
        const cloned = native.put(native.next(),pdfStream((form! as PdfStreamValue).data,{...metadata,
            Resources:pdfDict({...(resources as PdfDictValue).entries,XObject:pdfDict(entries)})}));
        native.author(cloned,nodes,ast);
        return cloned;
    }
    const delta=transform ? localObjectMatrix(model,context.page,command.target,context.operatorIndex,command.pageTransform) : undefined;
    const isolated = copy(context.reference,0,delta);
    if (isolated) replaceFormInvocation(model,context,native,native.attach(isolated));
    return native.changes;
}
