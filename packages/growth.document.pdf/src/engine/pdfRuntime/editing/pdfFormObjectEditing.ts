// @ts-nocheck
import { parsePdfContentStreamAst } from '../content/pdfContentStream.js';
import { decodePdfStream } from '../content/pdfStreamContexts.js';
import { pdfNameValue } from '../syntax/pdfValueAccessors.js';
import { isPdfDict, isPdfRef, isPdfStream, objectKey } from '../syntax/pdfValues.js';
import { maxPdfObjectNumber, pdfDict, pdfName, pdfRef, pdfStream, samePdfRef } from './pdfSessionMutationValues.js';
import { isolateVectorPaint, validatePdfVectorShape, vectorProgram } from './pdfPageVectorEditing.js';
import { validateRgb } from './pdfEditingValidation.js';

const shapeMarker = 'EchoInkReusableShape';
const privateMarker = 'EchoInkFormInstance';
const fillMarker = 'EchoInkFormFill';
const programBytes = program => Buffer.from(program.join('\n') + '\n', 'ascii');

function editingPage(model, pageNumber) {
    const page = Number.isInteger(pageNumber) ? model.getPages()[pageNumber - 1] : undefined;
    if (!page || !isPdfRef(page.pageRef)) throw new RangeError('PDF Form edit requires an indirect page');
    const raw = page.dict.entries.Contents;
    const resolved = model.resolve(raw);
    const contents = Array.isArray(resolved) ? [...resolved] : raw == null ? [] : [raw];
    const resourceEntries = { ...page.resources.entries };
    const xObjectEntries = { ...model.resolve(resourceEntries.XObject)?.entries };
    return { page, contents, resourceEntries, xObjectEntries };
}

function mutation(model, context) {
    const { page, contents, resourceEntries, xObjectEntries } = context;
    let objectNumber = maxPdfObjectNumber(model);
    const objects = [];
    const pending = new Map();
    const next = () => pdfRef(++objectNumber);
    const put = (reference, value) => {
        pending.set(objectKey(reference.objectNumber, reference.generationNumber), value);
        objects.push({ ref: reference, value });
        return reference;
    };
    const resolve = value => (isPdfRef(value) ? pending.get(objectKey(value.objectNumber, value.generationNumber)) : undefined) ?? model.resolve(value);
    const stream = (program, metadata) => put(next(), pdfStream(programBytes(program), metadata));
    const attach = reference => {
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
    const place = (name, x, y) => {
        if (![x,y].every(value => Number.isFinite(value) && Math.abs(value) < 1e10)) {
            throw new RangeError('PDF Form placement needs finite coordinates');
        }
        isolateVectorPaint(contents, resolve, stream);
        contents.push(stream(['q', '1 0 0 1 ' + x.toFixed(6) + ' ' + y.toFixed(6) + ' cm', '/' + name + ' Do', 'Q'],
            { EchoInkFormPlacement:true }));
    };
    return { objects, next, put, attach, place, persistPage };
}

export function planPdfAddReusableForm(model, command) {
    validatePdfVectorShape(command);
    const context = editingPage(model, command.pageNumber);
    const native = mutation(model, context);
    // The stream's axis-aligned BBox is also a clip. Reserve room for the authored
    // stroke, including the initial miter limit, before referencing the same stream.
    const padding = command.strokeColor ? command.strokeWidth * 5 : 0;
    const root = native.put(native.next(), pdfStream(programBytes(vectorProgram({ ...command, x:0, y:0 })), {
        Type:pdfName('XObject'), Subtype:pdfName('Form'), FormType:1,
        BBox:[-padding, -padding, command.width + padding, command.height + padding],
        Resources:pdfDict({}), [shapeMarker]:pdfName(command.shape),
    }));
    const name = native.attach(root);
    native.place(name, command.x, command.y);
    native.persistPage();
    return { objects:native.objects };
}

function selectedForm(model, command) {
    const context = editingPage(model, command.pageNumber);
    const target = command.target;
    if (!target || !Number.isSafeInteger(target.operatorIndex) || target.operatorIndex < 0) {
        throw new TypeError('PDF Form editing requires an occurrence target');
    }
    const expected = { kind:'ref', objectNumber:target.streamObjectNumber, generationNumber:target.streamGenerationNumber };
    const position = target.streamIndex;
    if (!Number.isSafeInteger(position) || position < 0 || !samePdfRef(context.contents[position], expected)) {
        throw new Error('PDF Form edit needs a uniquely identifiable page occurrence');
    }
    const source = context.contents[position];
    const pageStream = model.resolve(source);
    if (!isPdfStream(pageStream) || pageStream.dict.entries.F !== undefined) throw new Error('PDF Form edit needs a local page content stream');
    const bytes = decodePdfStream(pageStream);
    const operation = parsePdfContentStreamAst(bytes).nodes[target.operatorIndex];
    const name = pdfNameValue(operation?.operands[0]);
    const reference = name && context.xObjectEntries[name];
    const form = model.resolve(reference);
    if (operation?.operator !== 'Do' || operation.operandError || !name || name !== target.formName
        || operation.sourceSpan.start !== target.start || operation.sourceSpan.end !== target.end
        || !isPdfRef(reference) || reference.objectNumber !== target.formObjectNumber || reference.generationNumber !== target.formGenerationNumber
        || !isPdfStream(form) || pdfNameValue(form.dict.entries.Subtype) !== 'Form' || form.dict.entries.F !== undefined) {
        throw new Error('PDF Form occurrence is stale or is not a local Form XObject');
    }
    return { ...context, source, pageStream, bytes, operation, name, reference, form, position };
}

export function planPdfPlaceReusableForm(model, command) {
    const context = selectedForm(model, command);
    if (!pdfNameValue(context.form.dict.entries[shapeMarker])) throw new Error('The selected Form is not an authored reusable shape');
    const native = mutation(model, context);
    native.place(context.name, command.x, command.y);
    native.persistPage();
    return { objects:native.objects };
}

function resourceCopy(model, value, native, copies, depth = 0) {
    if (depth > 96 || copies.size > 20_000) throw new RangeError('PDF Form resource graph exceeds editing limits');
    if (isPdfRef(value)) {
        const key = objectKey(value.objectNumber, value.generationNumber);
        const original = model.resolve(value);
        if (original === undefined) throw new Error('PDF Form resource refers to a missing object');
        if (['OCG', 'OCMD'].includes(pdfNameValue(original?.entries?.Type))) return value;
        if (copies.has(key)) return copies.get(key);
        const copy = native.next();
        copies.set(key, copy);
        native.put(copy, resourceCopy(model, original, native, copies, depth + 1));
        return copy;
    }
    if (Array.isArray(value)) return value.map(item => resourceCopy(model, item, native, copies, depth + 1));
    if (isPdfStream(value) || isPdfDict(value)) {
        const data = isPdfStream(value) ? value.data : undefined;
        const dictionary = data ? value.dict : value;
        const { Length, ...entries } = dictionary.entries;
        const type = pdfNameValue(entries.Type);
        if (['Catalog', 'Page', 'Pages', 'StructTreeRoot', 'DPart', 'DPartRoot', 'Annot'].includes(type)
            || entries.StructParent !== undefined || entries.StructParents !== undefined || data && entries.F !== undefined) {
            throw new Error('PDF Form resource includes a document-level or external association');
        }
        const cloned = Object.fromEntries(Object.entries(data ? entries : dictionary.entries)
            .map(([key, field]) => [key, key === 'OC' ? field : resourceCopy(model, field, native, copies, depth + 1)]));
        return data ? pdfStream(data, cloned) : pdfDict(cloned);
    }
    return value;
}

function editableStreamEntries(stream) {
    const { Length, Filter, DecodeParms, ...entries } = stream.dict.entries;
    return entries;
}

export function planPdfDetachFormInstance(model, command) {
    const context = selectedForm(model, command);
    const { form, page } = context;
    const native = mutation(model, context);
    let localResources = model.resolve(form.dict.entries.Resources);
    if (!localResources) {
        const ops = parsePdfContentStreamAst(decodePdfStream(form)).nodes;
        const namedOperators = new Set(['Do', 'Tf', 'gs', 'sh', 'cs', 'CS', 'scn', 'SCN', 'BDC', 'DP']);
        if (ops.some(node => namedOperators.has(node.operator)) || Object.hasOwn(page.resources.entries,'ColorSpace')) {
            throw new Error('This older Form requires inherited resources');
        }
        localResources = pdfDict({});
    }
    if (!isPdfDict(localResources)) throw new Error('PDF Form requires a valid resource dictionary');
    const root = native.next();
    const copies = new Map([[objectKey(context.reference.objectNumber, context.reference.generationNumber), root]]);
    const directColors = parsePdfContentStreamAst(decodePdfStream(form)).nodes.filter(node => node.operator === 'rg' && !node.operandError);
    const cloned = resourceCopy(model, pdfStream(form.data, { ...form.dict.entries, Resources:localResources,
        [privateMarker]:true, [fillMarker]:directColors.length === 1 }), native, copies);
    native.put(root, cloned);
    const name = native.attach(root);
    replaceFormInvocation(model, context, native, '/' + name + ' Do');
    return { objects:native.objects };
}

function replaceFormInvocation(model, context, native, replacement) {
    const { bytes, operation, position, pageStream, contents, source, page } = context;
    const updated = Buffer.concat([bytes.subarray(0, operation.sourceSpan.start), Buffer.from(replacement, 'ascii'),
        bytes.subarray(operation.sourceSpan.end)]);
    const pageKey = objectKey(page.pageRef.objectNumber, page.pageRef.generationNumber);
    const incoming = model.objectReferences.incoming.get(objectKey(source.objectNumber, source.generationNumber)) ?? [];
    const exclusive = contents.filter(ref => samePdfRef(ref, source)).length === 1 && incoming.every(owner => owner.fromKey === pageKey);
    if (!exclusive && page.dict.entries.StructParents !== undefined) throw new Error('PDF Form occurrence has shared tagged page content');
    contents[position] = native.put(exclusive ? source : native.next(), pdfStream(updated, editableStreamEntries(pageStream)));
    native.persistPage();
}

export function planPdfDeleteFormInstance(model, command) {
    const context = selectedForm(model, command);
    const native = mutation(model, context);
    replaceFormInvocation(model, context, native, '\n');
    return { objects:native.objects };
}

export function planPdfSetFormInstanceFill(model, command) {
    validateRgb(command.fillColor);
    const context = selectedForm(model, command);
    const { form, reference } = context;
    if (form.dict.entries[privateMarker] !== true || form.dict.entries[fillMarker] !== true) {
        throw new Error('Copy the Form instance to its own resource before changing its fill');
    }
    if ((model.objectReferences.incoming.get(objectKey(reference.objectNumber, reference.generationNumber)) ?? []).length !== 1) {
        throw new Error('PDF Form fill requires independent resources');
    }
    const occurrences = context.contents.reduce((count, source) => {
        const stream = model.resolve(source);
        if (!isPdfStream(stream) || stream.dict.entries.F !== undefined) throw new Error('PDF Form fill requires local content streams');
        return count + parsePdfContentStreamAst(decodePdfStream(stream)).nodes.filter(node =>
            node.operator === 'Do' && pdfNameValue(node.operands[0]) === context.name).length;
    }, 0);
    if (occurrences !== 1) throw new Error('PDF Form resource is shared by multiple placements');
    const bytes = decodePdfStream(form);
    const colors = parsePdfContentStreamAst(bytes).nodes.filter(node => node.operator === 'rg' && !node.operandError);
    if (colors.length !== 1) throw new Error('The selected Form shape has no single editable RGB fill');
    const segment = colors[0].sourceSpan;
    const fill = command.fillColor.map(value => value.toFixed(6)).join(' ') + ' rg';
    const updated = Buffer.concat([bytes.subarray(0, segment.start), Buffer.from(fill, 'ascii'), bytes.subarray(segment.end)]);
    return { objects:[{ ref:reference, value:pdfStream(updated, editableStreamEntries(form)) }] };
}

export function pdfFormOccurrenceProperties(stream) {
    return {
        reusableShape: pdfNameValue(stream.dict.entries[shapeMarker]),
        privateResources: stream.dict.entries[privateMarker] === true,
        editableFill: stream.dict.entries[fillMarker] === true,
    };
}
