import type { PdfDictValue, PdfStreamValue, PdfValue } from '@mokrew/document/pdf/syntax/pdfValues';
import type { PdfDocumentModel } from '../document/pdfDocumentModel.js';
import { readPdfDocumentContentStreamAst } from '../document/pdfDocumentAst.js';
import { inspectReachablePdfValues } from '../document/pdfFullRewrite.js';
import { multiplyPdfMatrix } from '../geometry/pdfGeometry.js';
import { pdfNameValue } from '@mokrew/document/pdf/syntax/pdfValueAccessors';
import { isPdfDict, isPdfName, isPdfRef, isPdfStream } from '@mokrew/document/pdf/syntax/pdfValues';
import { boxPolygon, identity, normalizedBox, point } from './pdfRedactionCoverage.js';

export const imageOwnershipError = () => new Error('The shared PDF image has a placement or alias whose visibility could not be verified. No copy was created.');

export function imageBounds(points: any[]) {
    const xs = points.map(p=>p[0]);
    const ys = points.map(p=>p[1]);
    return [Math.min(...xs),Math.min(...ys),Math.max(...xs),Math.max(...ys)];
}
const fullBounds = [-Infinity,-Infinity,Infinity,Infinity];
const emptyBounds = [Infinity,Infinity,-Infinity,-Infinity];
const intersection = (a: Record<string, any>,b: number[]) => [Math.max(a[0],b[0]!),Math.max(a[1],b[1]!),Math.min(a[2],b[2]!),Math.min(a[3],b[3]!)];
const expandedBounds = (a: number[],b: number[]) => [Math.min(a[0]!,b[0]!),Math.min(a[1]!,b[1]!),Math.max(a[2]!,b[2]!),Math.max(a[3]!,b[3]!)];
const matrixValue = (value: any[]) => Array.isArray(value) && value.length === 6 && value.every(Number.isFinite);
const pathOperands = { m:2,l:2,c:6,v:4,y:4,h:0,re:4 };
const pathEnd = new Set(['n','f','f*','F','S','s','B','B*','b','b*']);
const implicitImageUse = ({ operator, operands }: Record<string, any>) => operator === 'Do' || operator === 'gs' || !operator
    || (operator === 'scn' || operator === 'SCN') && operands.some(isPdfName);

function operators(model: PdfDocumentModel, stream: PdfStreamValue) {
    const entries=stream.dict.entries;
    const indirect = (value: unknown): boolean => isPdfRef(value) || Array.isArray(value) && value.some(indirect)
        || isPdfDict(value) && Object.values(value.entries).some(indirect);
    if (entries.F!==undefined || entries.FFilter!==undefined || entries.FDecodeParms!==undefined
        || [entries.Filter,entries.DecodeParms,entries.DP].some(indirect)) throw imageOwnershipError();
    const parsed = readPdfDocumentContentStreamAst(model, stream);
    if (parsed.opaque || parsed.trailingOperandCount || parsed.nodes.some(node=>!node.supported)) throw imageOwnershipError();
    return parsed.nodes;
}

function reverseGraph(model: PdfDocumentModel) {
    const incoming = new Map();
    const link = (owner: Record<string, any>,key: string | number,raw: any) => {
        const value = model.resolve(raw);
        if (!value || typeof value !== 'object') return;
        const items = incoming.get(value) ?? [];
        items.push({ owner,key });
        incoming.set(value,items);
    };
    for (const value of inspectReachablePdfValues(model)) {
        if (isPdfDict(value)) for (const [key,raw] of Object.entries(value.entries)) link(value,key,raw);
        else if (isPdfStream(value)) link(value,'dict',value.dict);
        else if (Array.isArray(value)) value.forEach((raw,index)=>link(value,index,raw));
    }
    link(model.trailer,'Root',model.trailer.entries.Root);
    link(model.trailer,'Info',model.trailer.entries.Info);
    return incoming;
}

export function collectPdfImageUses(model: PdfDocumentModel, pages: any[]) {
    const knownPages = new Set();
    const resourceOwners = new Set();
    const xObjectTables = new Set();
    const knownForms = new Set();
    const uncertain = new Set();
    const scopedForms = new Set();
    const uses: any[] = [];
    const parsedStreams = new Map();
    let operationCount = 0;
    const read = (stream: PdfStreamValue) => {
        if (!parsedStreams.has(stream)) parsedStreams.set(stream,operators(model,stream));
        return parsedStreams.get(stream);
    };
    const registered = (resources: PdfDictValue) => {
        if (!isPdfDict(resources)) return undefined;
        resourceOwners.add(resources);
        const table = model.resolve(resources.entries.XObject);
        if (isPdfDict(table)) xObjectTables.add(table);
        return table;
    };
    const appearanceOpacityOnly = (stream: PdfStreamValue, { operator, operands }: Record<string, any>) => {
        if (operator !== 'gs' || operands.length !== 1 || !isPdfName(operands[0])) return false;
        if (pdfNameValue(model.resolve(stream.dict.entries.Subtype)) !== 'Form') return false;
        const resources = model.resolve(stream.dict.entries.Resources);
        const states = model.resolve((resources as PdfDictValue)?.entries?.ExtGState);
        const state = model.resolve((states as PdfDictValue)?.entries?.[operands[0].value]);
        if (!isPdfDict(state) || pdfNameValue(model.resolve(state.entries.Type)) !== 'ExtGState') return false;
        return Object.entries(state.entries).every(([key, raw]) => {
            if (key === 'Type') return true;
            const opacity = model.resolve(raw);
            return (key === 'CA' || key === 'ca') && Number.isFinite(opacity) && (opacity! as number) >= 0 && (opacity! as number) <= 1;
        });
    };
    const ambient = (value: PdfValue, active = new Set(), isAppearance = false) => {
        value = model.resolve(value) as PdfValue;
        if (!value || typeof value !== 'object') return false;
        if (active.has(value) || active.size>=20) return true;
        if (isPdfStream(value)) {
            try {
                return read(value).some((node: any)=>implicitImageUse(node) && !(isAppearance && appearanceOpacityOnly(value,node)));
            } catch { return true; }
        }
        if (!isPdfDict(value) && !Array.isArray(value)) return false;
        active.add(value);
        const result = (Array.isArray(value) ? value : Object.values(value.entries)).some(raw=>ambient(raw,active,isAppearance));
        active.delete(value);
        return result;
    };
    const hasAmbientImages = (resources: PdfDictValue) => {
        const fontTable = model.resolve(resources?.entries?.Font);
        return isPdfDict(fontTable) && Object.values(fontTable.entries).some(raw => {
            const font = model.resolve(raw);
            return pdfNameValue(model.resolve((font as PdfDictValue)?.entries?.Subtype)) === 'Type3' && ambient((font! as PdfDictValue).entries.CharProcs!);
        });
    };

    function body(streams: PdfStreamValue[], page: Record<string, any>, resources: PdfDictValue, inherited: any) {
        const table = registered(resources);
        if (hasAmbientImages(resources)) uncertain.add(table);
        const stack = [];
        let state = inherited;
        let path = emptyBounds;
        let clipPending = false;
        try {
            for (const stream of streams) for (const node of read(stream)) {
                const { operator:op, operands } = node;
                if (++operationCount>5_000_000) throw imageOwnershipError();
                if (op === 'q' || op === 'Q') {
                    if (operands.length || op === 'Q' && !stack.length) throw imageOwnershipError();
                    if (op === 'q') stack.push(state);
                    else state = stack.pop();
                } else if (op === 'cm') {
                    if (!matrixValue(operands)) throw imageOwnershipError();
                    state = { ...state, matrix:multiplyPdfMatrix(state.matrix,operands) };
                } else if (Object.hasOwn(pathOperands,op)) {
                    if (operands.length!==pathOperands[op as keyof typeof pathOperands] || !operands.every(Number.isFinite)) throw imageOwnershipError();
                    const [x,y,w,h] = operands;
                    const coordinates = op === 're' ? boxPolygon(normalizedBox([x,y,x+w,y+h])!)
                        : Array.from({ length:operands.length/2 },(_,i)=>operands.slice(i*2,i*2+2));
                    if (coordinates.length) path=expandedBounds(path,imageBounds(coordinates.map(p=>point(state.matrix,p))));
                } else if (op === 'W' || op === 'W*') {
                    if (clipPending || operands.length) throw imageOwnershipError();
                    clipPending = true;
                } else if (pathEnd.has(op)) {
                    if (clipPending) {
                        if (!path.every(Number.isFinite)) throw imageOwnershipError();
                        // The hull is a superset, even for curved and even-odd clip subpaths.
                        state = { ...state, visible:intersection(state.visible,path) };
                    }
                    clipPending = false;
                    path = emptyBounds;
                } else if (op === 'Do') {
                    if (operands.length !== 1 || !isPdfName(operands[0]) || !isPdfDict(table)) throw imageOwnershipError();
                    const ref = table.entries[operands[0].value];
                    const target = model.resolve(ref);
                    const type = pdfNameValue(model.resolve((target as PdfStreamValue)?.dict?.entries.Subtype));
                    if (!isPdfStream(target)) throw imageOwnershipError();
                    if (type === 'Image') {
                        uses.push({ page:page.pageNumber, ref,target,resources,matrix:state.matrix,visible:state.visible });
                    } else if (type === 'Form' && !target.dict.entries.Ref && !scopedForms.has(target) && scopedForms.size<16) {
                        const matrix = model.resolve(target.dict.entries.Matrix) ?? identity;
                        const box = normalizedBox(model.resolve(target.dict.entries.BBox) as PdfValue[]);
                        if (!matrixValue(matrix as Parameters<typeof matrixValue>[0]) || !box) throw imageOwnershipError();
                        const mapped = multiplyPdfMatrix(state.matrix,matrix as readonly number[]);
                        const bound = imageBounds(boxPolygon(box).map(p=>point(mapped,p)));
                        knownForms.add(target);
                        scopedForms.add(target);
                        body([target],page,(model.resolve(target.dict.entries.Resources) ?? resources) as PdfDictValue,{
                            matrix:mapped,visible:intersection(state.visible,bound),
                        });
                        scopedForms.delete(target);
                    } else throw imageOwnershipError();
                } else if (implicitImageUse(node)) uncertain.add(table);
            }
            if (stack.length || clipPending) throw imageOwnershipError();
        } catch {
            uncertain.add(table);
        }
    }

    for (const page of pages) {
        const effective = page.resources;
        const table = registered(effective);
        knownPages.add(page.dict);
        for (const ancestor of page.inheritance.ancestors) knownPages.add(model.resolve(ancestor));
        const origin = page.inheritance.attributes.Resources.objectRef;
        if (origin) knownPages.add(model.resolve(origin));
        if (!isPdfDict(table)) continue;
        const annotations = model.resolve(page.dict.entries.Annots);
        if (Array.isArray(annotations) && annotations.some(raw=>ambient((model.resolve(raw) as PdfDictValue)?.entries?.AP!,new Set(),true))) uncertain.add(table);
        body(page.contents,page,effective,{ matrix:identity,visible:normalizedBox(page.mediaBox) ?? fullBounds });
    }

    let graph: any;
    function assertOwner(target: PdfDictValue, maskParents?: Set<string> | undefined, alternateParents?: Set<string>) {
        graph ??= reverseGraph(model);
        const visiting = new Set();
        const checkedTables = new Set();
        function checkTables(value: PdfDictValue | any[], rules: (...args: any[]) => any) {
            if (visiting.has(value)) throw imageOwnershipError();
            if (checkedTables.has(value)) return;
            const sources = graph.get(value) ?? [];
            if (!sources.length) throw imageOwnershipError();
            visiting.add(value);
            for (const { owner,key } of sources) {
                if (!rules(owner,key)) throw imageOwnershipError();
            }
            visiting.delete(value);
            checkedTables.add(value);
        }
        const tables = (owner: PdfDictValue,key: string) => {
            if (typeof key !== 'string' || !xObjectTables.has(owner) || uncertain.has(owner)) return false;
            checkTables(owner,(resource,role) => {
                if (role !== 'XObject' || !resourceOwners.has(resource)) return false;
                checkTables(resource,(container,field) => {
                    if (field !== 'Resources') return false;
                    if (knownPages.has(container)) return true;
                    const wrappers = graph.get(container) ?? [];
                    if (!wrappers.length) return false;
                    for (const { owner:form,key:edge } of wrappers) {
                        if (edge !== 'dict' || !knownForms.has(form)) return false;
                        checkTables(form,tables);
                    }
                    return true;
                });
                return true;
            });
            return true;
        };
        // An alternate belongs to every placement of every primary referencing
        // it. A second path to the array, entry or stream must not escape review.
        if (alternateParents) {
            checkTables(target,(item,field)=>{
                if (field!=='Image' || !isPdfDict(item)) return false;
                checkTables(item,(array,index)=>{
                    if (!Array.isArray(array) || !Number.isInteger(index)) return false;
                    checkTables(array,(dict,property)=>property==='Alternates' && alternateParents.has(dict));
                    return true;
                });
                return true;
            });
            return;
        }
        checkTables(target,(owner,key) => maskParents ? maskParents.has(owner) && (key==='SMask' || key==='Mask') : tables(owner,key));
    }

    return { uses, assertOwner };
}
