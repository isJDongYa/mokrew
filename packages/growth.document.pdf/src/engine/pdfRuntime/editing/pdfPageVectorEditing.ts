import { pdfVectorShapeKey } from '../content/pdfPathHitGeometry.js';
import { readPdfDocumentContentStreamAst, replacePdfContentStreamAstNodes } from '../document/pdfDocumentAst.js';
import { createPdfAuthoredContentStreamAst } from '../document/pdfDocumentContentAst.js';
import type { parsePdfDocumentModel } from '../document/pdfDocumentModel.js';
import { pdfNameValue } from '../syntax/pdfValueAccessors.js';
import { isPdfRef, isPdfStream, objectKey } from '../syntax/pdfValues.js';
import { maxPdfObjectNumber, pdfDict, pdfName, pdfRef, pdfStream, samePdfRef } from './pdfSessionMutationValues.js';

type Region = { x: number; y: number; width: number; height: number };
type Rgb = readonly [number, number, number];
type VectorShape = Region & {
    shape: 'rectangle' | 'ellipse' | 'triangle' | 'line';
    fillColor?: Rgb;
    strokeColor?: Rgb;
    strokeWidth?: number;
};
type VectorTarget = {
    streamObjectNumber: number;
    streamGenerationNumber: number;
    startOperatorIndex: number;
    operatorIndex: number;
    start: number;
    end: number;
};
type VectorOutline = { pageNumber: number; target: VectorTarget; strokeColor: Rgb; strokeWidth: number };
type VectorOrder = { pageNumber: number; target: VectorTarget; order: 'front' | 'back' };
type VectorSelection = Pick<VectorOutline, 'pageNumber' | 'target'>;
type PdfDocument = ReturnType<typeof parsePdfDocumentModel>;
type StreamRef = ReturnType<typeof pdfRef>;
type Stream = ReturnType<typeof pdfStream> & { kind: 'stream' };
type ContentAst = ReturnType<typeof createPdfAuthoredContentStreamAst>;
type Operation = Parameters<typeof createPdfAuthoredContentStreamAst>[2][number];
const boundaryKey = 'EchoInkVectorBoundary';
const pathOperators = new Set(['m', 'l', 'c', 'v', 'y', 'h', 're']);
const paintOperators = new Set(['S', 's', 'f', 'F', 'f*', 'B', 'B*', 'b', 'b*']);

function isRgb(value: unknown): value is Rgb {
    return Array.isArray(value) && value.length === 3
        && Array.from(value).every(component => typeof component === 'number' && component >= 0 && component <= 1);
}

export function validatePdfVectorShape(command: VectorShape): void {
    const { shape, x, y, width, height, fillColor, strokeColor, strokeWidth } = command;
    if (!['rectangle', 'ellipse', 'triangle', 'line'].includes(shape)) throw new TypeError('Unknown PDF vector shape');
    if (![x, y, x + width, y + height].every(value => Number.isFinite(value) && Math.abs(value) < 1e10)
        || !Number.isFinite(width) || !Number.isFinite(height) || width < .000001 || height < .000001) {
        throw new RangeError('PDF vector shape needs a finite positive region');
    }
    if ((fillColor !== undefined && !isRgb(fillColor)) || (strokeColor !== undefined && !isRgb(strokeColor))) {
        throw new TypeError('PDF vector colors must contain three RGB components between zero and one');
    }
    if (shape === 'line' ? !strokeColor || fillColor : !strokeColor && !fillColor) {
        throw new TypeError('A line needs a stroke, and a closed shape needs a fill or stroke');
    }
    if (strokeColor) validateStrokeWidth(strokeWidth);
}

function validateStrokeWidth(width: number | undefined) {
    if (width === undefined || !Number.isFinite(width) || width < .000001 || width > 1000) {
        throw new RangeError('PDF vector stroke width must be positive and at most 1000');
    }
}

const operation = (operator: string, operands: readonly unknown[] = []): Operation => ({ operator, operands });
const numeric = (operands: readonly number[], operator: string) => operation(operator, operands.map(value => Number(value.toFixed(6))));

function shapePath({ shape, x, y, width, height }: VectorShape): Operation[] {
    const right = x + width, top = y + height, cx = x + width / 2, cy = y + height / 2;
    const move = (px: number, py: number) => numeric([px, py], 'm');
    const line = (px: number, py: number) => numeric([px, py], 'l');
    if (shape === 'line') return [move(x, y), line(right, top)];
    if (shape === 'triangle') return [move(x, y), line(right, y), line(cx, top), operation('h')];
    if (shape === 'rectangle') return [move(x, y), line(right, y), line(right, top), line(x, top), operation('h')];
    const factor = 0.5522847498307936;
    const ox = width * factor / 2, oy = height * factor / 2;
    return [move(right, cy), numeric([right, cy + oy, cx + ox, top, cx, top], 'c'),
        numeric([cx - ox, top, x, cy + oy, x, cy], 'c'), numeric([x, cy - oy, cx - ox, y, cx, y], 'c'),
        numeric([cx + ox, y, right, cy - oy, right, cy], 'c'), operation('h')];
}

export function vectorProgram(command: VectorShape): Operation[] {
    const { fillColor, strokeColor, strokeWidth } = command;
    return [operation('q'), ...(fillColor ? [numeric(fillColor, 'rg')] : []),
        ...(strokeColor ? [numeric(strokeColor, 'RG'), numeric([strokeWidth!], 'w')] : []),
        ...shapePath(command), operation(fillColor ? strokeColor ? 'B' : 'f' : 'S'), operation('Q')];
}

function streamMarker(value: unknown, key: string): string | undefined {
    return isPdfStream(value) ? pdfNameValue((value as Stream).dict.entries[key]) : undefined;
}

export function isolateVectorPaint(contents: unknown[], resolveValue: (value: unknown) => unknown,
    makeStream: (program: Operation[], metadata?: Record<string, unknown>) => StreamRef) {
    const isOriginal = (source: unknown) => {
        const stream = resolveValue(source);
        return !streamMarker(stream, pdfVectorShapeKey)
            && !(isPdfStream(stream) && (stream as Stream).dict.entries.EchoInkFormPlacement === true);
    };
    const firstOriginal = contents.find(isOriginal);
    if (firstOriginal === undefined) return;
    const lastOriginal = contents.findLast(isOriginal);
    if (streamMarker(resolveValue(firstOriginal), boundaryKey) === 'Start'
        && streamMarker(resolveValue(lastOriginal), boundaryKey) === 'End') return;

    // A Contents array is one program. Restore its initial CTM, clip and stroke before
    // placing independent objects at the end, even when previous state spans streams.
    contents.unshift(makeStream([operation('q')], { [boundaryKey]: pdfName('Start') }));
    contents.push(makeStream([operation('n'), operation('Q')], { [boundaryKey]: pdfName('End') }));
}

export function writePdfPageVectors({ model, entries, commands, nextRef, addObject, addContentStream, resolveValue }: {
    model: PdfDocument;
    entries: Record<string, unknown>;
    commands: readonly VectorShape[];
    nextRef: () => StreamRef;
    addObject: (reference: StreamRef, value: ReturnType<typeof pdfStream>) => void;
    addContentStream: (reference: StreamRef, ast: ContentAst) => void;
    resolveValue: (value: unknown) => unknown;
}): void {
    if (!commands.length) return;
    const resolved = resolveValue(entries.Contents);
    const contents = Array.isArray(resolved) ? [...resolved] : entries.Contents == null ? [] : [entries.Contents];
    const makeStream = (program: Operation[], metadata?: Record<string, unknown>) => {
        const reference = nextRef();
        addObject(reference, pdfStream(Buffer.alloc(0), metadata));
        addContentStream(reference, createPdfAuthoredContentStreamAst(model, reference, program));
        return reference;
    };
    isolateVectorPaint(contents, resolveValue, makeStream);
    for (const command of commands) {
        contents.push(makeStream(vectorProgram(command), { [pdfVectorShapeKey]: pdfName(command.shape) }));
    }
    entries.Contents = contents.length === 1 ? contents[0] : contents;
}

function selectedVectorPath(model: PdfDocument, { pageNumber, target }: VectorSelection) {
    const page = model.getPages()[pageNumber - 1];
    if (!page || !isPdfRef(page.pageRef) || !target) throw new RangeError('PDF vector edit requires a page and path target');
    const raw = page.dict.entries.Contents;
    const resolved = model.resolve(raw);
    const contents: unknown[] = Array.isArray(resolved) ? [...resolved] : [raw];
    const source = { objectNumber: target.streamObjectNumber, generationNumber: target.streamGenerationNumber, kind: 'ref' };
    const matching = contents.filter(entry => samePdfRef(entry, source));
    if (matching.length !== 1) throw new RangeError('PDF vector path does not identify one stream occurrence on the selected page');
    const reference = matching[0] as StreamRef;
    const stream = model.resolve(reference) as Stream;
    if (!isPdfStream(stream) || stream.dict.entries.F !== undefined) throw new TypeError('PDF vector edit requires a local content stream');
    const ast = readPdfDocumentContentStreamAst(model, stream, { ref: reference });
    const { nodes } = ast;
    const { startOperatorIndex: first, operatorIndex: last, start, end } = target;
    const geometry = nodes.slice(first, last);
    const begin = nodes[first];
    const paint = nodes[last];
    if (!Number.isSafeInteger(first) || !Number.isSafeInteger(last) || first < 0 || last <= first
        || !begin || !paint || !['m', 're'].includes(begin.operator) || pathOperators.has(nodes[first - 1]?.operator ?? '')
        || !geometry.every((node: { operator: string; operandError?: string }) => pathOperators.has(node.operator) && !node.operandError)
        || !paintOperators.has(paint.operator) || paint.operandError || begin.sourceSpan.start !== start || paint.sourceSpan.end !== end) {
        throw new RangeError('PDF vector path is stale or does not identify one contiguous painting operation');
    }
    return { page, raw, contents, reference, stream, ast, nodes, first, last, geometry, paint };
}

function replaceVectorPath(model: PdfDocument, path: ReturnType<typeof selectedVectorPath>, nodes: Parameters<typeof replacePdfContentStreamAstNodes>[1]) {
    const { page, raw, reference, ast } = path;
    const pageKey = objectKey(page.pageRef.objectNumber, page.pageRef.generationNumber);
    const owners = new Set([pageKey]);
    if (isPdfRef(raw) && Array.isArray(model.resolve(raw))) {
        const arrayKey = objectKey(raw.objectNumber, raw.generationNumber);
        if ((model.objectReferences.incoming.get(arrayKey) ?? []).every((owner: {fromKey: string}) => owner.fromKey === pageKey)) owners.add(arrayKey);
    }
    const incoming = model.objectReferences.incoming.get(objectKey(reference.objectNumber, reference.generationNumber)) ?? [];
    if (incoming.some((owner: {fromKey: string}) => !owners.has(owner.fromKey))) {
        throw new Error('PDF vector edits require a page-owned stream');
    }
    return { objects: [], contentStreams: [{ ref: reference, ast: replacePdfContentStreamAstNodes(ast, nodes) }] };
}

export function planPdfDeleteVectorPath(model: PdfDocument, command: VectorSelection) {
    const path = selectedVectorPath(model, command);
    return replaceVectorPath(model, path, path.nodes.toSpliced(path.first, path.last - path.first + 1));
}

export function planPdfVectorOutline(model: PdfDocument, command: VectorOutline) {
    if (!isRgb(command.strokeColor)) throw new TypeError('PDF vector outline requires an RGB color');
    validateStrokeWidth(command.strokeWidth);
    const selected = selectedVectorPath(model, command);
    const { nodes, first, last, geometry, paint } = selected;
    const previous = nodes.slice(Math.max(first - 4, 0), first).map((node: { operator: string }) => node.operator).join(' ');
    const earlierSave = nodes[first - 4];
    const laterRestore = nodes[last + 1];
    const reuse = earlierSave && laterRestore && previous === 'q RG w d' && laterRestore.operator === 'Q';
    const converted = paint.operator === 'f*' ? 'B*' : ['f', 'F'].includes(paint.operator) ? 'B' : paint.operator;
    const path: Parameters<typeof replacePdfContentStreamAstNodes>[1][number][] = [];
    let open = false;
    for (const node of geometry) {
        if (converted !== paint.operator && open && ['m', 're'].includes(node.operator)) path.push(operation('h'));
        path.push(node);
        if (['m', 'l', 'c', 'v', 'y'].includes(node.operator)) open = true;
        if (node.operator === 'h' || node.operator === 're') open = false;
    }
    if (converted !== paint.operator && open) path.push(operation('h'));
    const prefix = [operation('q'), numeric(command.strokeColor, 'RG'), numeric([command.strokeWidth], 'w'), operation('d', [[], 0])];
    const begin = reuse ? first - 4 : first;
    const end = reuse ? last + 1 : last;
    const replacement = [...prefix, ...path, { ...paint, operator: converted }, operation('Q')];
    return replaceVectorPath(model, selected, [...nodes.slice(0, begin), ...replacement, ...nodes.slice(end + 1)]);
}

const vectorStateOperators = new Set(['q', 'Q', 'rg', 'RG', 'w', 'd', 'BMC', 'BDC', 'EMC']);

function independentVectorPath(model:PdfDocument,command:VectorSelection) {
    const path=selectedVectorPath(model,command);
    const {stream,nodes}=path;
    const operators: string[] = nodes.map((node: { operator: string }) => node.operator);
    if (!streamMarker(stream, pdfVectorShapeKey) || operators[0] !== 'q' || operators.at(-1) !== 'Q'
        || operators.filter(operator => paintOperators.has(operator)).length !== 1
        || !operators.every(operator => pathOperators.has(operator) || paintOperators.has(operator) || vectorStateOperators.has(operator))) {
        throw new Error('PDF vector stacking requires an independent shape stream');
    }
    let depth = 0;
    for (const [index, operator] of operators.entries()) {
        if (operator === 'q') depth += 1;
        if (operator === 'Q') depth -= 1;
        if (depth < 1 && index !== operators.length - 1) throw new Error('PDF vector stacking requires a balanced shape stream');
    }
    if (depth !== 0) throw new Error('PDF vector stacking requires a balanced shape stream');
    return path;
}

export function planPdfVectorVertices(model:PdfDocument,command:VectorSelection & {points:number[]}) {
    const path=independentVectorPath(model,command);
    const {geometry,nodes,first,last}=path;
    if (!geometry.every((node:{operator:string})=>['m','l','c','h'].includes(node.operator)) || geometry.length>96) {
        throw new TypeError('Only simple isolated PDF paths can edit vertices');
    }
    const {points}=command;
    if (!Array.isArray(points) || !points.every(point=>Number.isFinite(point) && Math.abs(point)<1e10)
        || points.length!==geometry.reduce((total,node)=>total+node.operands.length,0)) {
        throw new TypeError('PDF path edits must preserve the number and type of vertices and control points');
    }
    let offset=0;
    const replacement=geometry.map(node=>{
        const start=offset;
        offset+=node.operands.length;
        return {...node,operands:points.slice(start,offset).map(value=>Number(value.toFixed(6)))};
    });
    return replaceVectorPath(model,path,[...nodes.slice(0,first),...replacement,...nodes.slice(last)]);
}

export function planPdfVectorMove(model:PdfDocument,command:VectorSelection & {dx:number;dy:number}) {
    const {dx,dy}=command;
    if (![dx,dy].every(n=>Number.isFinite(n) && Math.abs(n)<=14400)) throw new RangeError('PDF 图形位移无效。');
    const path=independentVectorPath(model,command);
    const {geometry,nodes,first,last}=path;
    const replacement=geometry.map(node=>({...node,operands:node.operands.map((value,index)=>{
        if (typeof value!=='number') throw new TypeError('PDF 路径包含无效坐标。');
        if (node.operator==='re' && index>=2) return value;
        return Number((value+(index%2 ? dy : dx)).toFixed(6));
    })}));
    return replaceVectorPath(model,path,[...nodes.slice(0,first),...replacement,...nodes.slice(last)]);
}

// Keep page-local groups as references so full rewrites and page copies can remap members.
export function planPdfVectorGroup(model:PdfDocument,command:{kind:string;pageNumber:number;targets:VectorTarget[]}) {
    if (!Array.isArray(command.targets) || command.targets.length<2 || command.targets.length>1000) {
        throw new RangeError('请在同一页选择至少两个独立图形。');
    }
    const paths=command.targets.map(target=>independentVectorPath(model,{pageNumber:command.pageNumber,target}));
    const {page}=paths[0]!;
    const members=paths.map(path=>path.reference);
    const keys=new Set(members.map(ref=>objectKey(ref.objectNumber,ref.generationNumber)));
    if (keys.size!==members.length) throw new RangeError('不能重复组合相同的路径。');
    const existing=page.dict.entries.MokrewShapeGroups ?? [];
    if (!Array.isArray(existing) || !existing.every(group=>Array.isArray(group) && group.every(isPdfRef))) {
        throw new Error('此页的组合结构无法编辑。');
    }
    const included=(entry:StreamRef)=>keys.has(objectKey(entry.objectNumber,entry.generationNumber));
    const affected=existing.filter(group=>group.some(included));
    const groups=existing.filter(group=>!group.some(included));
    if (command.kind==='pdf.groupVectorShapes') {
        if (affected.length) throw new Error('请先取消已有组合。');
        groups.push(members);
    } else if (affected.length!==1 || affected[0].length!==members.length || !affected[0].every(included)) {
        throw new Error('请选择完整的图形组合。');
    }
    const entries={...page.dict.entries};
    if (groups.length) entries.MokrewShapeGroups=groups;
    else delete entries.MokrewShapeGroups;
    return {objects:[{ref:page.pageRef,value:pdfDict(entries)}]};
}

export function planPdfVectorOrder(model: PdfDocument, command: VectorOrder) {
    if (!['front', 'back'].includes(command.order)) throw new TypeError('Unknown PDF vector stacking order');
    const {page,contents,reference}=independentVectorPath(model,command);
    const ordered = contents.filter(entry => !samePdfRef(entry, reference));
    const objects: { ref: StreamRef; value: ReturnType<typeof pdfStream> | ReturnType<typeof pdfDict> }[] = [];
    const contentStreams: { ref: StreamRef; ast: ContentAst }[] = [];
    if (command.order === 'back') ordered.unshift(reference);
    else {
        let objectNumber = maxPdfObjectNumber(model);
        isolateVectorPaint(ordered, entry => model.resolve(entry), (program, metadata) => {
            const ref = pdfRef(++objectNumber);
            objects.push({ ref, value: pdfStream(Buffer.alloc(0), metadata) });
            contentStreams.push({ ref, ast: createPdfAuthoredContentStreamAst(model, ref, program) });
            return ref;
        });
        ordered.push(reference);
    }
    objects.push({ ref: page.pageRef, value: pdfDict({ ...page.dict.entries, Contents: ordered.length === 1 ? ordered[0] : ordered }) });
    return { objects, contentStreams };
}
