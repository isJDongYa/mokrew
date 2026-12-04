import { parsePdfContentStreamAst, serializePdfContentStreamAstToBuffer } from '../content/pdfContentStream.js';
import { pdfVectorShapeKey } from '../content/pdfPathHitGeometry.js';
import { decodePdfStream } from '../content/pdfStreamContexts.js';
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
type Stream = ReturnType<typeof pdfStream>;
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

const number = (value: number) => String(Number(value.toFixed(6)));
const format = (values: readonly number[], operator: string) => values.map(number).join(' ') + ' ' + operator;

function shapePath({ shape, x, y, width, height }: VectorShape): string[] {
    const right = x + width, top = y + height, cx = x + width / 2, cy = y + height / 2;
    const move = (px: number, py: number) => format([px, py], 'm');
    const line = (px: number, py: number) => format([px, py], 'l');
    if (shape === 'line') return [move(x, y), line(right, top)];
    if (shape === 'triangle') return [move(x, y), line(right, y), line(cx, top), 'h'];
    if (shape === 'rectangle') return [move(x, y), line(right, y), line(right, top), line(x, top), 'h'];
    const factor = 0.5522847498307936;
    const ox = width * factor / 2, oy = height * factor / 2;
    return [move(right, cy), format([right, cy + oy, cx + ox, top, cx, top], 'c'),
        format([cx - ox, top, x, cy + oy, x, cy], 'c'), format([x, cy - oy, cx - ox, y, cx, y], 'c'),
        format([cx + ox, y, right, cy - oy, right, cy], 'c'), 'h'];
}

export function vectorProgram(command: VectorShape): string[] {
    const { fillColor, strokeColor, strokeWidth } = command;
    return ['q', ...(fillColor ? [format(fillColor, 'rg')] : []),
        ...(strokeColor ? [format(strokeColor, 'RG'), format([strokeWidth!], 'w')] : []),
        ...shapePath(command), fillColor ? strokeColor ? 'B' : 'f' : 'S', 'Q'];
}

function streamMarker(value: unknown, key: string): string | undefined {
    return isPdfStream(value) ? pdfNameValue((value as Stream).dict.entries[key]) : undefined;
}

export function isolateVectorPaint(contents: unknown[], resolveValue: (value: unknown) => unknown,
    makeStream: (program: string[], metadata?: Record<string, unknown>) => StreamRef) {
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
    contents.unshift(makeStream(['q'], { [boundaryKey]: pdfName('Start') }));
    contents.push(makeStream(['n', 'Q'], { [boundaryKey]: pdfName('End') }));
}

export function writePdfPageVectors({ entries, commands, nextRef, addObject, resolveValue }: {
    entries: Record<string, unknown>;
    commands: readonly VectorShape[];
    nextRef: () => StreamRef;
    addObject: (reference: StreamRef, value: ReturnType<typeof pdfStream>) => void;
    resolveValue: (value: unknown) => unknown;
}): void {
    if (!commands.length) return;
    const resolved = resolveValue(entries.Contents);
    const contents = Array.isArray(resolved) ? [...resolved] : entries.Contents == null ? [] : [entries.Contents];
    const makeStream = (program: string[], metadata?: Record<string, unknown>) => {
        const reference = nextRef();
        addObject(reference, pdfStream(Buffer.from(program.join('\n') + '\n', 'ascii'), metadata));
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
    const bytes: Buffer = decodePdfStream(stream);
    const nodes = parsePdfContentStreamAst(bytes).nodes;
    const { startOperatorIndex: first, operatorIndex: last, start, end } = target;
    const geometry = nodes.slice(first, last);
    const begin = nodes[first];
    const paint = nodes[last];
    if (!Number.isSafeInteger(first) || !Number.isSafeInteger(last) || first < 0 || last <= first
        || !begin || !paint || !['m', 're'].includes(begin.operator) || pathOperators.has(nodes[first - 1]?.operator)
        || !geometry.every((node: { operator: string; operandError?: string }) => pathOperators.has(node.operator) && !node.operandError)
        || !paintOperators.has(paint.operator) || paint.operandError || begin.sourceSpan.start !== start || paint.sourceSpan.end !== end) {
        throw new RangeError('PDF vector path is stale or does not identify one contiguous painting operation');
    }
    return { page, raw, contents, reference, stream, bytes, nodes, first, last, start, end, geometry, paint };
}

function replaceVectorPath(model: PdfDocument, path: ReturnType<typeof selectedVectorPath>, replacement: Buffer) {
    const { page, raw, reference, stream } = path;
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
    const { Length, Filter, DecodeParms, ...entries } = stream.dict.entries;
    return { objects: [{ ref: reference, value: pdfStream(replacement, entries) }] };
}

export function planPdfDeleteVectorPath(model: PdfDocument, command: VectorSelection) {
    const path = selectedVectorPath(model, command);
    return replaceVectorPath(model, path, Buffer.concat([path.bytes.subarray(0, path.start), Buffer.from('\n'), path.bytes.subarray(path.end)]));
}

export function planPdfVectorOutline(model: PdfDocument, command: VectorOutline) {
    if (!isRgb(command.strokeColor)) throw new TypeError('PDF vector outline requires an RGB color');
    validateStrokeWidth(command.strokeWidth);
    const selected = selectedVectorPath(model, command);
    const { bytes, nodes, first, last, start, end, geometry, paint } = selected;
    const previous = nodes.slice(Math.max(first - 4, 0), first).map((node: { operator: string }) => node.operator).join(' ');
    const earlierSave = nodes[first - 4];
    const laterRestore = nodes[last + 1];
    const reuse = earlierSave && laterRestore && previous === 'q RG w d' && laterRestore.operator === 'Q';
    const converted = paint.operator === 'f*' ? 'B*' : ['f', 'F'].includes(paint.operator) ? 'B' : paint.operator;
    const operator = (name: string) => ({ operator: name, operands: [] });
    const path = [];
    let open = false;
    for (const node of geometry) {
        if (converted !== paint.operator && open && ['m', 're'].includes(node.operator)) path.push(operator('h'));
        path.push(node);
        if (['m', 'l', 'c', 'v', 'y'].includes(node.operator)) open = true;
        if (node.operator === 'h' || node.operator === 're') open = false;
    }
    if (converted !== paint.operator && open) path.push(operator('h'));
    const prefix = Buffer.from(['q', format(command.strokeColor, 'RG'), format([command.strokeWidth], 'w'), '[] 0 d', ''].join('\n'), 'ascii');
    const body = serializePdfContentStreamAstToBuffer({ nodes: [...path, operator(converted)] });
    const replacement = Buffer.concat([
        bytes.subarray(0, reuse ? earlierSave.sourceSpan.start : start), prefix, body, Buffer.from('\nQ\n','ascii'),
        bytes.subarray(reuse ? laterRestore.sourceSpan.end : end),
    ]);
    return replaceVectorPath(model, selected, replacement);
}

const vectorStateOperators = new Set(['q', 'Q', 'rg', 'RG', 'w', 'd', 'BMC', 'BDC', 'EMC']);

export function planPdfVectorOrder(model: PdfDocument, command: VectorOrder) {
    if (!['front', 'back'].includes(command.order)) throw new TypeError('Unknown PDF vector stacking order');
    const { page, contents, stream, reference, nodes } = selectedVectorPath(model, command);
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
    const ordered = contents.filter(entry => !samePdfRef(entry, reference));
    const objects: { ref: StreamRef; value: Stream | ReturnType<typeof pdfDict> }[] = [];
    if (command.order === 'back') ordered.unshift(reference);
    else {
        let objectNumber = maxPdfObjectNumber(model);
        isolateVectorPaint(ordered, entry => model.resolve(entry), (program, metadata) => {
            const ref = pdfRef(++objectNumber);
            objects.push({ ref, value: pdfStream(Buffer.from(program.join('\n') + '\n', 'ascii'), metadata) });
            return ref;
        });
        ordered.push(reference);
    }
    objects.push({ ref: page.pageRef, value: pdfDict({ ...page.dict.entries, Contents: ordered.length === 1 ? ordered[0] : ordered }) });
    return { objects };
}
