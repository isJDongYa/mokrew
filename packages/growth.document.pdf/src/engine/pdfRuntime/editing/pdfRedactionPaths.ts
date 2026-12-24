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
import type { CanvasEnvironment } from '@mokrew/contracts/environment';
import type { PdfRefValue, PdfValue } from '@mokrew/document/pdf/syntax/pdfValues';
import { pdfNameValue } from '@mokrew/document/pdf/syntax/pdfValueAccessors';
import type { PdfRenderOpSnapshot, PdfGraphicsState, PdfMatrix } from '../pdfTypes.js';
import { type Polygon, boxPolygon, normalizedBox, point, overlaps } from './pdfRedactionCoverage.js';

export type RedactionCanvas = Awaited<ReturnType<CanvasEnvironment['context']>>;
type CanvasPath = InstanceType<RedactionCanvas['Path2D']>;
type Point = Polygon[number];
type Region = {regions:Polygon[]};
type Mask<T> = {group:T; shape:Polygon; source:CanvasPath};
type PathNode = {operator:string; operands:readonly PdfValue[]};
type NumericNode = {operator:string; operands:readonly number[]};
export type PathEdit = {source:PdfRefValue; first:number; index:number; replacement:PathNode[]};
type Part<T> = {hits:Set<T>; body:PathNode[]};

const construction:Readonly<Record<string, number>> = { m:2, l:2, c:6, v:4, y:4, h:0, re:4 };
const painting = new Set(['S','s','f','F','f*','B','B*','b','b*']);
const fillColorOperator:Readonly<Record<string,string>> = { G:'g', RG:'rg', K:'k', CS:'cs', SC:'sc', SCN:'scn' };
function op(operator:string, operands?:readonly number[]): NumericNode;
function op(operator:string, operands:readonly PdfValue[]): PathNode;
function op(operator:string, operands:readonly PdfValue[]=[]):PathNode {return {operator,operands}}
const invalidGeometry = () => new Error('The original PDF path or cut geometry could not be verified. No copy was created.');

function inverse([a,b,c,d,x,y]: PdfMatrix) {
    const determinant = a*d-b*c;
    if (!Number.isFinite(determinant) || Math.abs(determinant) < 1e-10) return undefined;
    const transform:PdfMatrix = [d/determinant,-b/determinant,-c/determinant,a/determinant,(c*y-d*x)/determinant,(b*x-a*y)/determinant];
    return transform.every(Number.isFinite) ? transform : undefined;
}

function polygonPath(Path2D: RedactionCanvas['Path2D'], polygon: Polygon) {
    const path = new Path2D();
    const first=polygon[0];
    if (!first) throw invalidGeometry();
    path.moveTo(...first);
    for (const p of polygon.slice(1)) path.lineTo(...p);
    path.closePath();
    return path;
}

function pair(values:readonly number[],offset=0):Point {
    const x=values[offset],y=values[offset+1];
    if (x===undefined || y===undefined) throw invalidGeometry();
    return [x,y];
}
function geometrySource(Path2D: RedactionCanvas['Path2D'], nodes: PathNode[]) {
    const result = new Path2D();
    let current:Point | undefined;
    let start:Point | undefined;
    for (const {operator, operands} of nodes) {
        if (operands.length!==construction[operator] ||
            !operands.every((value):value is number=>typeof value==='number'&&Number.isFinite(value)&&Math.abs(value)<=1e7)) return undefined;
        if (operator==='m') {
            current=start=pair(operands);
            result.moveTo(...current);
        } else if (operator==='re') {
            const [x,y]=pair(operands),[w,h]=pair(operands,2);
            result.moveTo(x,y);
            result.lineTo(x+w,y);
            result.lineTo(x+w,y+h);
            result.lineTo(x,y+h);
            result.closePath();
            current=start=[x,y];
        } else if (!current) return undefined;
        else if (operator==='h') {
            result.closePath();
            current=start;
        } else if (operator==='l') {
            current=pair(operands);
            result.lineTo(...current);
        } else {
            const end=pair(operands,operands.length-2);
            const control1=operator==='v' ? current : pair(operands);
            const control2=operator==='y' ? end : pair(operands,operator==='v'?0:2);
            result.bezierCurveTo(...control1,...control2,...end);
            current=end;
        }
    }
    return result;
}

// Skia exports absolute contours. Convert quadratics to mathematically
// equivalent PDF cubics; an unrecognised output operator aborts the export.
function nativeContours(svg: string) {
    const token = /[A-Za-z]|[+-]?(?:\d+(?:\.\d*)?|\.\d+)(?:[eE][+-]?\d+)?|[\s,]+/gyu;
    const tokens: string[] = [];
    while (token.lastIndex < svg.length) {
        const value = token.exec(svg)?.[0];
        if (!value) throw invalidGeometry();
        if (!/^[\s,]+$/u.test(value)) tokens.push(value);
        if (tokens.length > 150_000) throw invalidGeometry();
    }
    const counts:Readonly<Record<string,number>> = { M:2, L:2, H:1, V:1, C:6, Q:4, Z:0 };
    const nodes: NumericNode[] = [];
    let current:Point|undefined;
    let start:Point|undefined;
    let last:string|undefined;
    for (let index=0; index<tokens.length;) {
        const next = tokens[index];
        if (next===undefined) throw invalidGeometry();
        if (Object.hasOwn(counts,next)) { last = next; index += 1; }
        else if (!last || !Number.isFinite(Number(next))) throw invalidGeometry();
        const count=counts[last];
        if(count===undefined) throw invalidGeometry();
        const values = tokens.slice(index,index+count).map(Number);
        if (values.length !== count || values.some(value => !Number.isFinite(value) || Math.abs(value)>1e7)) throw invalidGeometry();
        index += count;
        if (last === 'M') {
            current = start = pair(values);
            nodes.push(op('m',values));
            last = 'L';
        } else if (!current) throw invalidGeometry();
        else if (last === 'Z') {
            nodes.push(op('h'));
            current = start;
            last = undefined;
        } else if (last === 'L' || last === 'H' || last === 'V') {
            const value=values[0];
            if(value===undefined) throw invalidGeometry();
            current = last === 'L' ? pair(values) : last === 'H' ? [value,current[1]] : [current[0],value];
            nodes.push(op('l',current));
        } else if (last === 'Q') {
            const [x,y]=pair(values),[u,v]=pair(values,2);
            const [a,b] = current;
            nodes.push(op('c',[a+2*(x-a)/3,b+2*(y-b)/3,u+2*(x-u)/3,v+2*(y-v)/3,u,v]));
            current = [u,v];
        } else {
            nodes.push(op('c',values));
            current = pair(values,values.length-2);
        }
    }
    return nodes;
}

function pathOperations(nodes: PathNode[]) {
    return nodes.map(({ operator, operands }) => op(operator, operands.map(value=>{
        if(typeof value!=='number') throw invalidGeometry();
        return Number(value.toFixed(10));
    })));
}

function boundsOf(path: CanvasPath) {
    const bounds = normalizedBox(path.getBounds());
    if (!bounds || bounds.some(value => Math.abs(value)>1e7)) throw invalidGeometry();
    return bounds;
}

function localRectangle(polygon: Polygon) {
    const x = [...new Set(polygon.map(p => p[0]))].sort((a,b) => a-b);
    const y = [...new Set(polygon.map(p => p[1]))].sort((a,b) => a-b);
    if (x.length !== 2 || y.length !== 2 || new Set(polygon.map(p=>p.join(','))).size !== 4) return undefined;
    const [a,c]=pair(x),[b,d]=pair(y);
    return [a,b,c,d];
}

type Bounds=[number, number, number, number];
const nonempty = ([a,b,c,d]: Bounds) => a<c && b<d;

function subtractRect(rect: Bounds, mask: Bounds): Bounds[] {
    const [l,b,r,t] = rect;
    const [a,d,c,u] = [Math.max(l,mask[0]),Math.max(b,mask[1]),Math.min(r,mask[2]),Math.min(t,mask[3])];
    if (!(a<c && d<u)) return [rect];
    const pieces: Bounds[]=[[l,b,a,t],[c,b,r,t],[a,b,c,d],[a,u,c,t]];
    return pieces.filter(nonempty);
}

function rectDifference<T>(candidate: PathNode[], masks: Mask<T>[], paint: string):Part<T> | undefined {
    const raw = candidate[0]?.operator === 're' && candidate[0].operands;
    if (candidate.length !== 1 || !raw || raw.length !== 4 || !raw.every((v):v is number=>typeof v==="number")) return undefined;
    const unit = 1_000_000;
    const grid = (value: number) => {
        if (!Number.isFinite(value) || Math.abs(value)>=1e6) return undefined;
        const integer = Math.round(value*unit);
        return integer/unit === value ? integer : undefined;
    };
    const [x,y,w,h] = raw.map(grid);
    if (x===undefined||y===undefined||w===undefined||h===undefined) return undefined;
    const box = normalizedBox([x,y,x+w,y+h]);
    if(!box) return undefined;
    const close = masks.filter(({ shape }) => {
        const xs = shape.map(p => p[0]);
        const ys = shape.map(p => p[1]);
        return Math.min(...xs) < box[2]/unit && Math.max(...xs) > box[0]/unit
            && Math.min(...ys) < box[3]/unit && Math.max(...ys) > box[1]/unit;
    });
    const rects = close.map(({ shape }) => localRectangle(shape)?.map(grid));
    if (!rects.every((rect):rect is Bounds => rect!==undefined && rect.length===4 && !rect.includes(undefined))) return undefined;
    let remaining = [box];
    const hits = new Set<T>();
    for (const [index, mask] of rects.entries()) {
        const selected=close[index];
        if (!selected) throw invalidGeometry();
        if (subtractRect(box,mask)[0] !== box) hits.add(selected.group);
        remaining = remaining.flatMap(rect => subtractRect(rect,mask));
        if (remaining.length > 4096) throw invalidGeometry();
    }
    const commands = remaining.map(([a,b,c,d]) => op('re',[a,b,c-a,d-b].map(value=>value/unit)));
    return { hits, body:commands.length ? pathOperations([...commands,op(paint)]) : [] };
}

// Expand only the general boolean-operation mask. Its boundary must remain
// outside the stored redaction polygon after float32 operations and PDF encoding.
function paddedPolygon(polygon: Polygon, allowance: number):Polygon {
    const signedArea = polygon.reduce((sum,[x,y],index) => {
        const next=polygon[(index+1)%polygon.length];
        if (!next) throw invalidGeometry();
        const [u,v] = next;
        return sum + x*v-u*y;
    },0);
    if (!Number.isFinite(signedArea) || Math.abs(signedArea) < 1e-10) throw invalidGeometry();
    const sign = Math.sign(signedArea);
    const edges = polygon.map<[number,number,number]>(([x,y],index) => {
        const next=polygon[(index+1)%polygon.length];
        if (!next) throw invalidGeometry();
        const [a,b] = next;
        const dx = a-x, dy = b-y;
        const length = Math.hypot(dx,dy);
        if (length < 1e-8) throw invalidGeometry();
        const nx = sign*dy/length, ny = -sign*dx/length;
        return [nx,ny,nx*x+ny*y+allowance];
    });
    return edges.map(([a,b,h],index) => {
        const prior=edges[(index+edges.length-1)%edges.length];
        if (!prior) throw invalidGeometry();
        const [c,d,k] = prior;
        const determinant = a*d-b*c;
        if (Math.abs(determinant)<1e-6) throw invalidGeometry();
        return [(d*h-b*k)/determinant,(a*k-c*h)/determinant];
    });
}

function visibleIntersection(a: CanvasPath, b: CanvasPath, canvas: RedactionCanvas) {
    const hit = new canvas.Path2D(a).op(b,canvas.PathOp.Intersect);
    if (!hit.toSVGString()) return false;
    return nonempty(boundsOf(hit));
}

function cutPath<T>(path: CanvasPath, candidate: PathNode[] | undefined, masks: Mask<T>[], paint: string, canvas: RedactionCanvas):Part<T> {
    const { Path2D, PathOp, FillType } = canvas;
    if (candidate) {
        const exact = rectDifference(candidate,masks,paint);
        if (exact) return exact;
    }
    const bounds = boundsOf(path);
    if (!nonempty(bounds)) return { hits:new Set<T>(), body:[] };
    const original = path;
    const hits = new Set<T>();
    let remaining = new Path2D(original);
    for (const { group, shape, source } of masks) {
        if (!overlaps(boxPolygon(bounds),shape) || !visibleIntersection(original,source,canvas)) continue;
        hits.add(group);
        const margin = Math.max(4e-6,Math.max(...bounds.map(Math.abs),...shape.flat().map(Math.abs))*4e-7);
        remaining = remaining.op(polygonPath(Path2D,paddedPolygon(shape,margin)),PathOp.Difference);
    }
    if (!hits.size) return { hits, body:[] };
    const svg = remaining.toSVGString();
    if (!svg) return { hits, body:[] };
    const contours = nativeContours(svg);
    const fill = remaining.getFillType();
    if (fill !== FillType.EvenOdd && fill !== FillType.Winding) throw invalidGeometry();
    const replay = geometrySource(Path2D,contours.map(node => ({ ...node, operands:node.operands.map(value => Number(value.toFixed(10))) })));
    if (!replay) throw invalidGeometry();
    replay.setFillType(fill);
    for (const { source } of masks) if (visibleIntersection(replay,source,canvas)) throw invalidGeometry();
    return { hits, body:pathOperations([...contours,op(fill === FillType.EvenOdd ? 'f*' : 'f')]) };
}

function strokeOutline(path: CanvasPath, state: PdfGraphicsState, canvas: RedactionCanvas) {
    if (!Number.isFinite(state.lineWidth) || state.lineWidth<=0 || !Number.isFinite(state.miterLimit) || state.miterLimit<1) return undefined;
    const cap = ({ butt:canvas.StrokeCap.Butt,round:canvas.StrokeCap.Round,square:canvas.StrokeCap.Square })[state.lineCap];
    const join = ({ miter:canvas.StrokeJoin.Miter,round:canvas.StrokeJoin.Round,bevel:canvas.StrokeJoin.Bevel })[state.lineJoin];
    if (cap===undefined || join===undefined) return undefined;
    if (state.dashArray.length) {
        const [on,off=on] = state.dashArray;
        if (on===undefined || off===undefined || state.dashArray.length>2 || !Number.isFinite(on) || on<=0 || !Number.isFinite(off) || off<=0 || !Number.isFinite(state.dashPhase)) return undefined;
        const period = on+off;
        path = path.dash(on,off,((state.dashPhase%period)+period)%period);
    }
    return path.stroke({ width:state.lineWidth,cap,join,miterLimit:state.miterLimit });
}

export function createPdfPathRedactionPlanner<T extends Region>(groups: T[], engine: RedactionCanvas | undefined) {
    if (!engine?.Path2D) return undefined;
    const canvas=engine;
    if (groups.reduce((count,group) => count+group.regions.length,0)>4096) throw invalidGeometry();
    let segments: PathNode[] = [];
    let ranges: Omit<PathEdit,'replacement'>[] = [];
    let clipping: 'W'|'W*'|undefined;
    let candidate = false;
    let strokeColor: PathNode[] | undefined = [op('g',[0])];
    const colorStack: (PathNode[] | undefined)[] = [];
    let pending: ReturnType<typeof plan>;
    const verifiedPaints = new Set<PdfRenderOpSnapshot>();
    function reset() { segments = []; ranges = []; clipping = undefined; candidate = false; }
    function append(node: PathNode, source: PdfRefValue | undefined, index: number) {
        if (!candidate || !source) return false;
        const previous = ranges.at(-1);
        if (previous?.source === source) {
            if (previous.index+1 !== index) return false;
            previous.index = index;
        } else {
            if (previous && (index !== 0 || ranges.some(range => range.source === source))) return false;
            ranges.push({ source,first:index,index });
        }
        return true;
    }
    function plan(opName: string, state: PdfGraphicsState) {
        const inv = inverse(state.ctm);
        if (!inv || segments.length>4000) return undefined;
        const paintPath = geometrySource(canvas.Path2D,segments);
        if (!paintPath) return undefined;
        const masks = groups.flatMap(group => group.regions.map(region => {
            const shape = region.map(p => point(inv,p));
            if (shape.some(p => p.some(value => Math.abs(value)>1e7))) throw invalidGeometry();
            return { group,shape,source:polygonPath(canvas.Path2D,shape) };
        }));
        const fills = opName.toLowerCase() !== 's';
        const strokes = ['S','s','B','B*','b','b*'].includes(opName);
        if (['s','b','b*'].includes(opName)) paintPath.closePath();
        const parts:Part<T>[] = [];
        if (fills) {
            const rule = opName.endsWith('*') ? 'f*' : 'f';
            if (rule === 'f*') paintPath.setFillType(canvas.FillType.EvenOdd);
            parts.push(cutPath(paintPath, strokes ? undefined : segments, masks, rule, canvas));
        }
        if (strokes) {
            const outline = strokeOutline(new canvas.Path2D(paintPath),state,canvas);
            if (!outline || !strokeColor) return undefined;
            parts.push(cutPath(outline,undefined,masks,'f',canvas));
        }
        const hits = new Set(parts.flatMap(part => [...part.hits]));
        if (!hits.size) return { hits, edits:[] };
        // The combined operators still paint both components in PDF's fill-then-stroke order.
        if (parts.length === 2) {
            const [fill,stroke] = parts;
            if (!fill || !stroke) throw invalidGeometry();
            if (!fill.hits.size) fill.body = pathOperations([...segments,op(opName.endsWith('*') ? 'f*' : 'f')]);
            if (!stroke.hits.size) stroke.body = pathOperations([...segments,op(opName === 'b' || opName === 'b*' ? 's' : 'S')]);
        }
        const stroke = strokes ? parts.at(-1) : undefined;
        if (stroke?.hits.size && stroke.body.length) {
            if (!strokeColor) throw invalidGeometry();
            stroke.body = [op('q'), ...strokeColor, ...stroke.body, op('Q')];
        }
        if (clipping) {
            const clipPath = geometrySource(canvas.Path2D,segments);
            if (!clipPath) throw invalidGeometry();
            const rule = clipping === 'W*' ? 'f*' : 'f';
            if (rule === 'f*') clipPath.setFillType(canvas.FillType.EvenOdd);
            const clip = cutPath(clipPath,segments,masks,rule,canvas);
            const body = !clip.hits.size ? pathOperations([...segments,op(clipping),op('n')])
                : clip.body.length ? [...clip.body.slice(0, -1), op(clip.body.at(-1)?.operator === 'f*' ? 'W*' : 'W'), op('n')]
                    : [op('re', [0,0,0,0]), op('W'), op('n')];
            parts.push({ body, hits:new Set<T>() });
        }
        const replacement = parts.flatMap(part => part.body);
        const edits = ranges.map(({ source,first,index },i) => ({
            source, first, index, replacement: i === ranges.length-1 ? replacement : [],
        }));
        return { hits, edits };
    }
    return {
        observe(node: PathNode, source: PdfRefValue | undefined, index: number, state: PdfGraphicsState, pathState: {pathOpen:boolean}) {
            pending = undefined;
            const { operator, operands } = node;
            if (operator === 'q') colorStack.push(strokeColor);
            else if (operator === 'Q') strokeColor = colorStack.pop() ?? [op('g',[0])];
            else if (fillColorOperator[operator]!==undefined) {
                const translated = op(fillColorOperator[operator],operands);
                if (operator === 'CS') strokeColor = pdfNameValue(operands[0]) === 'Pattern' ? undefined : [translated];
                else if (operator === 'SC' || operator === 'SCN') {
                    if (strokeColor && operands.every(Number.isFinite)) strokeColor = [...strokeColor.slice(0,1),translated];
                    else strokeColor = undefined;
                } else strokeColor = [translated];
            }
            if (Object.hasOwn(construction,operator)) {
                if (!pathState.pathOpen && (operator==='m' || operator==='re')) {
                    reset();
                    candidate = true;
                }
                candidate = !clipping && append(node,source,index);
                if (candidate) segments.push(node);
            } else if (operator === 'W' || operator === 'W*') {
                candidate = !clipping && !operands.length && append(node,source,index);
                clipping = operator;
            } else if (painting.has(operator) || operator === 'n') {
                if (operator !== 'n' && !operands.length && append(node,source,index)) {
                    pending = plan(operator,state);
                }
                reset();
            } else if (pathState.pathOpen) candidate = false;
            return pending;
        },
        markPaint(renderOperation: PdfRenderOpSnapshot) {
            if (pending) verifiedPaints.add(renderOperation);
        },
        verifiedPaints,
    };
}
