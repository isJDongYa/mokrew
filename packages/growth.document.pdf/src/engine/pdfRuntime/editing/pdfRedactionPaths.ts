import { boxPolygon, normalizedBox, point, overlaps } from './pdfRedactionCoverage.js';

const construction = { m:2, l:2, c:6, v:4, y:4, h:0, re:4 };
const painting = new Set(['S','s','f','F','f*','B','B*','b','b*']);
const fillColorOperator = { G:'g', RG:'rg', K:'k', CS:'cs', SC:'sc', SCN:'scn' };
const op = (operator: string, operands: any[] = []) => ({ operator, operands });
const invalidGeometry = () => new Error('The original PDF path or cut geometry could not be verified. No copy was created.');

function inverse([a,b,c,d,x,y]: any[]) {
    const determinant = a*d-b*c;
    if (!Number.isFinite(determinant) || Math.abs(determinant) < 1e-10) return undefined;
    const transform = [d/determinant,-b/determinant,-c/determinant,a/determinant,(c*y-d*x)/determinant,(b*x-a*y)/determinant];
    return transform.every(Number.isFinite) ? transform : undefined;
}

function polygonPath(Path2D: any, polygon: number[][]) {
    const path = new Path2D();
    path.moveTo(...polygon[0]!);
    for (const p of polygon.slice(1)) path.lineTo(...p);
    path.closePath();
    return path;
}

function geometrySource(Path2D: any, nodes: any[]) {
    const result = new Path2D();
    let current;
    let start;
    for (const { operator, operands } of nodes) {
        if (operands.length !== construction[operator as keyof typeof construction] || operands.some((value: any) => !Number.isFinite(value) || Math.abs(value)>1e7)) return undefined;
        if (operator === 'm') {
            result.moveTo(...operands);
            current = start = operands;
        } else if (operator === 're') {
            const [x,y,w,h] = operands;
            const [a,b,c,d] = [[x,y],[x+w,y],[x+w,y+h],[x,y+h]];
            result.moveTo(...a);
            result.lineTo(...b);
            result.lineTo(...c);
            result.lineTo(...d);
            result.closePath();
            current = start = a;
        } else if (!current) return undefined;
        else if (operator === 'h') {
            result.closePath();
            current = start;
        } else if (operator === 'l') {
            result.lineTo(...operands);
            current = operands;
        } else {
            const end = operands.slice(-2);
            const controls = operator === 'v' ? [...current,...operands] : operator === 'y' ? [...operands,...end] : operands;
            result.bezierCurveTo(...controls);
            current = end;
        }
    }
    return result;
}

// Skia exports absolute contours. Convert quadratics to mathematically
// equivalent PDF cubics; an unrecognised output operator aborts the export.
function nativeContours(svg: any) {
    const token = /[A-Za-z]|[+-]?(?:\d+(?:\.\d*)?|\.\d+)(?:[eE][+-]?\d+)?|[\s,]+/gyu;
    const tokens = [];
    while (token.lastIndex < svg.length) {
        const value = token.exec(svg)?.[0];
        if (!value) throw invalidGeometry();
        if (!/^[\s,]+$/u.test(value)) tokens.push(value);
        if (tokens.length > 150_000) throw invalidGeometry();
    }
    const counts = { M:2, L:2, H:1, V:1, C:6, Q:4, Z:0 };
    const nodes = [];
    let current;
    let start;
    let last;
    for (let index=0; index<tokens.length;) {
        const next = tokens[index]!;
        if (Object.hasOwn(counts,next)) { last = next; index += 1; }
        else if (!last || !Number.isFinite(Number(next))) throw invalidGeometry();
        const values = tokens.slice(index,index+counts[last as keyof typeof counts]).map(Number);
        if (values.length !== counts[last as keyof typeof counts] || values.some(value => !Number.isFinite(value) || Math.abs(value)>1e7)) throw invalidGeometry();
        index += counts[last as keyof typeof counts];
        if (last === 'M') {
            current = start = values;
            nodes.push(op('m',values));
            last = 'L';
        } else if (!current) throw invalidGeometry();
        else if (last === 'Z') {
            nodes.push(op('h'));
            current = start;
            last = undefined;
        } else if (last === 'L' || last === 'H' || last === 'V') {
            current = last === 'L' ? values : last === 'H' ? [values[0],current[1]] : [current[0],values[0]];
            nodes.push(op('l',current));
        } else if (last === 'Q') {
            const [x,y,u,v] = (values) as [number, number, number, number];
            const [a,b] = (current) as [number, number];
            nodes.push(op('c',[a+2*(x-a)/3,b+2*(y-b)/3,u+2*(x-u)/3,v+2*(y-v)/3,u,v]));
            current = [u,v];
        } else {
            nodes.push(op('c',values));
            current = values.slice(-2);
        }
    }
    return nodes;
}

function pathOperations(nodes: any[]) {
    return nodes.map(({ operator, operands }) => op(operator, operands.map((value: number) => Number(value.toFixed(10)))));
}

function boundsOf(path: Record<string, any>) {
    const bounds = normalizedBox(path.getBounds());
    if (!bounds || bounds.some(value => Math.abs(value)>1e7)) throw invalidGeometry();
    return bounds;
}

function localRectangle(polygon: any[]) {
    const x = [...new Set(polygon.map(p => p[0]))].sort((a,b) => a-b);
    const y = [...new Set(polygon.map(p => p[1]))].sort((a,b) => a-b);
    if (x.length !== 2 || y.length !== 2 || new Set(polygon.map(p=>p.join(','))).size !== 4) return undefined;
    return [x[0],y[0],x[1],y[1]];
}

const nonempty = ([a,b,c,d]: any[]) => a<c && b<d;

function subtractRect(rect: number[] | undefined, mask: Record<string, any>) {
    const [l,b,r,t] = rect as [number, number, number, number];
    const [a,d,c,u] = [Math.max(l,mask[0]),Math.max(b,mask[1]),Math.min(r,mask[2]),Math.min(t,mask[3])];
    if (!(a<c && d<u)) return [rect];
    return [[l,b,a,t],[c,b,r,t],[a,b,c,d],[a,u,c,t]].filter(nonempty);
}

function rectDifference(candidate: any, masks: any[], paint: any) {
    const raw = candidate[0]?.operator === 're' && candidate[0].operands;
    if (candidate.length !== 1 || !raw || raw.length !== 4) return undefined;
    const unit = 1_000_000;
    const grid = (value: number) => {
        if (!Number.isFinite(value) || Math.abs(value)>=1e6) return undefined;
        const integer = Math.round(value*unit);
        return integer/unit === value ? integer : undefined;
    };
    const [x,y,w,h] = raw.map(grid);
    if ([x,y,w,h].includes(undefined)) return undefined;
    const box = normalizedBox([x,y,x+w,y+h]);
    const close = masks.filter(({ shape }) => {
        const xs = shape.map((p: any) => p[0]);
        const ys = shape.map((p: any) => p[1]);
        return Math.min(...xs) < box![2]!/unit && Math.max(...xs) > box![0]!/unit
            && Math.min(...ys) < box![3]!/unit && Math.max(...ys) > box![1]!/unit;
    });
    const rects = close.map(({ shape }) => localRectangle(shape)?.map(grid));
    if (rects.some(rect => !rect || rect.includes(undefined))) return undefined;
    let remaining = [box];
    const hits = new Set();
    for (const [index, mask] of rects.entries()) {
        if (subtractRect(box,mask!)[0] !== box) hits.add(close[index].group);
        remaining = remaining.flatMap(rect => subtractRect(rect,mask!));
        if (remaining.length > 4096) throw invalidGeometry();
    }
    const commands = (remaining as [number, number, number, number][]).map(([a,b,c,d]) => op('re',[a,b,c-a,d-b].map(value=>value/unit)));
    return { hits, body:commands.length ? pathOperations([...commands,op(paint)]) : [] };
}

// Expand only the general boolean-operation mask. Its boundary must remain
// outside the stored redaction polygon after float32 operations and PDF encoding.
function paddedPolygon(polygon: any[], allowance: number) {
    const signedArea = polygon.reduce((sum,[x,y],index) => {
        const [u,v] = polygon[(index+1)%polygon.length];
        return sum + x*v-u*y;
    },0);
    if (!Number.isFinite(signedArea) || Math.abs(signedArea) < 1e-10) throw invalidGeometry();
    const sign = Math.sign(signedArea);
    const edges = polygon.map(([x,y],index) => {
        const [a,b] = polygon[(index+1)%polygon.length];
        const dx = a-x, dy = b-y;
        const length = Math.hypot(dx,dy);
        if (length < 1e-8) throw invalidGeometry();
        const nx = sign*dy/length, ny = -sign*dx/length;
        return [nx,ny,nx*x+ny*y+allowance];
    });
    return edges.map(([a,b,h],index) => {
        const [c,d,k] = edges[(index+edges.length-1)%edges.length] as [number, number, number];
        const determinant = a!*d-b!*c;
        if (Math.abs(determinant)<1e-6) throw invalidGeometry();
        return [(d*h!-b!*k)/determinant,(a!*k-c*h!)/determinant];
    });
}

function visibleIntersection(a: any, b: any, canvas: Record<string, any>) {
    const hit = new canvas.Path2D(a).op(b,canvas.PathOp.Intersect);
    if (!hit.toSVGString()) return false;
    return nonempty(boundsOf(hit));
}

function cutPath(path: Record<string, any>, candidate: any, masks: any[], paint: string, canvas: any) {
    const { Path2D, PathOp, FillType } = canvas;
    if (candidate) {
        const exact = rectDifference(candidate,masks,paint);
        if (exact) return exact;
    }
    const bounds = boundsOf(path);
    if (!nonempty(bounds)) return { hits:new Set(), body:[] };
    const original = path;
    const hits = new Set();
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

function strokeOutline(path: Record<string, any>, state: Record<string, any>, canvas: Record<string, any>) {
    if (!Number.isFinite(state.lineWidth) || state.lineWidth<=0 || !Number.isFinite(state.miterLimit) || state.miterLimit<1) return undefined;
    const cap = ({ butt:canvas.StrokeCap.Butt,round:canvas.StrokeCap.Round,square:canvas.StrokeCap.Square } as Record<string, any>)[state.lineCap];
    const join = ({ miter:canvas.StrokeJoin.Miter,round:canvas.StrokeJoin.Round,bevel:canvas.StrokeJoin.Bevel } as Record<string, any>)[state.lineJoin];
    if (cap===undefined || join===undefined) return undefined;
    if (state.dashArray.length) {
        const [on,off=on] = state.dashArray;
        if (state.dashArray.length>2 || !Number.isFinite(on) || on<=0 || !Number.isFinite(off) || off<=0 || !Number.isFinite(state.dashPhase)) return undefined;
        const period = on+off;
        path = path.dash(on,off,((state.dashPhase%period)+period)%period);
    }
    return path.stroke({ width:state.lineWidth,cap,join,miterLimit:state.miterLimit });
}

export function createPdfPathRedactionPlanner(groups: any[], canvas: Record<string, any>) {
    if (!canvas?.Path2D) return undefined;
    if (groups.reduce((count,group) => count+group.regions.length,0)>4096) throw invalidGeometry();
    let segments: any[] = [];
    let ranges: any[] = [];
    let clipping: any;
    let candidate = false;
    let strokeColor: ReturnType<typeof op>[] | undefined = [op('g',[0])];
    const colorStack: any[] = [];
    let pending: any;
    const verifiedPaints = new Set();
    function reset() { segments = []; ranges = []; clipping = undefined; candidate = false; }
    function append(node: Record<string, any>, source: Record<string, any>, index: number) {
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
    function plan(opName: string, state: Record<string, any>) {
        const inv = inverse(state.ctm);
        if (!inv || segments.length>4000) return undefined;
        const paintPath = geometrySource(canvas.Path2D,segments);
        if (!paintPath) return undefined;
        const masks = groups.flatMap(group => group.regions.map((region: any[]) => {
            const shape = region.map((p: any) => point(inv,p));
            if (shape.some((p: any[]) => p.some((value: any) => Math.abs(value)>1e7))) throw invalidGeometry();
            return { group,shape,source:polygonPath(canvas.Path2D,shape) };
        }));
        const fills = opName.toLowerCase() !== 's';
        const strokes = ['S','s','B','B*','b','b*'].includes(opName);
        if (['s','b','b*'].includes(opName)) paintPath.closePath();
        const parts = [];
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
        if (!hits.size) return { hits };
        // The combined operators still paint both components in PDF's fill-then-stroke order.
        if (parts.length === 2) {
            const [fill,stroke] = parts;
            if (!fill!.hits.size) fill!.body = pathOperations([...segments,op(opName.endsWith('*') ? 'f*' : 'f')]);
            if (!stroke!.hits.size) stroke!.body = pathOperations([...segments,op(opName === 'b' || opName === 'b*' ? 's' : 'S')]);
        }
        const stroke = strokes ? parts.at(-1) : undefined;
        if (stroke?.hits.size && stroke.body.length) stroke.body = [op('q'), ...strokeColor!, ...stroke.body, op('Q')];
        if (clipping) {
            const clipPath = geometrySource(canvas.Path2D,segments);
            const rule = clipping === 'W*' ? 'f*' : 'f';
            if (rule === 'f*') clipPath.setFillType(canvas.FillType.EvenOdd);
            const clip = cutPath(clipPath,segments,masks,rule,canvas);
            const body = !clip.hits.size ? pathOperations([...segments,op(clipping),op('n')])
                : clip.body.length ? [...clip.body.slice(0, -1), op(clip.body.at(-1)!.operator === 'f*' ? 'W*' : 'W'), op('n')]
                    : [op('re', [0,0,0,0]), op('W'), op('n')];
            parts.push({ body });
        }
        const replacement = parts.flatMap(part => part.body);
        const edits = ranges.map(({ source,first,index },i) => ({
            source, first, index, replacement: i === ranges.length-1 ? replacement : [],
        }));
        return { hits, edits };
    }
    return {
        observe(node: Record<string, any>, source: Record<string, any>, index: number, state: Record<string, any>, pathState: Record<string, any>) {
            pending = undefined;
            const { operator, operands } = node;
            if (operator === 'q') colorStack.push(strokeColor);
            else if (operator === 'Q') strokeColor = colorStack.pop() ?? [op('g',[0])];
            else if (Object.hasOwn(fillColorOperator,operator)) {
                const translated = op(fillColorOperator[operator as keyof typeof fillColorOperator],operands);
                if (operator === 'CS') strokeColor = (operands[0]?.value === 'Pattern' ? undefined : [translated])!;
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
        markPaint(renderOperation: any) {
            if (pending) verifiedPaints.add(renderOperation);
        },
        verifiedPaints,
    };
}
