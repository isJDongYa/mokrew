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
import { pdfBoxCoordinates } from '@mokrew/document/pdf/document/pdfPageTree';
import type { PdfMatrix, PdfRenderOpSnapshot } from '../pdfTypes.js';
import { multiplyPdfMatrix } from '../geometry/pdfGeometry.js';

type Point = [number, number];
export type Polygon = Point[];

export const identity: PdfMatrix = [1, 0, 0, 1, 0, 0];

export function point(matrix: readonly number[], pair: readonly number[]): Point {
    const [a,b,c,d,e,f] = matrix, [x,y] = pair;
    if (a===undefined || b===undefined || c===undefined || d===undefined || e===undefined || f===undefined ||
        x===undefined || y===undefined) throw new Error('PDF redaction encountered invalid geometry');
    if (![a, b, c, d, e, f, x, y].every(Number.isFinite)) throw new Error('PDF redaction encountered invalid geometry');
    const coordinates: Point = [a*x+c*y+e, b*x+d*y+f];
    if (!coordinates.every(Number.isFinite)) throw new Error('PDF redaction encountered invalid geometry');
    return coordinates;
}

export function boxPolygon(box: readonly number[]): Polygon {
    const [left,bottom,right,top]=pdfBoxCoordinates(box);
    return [[left,bottom], [right,bottom], [right,top], [left,top]];
}

export function normalizedBox(value: import('@mokrew/document/pdf/syntax/pdfValues').PdfValue | undefined): [number, number, number, number] | undefined {
    if (!Array.isArray(value) || value.length !== 4 || !value.every((x): x is number=>typeof x==='number' && Number.isFinite(x))) return undefined;
    const [x,y,u,v] = pdfBoxCoordinates(value);
    return [Math.min(x,u), Math.min(y,v), Math.max(x,u), Math.max(y,v)];
}

function hullBounds(points: Polygon, inset = 0) {
    const bounds: [number,number,number,number] = [Infinity, Infinity, -Infinity, -Infinity];
    for (const [x,y] of points) {
        bounds[0] = Math.min(bounds[0],x-inset);
        bounds[1] = Math.min(bounds[1],y-inset);
        bounds[2] = Math.max(bounds[2],x+inset);
        bounds[3] = Math.max(bounds[3],y+inset);
    }
    return bounds;
}

function edgeTest(polygon: Polygon, test: (axis: (point: [number, number]) => number) => boolean) {
    return polygon.every(([a,b], index) => {
        const next = polygon[(index+1)%polygon.length];
        if (!next) throw new Error('Incomplete PDF redaction polygon');
        const [x,y] = next;
        const dx = x-a, dy = y-b;
        return Math.abs(dx)+Math.abs(dy) < 1e-10 || test(([u,v]) => (u-a)*dy - (v-b)*dx);
    });
}

export function overlaps(a: Polygon, b: Polygon) {
    const separated = (shape: Polygon, other: Polygon) => !edgeTest(shape, axis => {
        const values = shape.map(axis);
        const opposite = other.map(axis);
        return Math.max(...values) > Math.min(...opposite) + 1e-8 && Math.max(...opposite) > Math.min(...values) + 1e-8;
    });
    return !separated(a,b) && !separated(b,a);
}

export function covers(region: Polygon, polygon: Polygon) {
    const [x,y] = region.reduce<Point>(([a,b],[u,v]) => [a+u/region.length,b+v/region.length], [0,0]);
    return edgeTest(region, axis => {
        const direction = Math.sign(axis([x,y]));
        return polygon.every(p => axis(p)*direction >= -1e-7);
    });
}

function pathCoordinates(op: PdfRenderOpSnapshot): Polygon {
    if (op.type === 'moveTo' || op.type === 'lineTo') return [[op.x,op.y]];
    if (op.type === 'curveTo') return [[op.x1,op.y1],[op.x2,op.y2],[op.x3,op.y3]];
    if (op.type === 'rectangle') return boxPolygon([op.x,op.y,op.x+op.width,op.y+op.height]);
    return [];
}

export function outlinePolygon(path: readonly PdfRenderOpSnapshot[], transform: PdfMatrix) {
    return boxPolygon(hullBounds(path.flatMap(pathCoordinates))).map(coordinate => point(transform, coordinate));
}

export function strokePadding(ctm: number[], width: number, limit: number) {
    const [a,b,c,d] = pdfBoxCoordinates(ctm);
    return Math.max(.5, Math.abs(width)/2) * Math.max(2, limit) * Math.hypot(a,b,c,d);
}

export function expandedPolygon(polygon: Polygon, radius: number) {
    return boxPolygon(hullBounds(polygon, radius));
}

export function assertNonTextDisjoint(ops: PdfRenderOpSnapshot[], regions: Polygon[], verifiedPaints: ReadonlySet<PdfRenderOpSnapshot>) {
    let state = { ctm:identity, width:1, limit:10 };
    let path: Polygon = [];
    let pathScale = 1;
    const stack: (typeof state)[] = [];
    const assertClear = (outline: Polygon) => {
        if (regions.some(region => overlaps(region, outline))) throw new Error('This redaction mark intersects a graphic or image. No copy was created.');
    };
    for (const op of ops) {
        const { type } = op;
        if (type === 'save') stack.push(state);
        else if (type === 'restore') {
            const saved=stack.pop();
            if (!saved) throw new Error('Unbalanced PDF graphics state');
            state=saved;
        } else if (type === 'transform') state = { ...state, ctm:multiplyPdfMatrix(state.ctm,op.matrix) };
        else if (type === 'setLineWidth') state = { ...state, width:op.width };
        else if (type === 'setMiterLimit') state = { ...state, limit:op.limit };
        else if (type === 'beginPath' || type === 'endPath') {
            path = [];
            pathScale = 1;
        } else if (type === 'stroke' || type === 'fill' || type === 'fillStroke') {
            const padding = type === 'fill' ? 0 : Math.max(pathScale * Math.max(.5, Math.abs(state.width)/2) * Math.max(2,state.limit),
                strokePadding(state.ctm,state.width,state.limit));
            if (path.length && !verifiedPaints?.has(op)) assertClear(expandedPolygon(path, padding));
            path = [];
            pathScale = 1;
        } else if (type === 'drawImage' || type === 'drawInlineImage' || type === 'drawImageMask') {
            if (!verifiedPaints?.has(op)) assertClear(boxPolygon([0,0,1,1]).map(p => point(state.ctm,p)));
        } else {
            const points = pathCoordinates(op);
            for (const p of points) path.push(point(state.ctm,p));
            if (points.length) pathScale = Math.max(pathScale, Math.hypot(...state.ctm.slice(0,4)));
        }
    }
    if (stack.length) throw new Error('Unbalanced PDF graphics state');
}
