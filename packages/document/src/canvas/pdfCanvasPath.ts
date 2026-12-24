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
import type { PdfPaintContext } from './canvasSurface.js';
type Point = readonly [number, number];
type Cubic = readonly [Point, Point, Point, Point];

const midpoint=(p: Point, q: Point): Point => [(p[0]+q[0])/2, (p[1]+q[1])/2];

function distanceToSegment(p: Point, a: Point, b: Point): number {
    const dx=b[0]-a[0];
    const dy=b[1]-a[1];
    const length=dx*dx+dy*dy;
    if (!length) return Math.hypot(p[0]-a[0],p[1]-a[1]);
    const t=Math.min(1,Math.max(0,((p[0]-a[0])*dx+(p[1]-a[1])*dy)/length));
    return Math.hypot(p[0]-a[0]-t*dx,p[1]-a[1]-t*dy);
}
export function flattenPdfCubic(curve: Cubic, transform: DOMMatrix2DInit, tolerance: number): Point[] | null {
    const {a=1,b=0,c=0,d=1}=transform;
    const device=(p: Point): Point=>[p[0]*a+p[1]*c,p[0]*b+p[1]*d];
    const output: Point[]=[];
    function subdivide([p0,p1,p2,p3]: Cubic, depth: number): boolean {
        const start=device(p0);
        const end=device(p3);
        if (distanceToSegment(device(p1),start,end)<=tolerance && distanceToSegment(device(p2),start,end)<=tolerance) {
            output.push(p3);
            return true;
        }
        if (depth>=15) return false;
        const a=midpoint(p0,p1);
        const b=midpoint(p1,p2);
        const c=midpoint(p2,p3);
        const ab=midpoint(a,b);
        const bc=midpoint(b,c);
        const join=midpoint(ab,bc);
        return subdivide([p0,a,ab,join],depth+1) && subdivide([join,bc,c,p3],depth+1);
    }
    return subdivide(curve,0) ? output : null;
}

interface CubicCommand {
    start?: Point;
    x1: number; y1: number;
    x2: number; y2: number;
    x3: number; y3: number;
}
export function appendPdfCanvasCubic(context: PdfPaintContext, command: CubicCommand, flatness?: number): void {
    const {start,x1,y1,x2,y2,x3,y3}=command;
    if (start && flatness && flatness>0) {
        // A finer approximation than the requested maximum keeps high tolerances from degrading reader graphics.
        const points=flattenPdfCubic([start,[x1,y1],[x2,y2],[x3,y3]],context.getTransform(),Math.min(.4,flatness));
        if (points) {
            for (const [x,y] of points) context.lineTo(x,y);
            return;
        }
    }
    context.bezierCurveTo(x1,y1,x2,y2,x3,y3);
}
