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
import { itemAt } from '@mokrew/contracts/field-values';
import type {Primitive3D,Vector3} from './pdfModelGeometry.js';
import type {ModelCut} from './pdfModelViewDetails.js';

export const dot3 = (first:Vector3,second:Vector3)=>first[0]*second[0]+first[1]*second[1]+first[2]*second[2];
export const cross3 = (first:Vector3,second:Vector3):Vector3=>[first[1]*second[2]-first[2]*second[1],
    first[2]*second[0]-first[0]*second[2],first[0]*second[1]-first[1]*second[0]];
export const add3 = (first:Vector3,second:Vector3):Vector3=>[first[0]+second[0],first[1]+second[1],first[2]+second[2]];
export const subtract3 = (first:Vector3,second:Vector3):Vector3=>[first[0]-second[0],first[1]-second[1],first[2]-second[2]];
export const scale3 = (value:Vector3,factor:number):Vector3=>[value[0]*factor,value[1]*factor,value[2]*factor];
export const unit3 = (value:Vector3):Vector3|undefined=>{
    const size=Math.hypot(...value);
    return size>1e-10 ? scale3(value,1/size) : undefined;
};

const axes:Vector3[]=[[1,0,0],[0,1,0],[0,0,1]];
const tolerance=1e-9;
type CutPrimitive = Primitive3D & {cutOverlay?:'plane'|'intersection'|'cap'; cutTransparent?:boolean; rings?:Vector3[][]};

function rotate(vector:Vector3,axis:Vector3,degrees:number):Vector3 {
    const radians=degrees%360*Math.PI/180;
    const cosine=Math.cos(radians),sine=Math.sin(radians);
    return add3(add3(scale3(vector,cosine),scale3(cross3(axis,vector),sine)),scale3(axis,dot3(axis,vector)*(1-cosine)));
}

function plane(cut:ModelCut) {
    const axis=cut.orientation.findIndex(value=>value===null);
    if (axis<0) return undefined;
    const rotateForCut=(vector:Vector3)=>cut.orientation.reduce<Vector3>((rotated,degrees,index)=>
        degrees===null || degrees===0 ? rotated : rotate(rotated,itemAt(axes, index),degrees),vector);
    const normal=rotateForCut(itemAt(axes, axis));
    const side=rotateForCut(itemAt(axes, (axis+1)%3));
    return {distance:(point:Vector3)=>dot3(subtract3(point,cut.center),normal),side,up:cross3(normal,side),cut};
}

function clip(points:Vector3[],distance:(point:Vector3)=>number,line:boolean) {
    if (!points.length) return {points,intersections:[]};
    const result:Vector3[]=[];
    const intersections:Vector3[]=[];
    const step=(first:Vector3,second:Vector3)=>{
        const a=distance(first),b=distance(second);
        if ((a<=tolerance)===(b<=tolerance)) return;
        const crossing=add3(first,scale3(subtract3(second,first),Math.max(0,Math.min(1,a/(a-b)))));
        result.push(crossing);
        if (!intersections.some(item=>Math.hypot(...subtract3(item,crossing))<=tolerance)) intersections.push(crossing);
    };
    if (line) {
        const [first,second]=points;
        if (!first || !second) return {points:result,intersections};
        if (distance(first)<=tolerance) result.push(first);
        step(first,second);
        if (distance(second)<=tolerance) result.push(second);
    } else {
        let previous=points.at(-1);
        if (!previous) return {points:result,intersections};
        for (const point of points) {
            step(previous,point);
            if (distance(point)<=tolerance) result.push(point);
            previous=point;
        }
    }
    return {points:result,intersections};
}

function geometryDiagonal(primitives:Primitive3D[]) {
    const lower:Vector3=[Infinity,Infinity,Infinity],upper:Vector3=[-Infinity,-Infinity,-Infinity];
    for (const primitive of primitives) for (const [x,y,z] of primitive.points) {
        lower[0]=Math.min(lower[0],x); lower[1]=Math.min(lower[1],y); lower[2]=Math.min(lower[2],z);
        upper[0]=Math.max(upper[0],x); upper[1]=Math.max(upper[1],y); upper[2]=Math.max(upper[2],z);
    }
    return Math.hypot(...subtract3(upper,lower));
}

function closedSectionContours(segments:Vector3[][],signal:AbortSignal) {
    const nodes=new Map<string,{point:Vector3; links:Set<string>}>();
    const pointKey=(point:Vector3)=>point.map(value=>Math.round(value/1e-8)).join(',');
    for (const [first,second] of segments) {
        if (!first || !second) continue;
        const a=pointKey(first),b=pointKey(second);
        if (a===b) continue;
        if (!nodes.has(a)) nodes.set(a,{point:first,links:new Set<string>()});
        if (!nodes.has(b)) nodes.set(b,{point:second,links:new Set<string>()});
        nodes.get(a)?.links.add(b);
        nodes.get(b)?.links.add(a);
    }
    const rings:Vector3[][]=[];
    const used=new Set<string>();
    for (const [start] of nodes) {
        signal.throwIfAborted();
        let current=start,previous:string|undefined;
        const ring:Vector3[]=[];
        while (!used.has(current)) {
            used.add(current);
            const node=nodes.get(current);
            if (!node || node.links.size!==2) break;
            ring.push(node.point);
            const next=[...node.links].find(key=>key!==previous);
            if (next===undefined) break;
            previous=current;
            current=next;
        }
        if (current===start && ring.length>=3) rings.push(ring);
    }
    return rings;
}

export function applyPdfModelCuts(primitives:Primitive3D[],cuts:ModelCut[],signal:AbortSignal):CutPrimitive[] {
    const planes=cuts.flatMap(cut=>plane(cut) ?? []);
    if (!planes.length) return primitives;
    const sectionLines:CutPrimitive[]=[];
    const sectionPlanes:CutPrimitive[]=[];
    const transparent:CutPrimitive[]=[];
    const capSegments=planes.map(()=>new Map<string,Vector3[][]>());
    const halfDiagonal=planes.some(({cut})=>cut.planeVisible && cut.planeOpacity>0) ? geometryDiagonal(primitives)/2 : 0;
    const kept:CutPrimitive[]=primitives.flatMap((primitive,index)=>{
        if (index%1024===0) signal.throwIfAborted();
        let points=primitive.points;
        for (const [planeIndex,section] of planes.entries()) {
            if (!points.length) return [];
            const result=clip(points,section.distance,primitive.line);
            const size=primitive.line?2:3;
            if (section.cut.showClipped) {
                let outside=clip(points,point=>-section.distance(point),primitive.line).points;
                for (const later of planes.slice(planeIndex+1)) {
                    if (!later.cut.showClipped) outside=clip(outside,later.distance,primitive.line).points;
                }
                if (outside.length>=size && outside.some(point=>section.distance(point)>tolerance)) {
                    transparent.push({...primitive,points:outside,cutTransparent:true});
                }
            }
            if (!primitive.line && result.intersections.length===2) {
                if (section.cut.capSection) {
                    const segments=itemAt(capSegments, planeIndex);
                    const node=primitive.node??'';
                    const items=segments.get(node) ?? [];
                    items.push(result.intersections);
                    segments.set(node,items);
                }
                if (section.cut.intersectionVisible) {
                    let intersection=result.intersections;
                    for (const later of planes.slice(planeIndex+1)) intersection=clip(intersection,later.distance,true).points;
                    if (intersection.length===2) sectionLines.push({points:intersection,line:true,
                        color:section.cut.intersectionColor,cutOverlay:'intersection'});
                }
            }
            points=result.points;
        }
        return points.length>=(primitive.line?2:3) ? [{...primitive,points}] : [];
    });
    if (halfDiagonal>0 && Number.isFinite(halfDiagonal)) for (const {cut,side,up} of planes) {
        if (!cut.planeVisible || cut.planeOpacity===0) continue;
        const points:Vector3[]=([[-1,-1],[1,-1],[1,1],[-1,1]] as const).map(([x,y])=>
            add3(cut.center,add3(scale3(side,x*halfDiagonal),scale3(up,y*halfDiagonal))));
        sectionPlanes.push({points,line:false,color:cut.planeColor,cutOverlay:'plane',opacity:cut.planeOpacity});
    }
    const caps=planes.flatMap(({cut},index)=>[...itemAt(capSegments, index).values()].flatMap(segments=>{
        const rings=closedSectionContours(segments,signal).map(ring=>planes.slice(index+1).reduce(
            (points,later)=>clip(points,later.distance,false).points,ring)).filter(ring=>ring.length>=3);
        return rings.length ? [{points:itemAt(rings, 0),rings,line:false,color:cut.planeColor,cutOverlay:'cap' as const}] : [];
    }));
    return [...kept,...transparent,...caps,...sectionPlanes,...sectionLines];
}
