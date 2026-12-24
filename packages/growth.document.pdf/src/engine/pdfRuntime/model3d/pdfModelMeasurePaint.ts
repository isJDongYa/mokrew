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
import type {CanvasEnvironment} from '@mokrew/contracts/environment';
import type {Vector3} from './pdfModelGeometry.js';
import {add3,cross3,dot3,scale3,subtract3,unit3} from './pdfModelCrossSections.js';
import type {ModelMeasure} from './pdfModelViewDetails.js';

type Canvas = ReturnType<Awaited<ReturnType<CanvasEnvironment['context']>>['createCanvas']>;
type Context = ReturnType<Canvas['getContext']>;
type Point = [number,number];
type Project = (value:Vector3)=>Point|undefined;

const pointBetween = (a:Vector3,b:Vector3,t:number)=>add3(a,scale3(subtract3(b,a),t));

function arc(center:Vector3,start:Vector3,normal:Vector3,sweep:number) {
    const radiusVector=subtract3(start,center);
    const perpendicular=cross3(normal,radiusVector);
    const steps=Math.max(8,Math.ceil(Math.abs(sweep)*10));
    return Array.from({length:steps+1},(_,index)=>{
        const angle=index*sweep/steps;
        return add3(center,add3(scale3(radiusVector,Math.cos(angle)),scale3(perpendicular,Math.sin(angle))));
    });
}

function angleFrom(a:Vector3,b:Vector3,normal:Vector3) {
    return (Math.atan2(dot3(cross3(a,b),normal),dot3(a,b))+Math.PI*2)%(Math.PI*2);
}

function angularPaths(measure:ModelMeasure,b:Vector3,normal:Vector3):Vector3[][] {
    const a=measure.anchor1;
    const first=measure.direction1 && unit3(measure.direction1),second=measure.direction2 && unit3(measure.direction2);
    if (!first || !second) return [[a,b]];
    const determinant=dot3(cross3(first,second),normal);
    if (Math.abs(determinant)<1e-8) return [];
    const center=add3(a,scale3(first,dot3(cross3(subtract3(b,a),second),normal)/determinant));
    const toText=subtract3(measure.textPosition,center);
    const radius=Math.hypot(...subtract3(toText,scale3(normal,dot3(toText,normal))));
    if (!radius) return [[a,b]];
    const start=add3(center,scale3(first,radius));
    const end=add3(center,scale3(second,radius));
    const positive=angleFrom(first,second,normal);
    const sweep=positive>Math.PI ? positive-Math.PI*2 : positive;
    return [[a,start],arc(center,start,normal,sweep),[end,b]];
}

function radialPaths(measure:ModelMeasure,b:Vector3,normal:Vector3):Vector3[][] {
    const center=measure.anchor1;
    const radius=Math.hypot(...subtract3(b,center));
    const textDirection=unit3(subtract3(measure.textPosition,center));
    const circleStart=measure.anchor3 ?? b;
    const start=unit3(subtract3(circleStart,center));
    const path=unit3(subtract3(b,center));
    const end=measure.anchor4 && unit3(subtract3(measure.anchor4,center));
    const endpoint=textDirection ? add3(center,scale3(textDirection,radius)) : b;
    const opposite=add3(center,subtract3(center,endpoint));
    const paths:Vector3[][]=[measure.radius ? [endpoint,measure.textPosition] : [opposite,endpoint,measure.textPosition]];
    if (measure.showCircle && start && path) {
        const positive=end ? angleFrom(start,end,normal) : Math.PI*2;
        const sweep=end && angleFrom(start,path,normal)>positive ? positive-Math.PI*2 : positive;
        paths.push(arc(center,circleStart,normal,sweep));
    }
    return paths;
}

function measurementPaths(measure:ModelMeasure):Vector3[][] {
    const a=measure.anchor1,b=measure.anchor2;
    if (!b) return [[a,measure.textPosition]];
    const normal:Vector3=measure.anchorNormal ? unit3(measure.anchorNormal)??[0,0,1] : [0,0,1];
    if (measure.type==='AD3') return angularPaths(measure,b,normal);
    if (measure.type==='RD3') return radialPaths(measure,b,normal);
    if (measure.type==='PD3' && measure.direction1) {
        const direction=unit3(measure.direction1);
        if (direction) {
            const perpendicular=add3(a,scale3(direction,dot3(subtract3(b,a),direction)));
            const delta=subtract3(b,perpendicular);
            const side=unit3(delta);
            if (side) {
                const tick=Math.hypot(...delta)*0.13;
                const edge=add3(perpendicular,scale3(direction,tick));
                return [[a,perpendicular,b],[edge,add3(edge,scale3(side,tick)),pointBetween(perpendicular,b,0.13)]];
            }
            return [[a,perpendicular,b]];
        }
    }
    return [[a,b],[pointBetween(a,b,0.5),measure.textPosition]];
}

function measureCaption(measure:ModelMeasure) {
    const unit=measure.type==='AD3' ? (measure.degrees?'°':'rad') : measure.units;
    const value=Number.isFinite(measure.value) ? measure.value?.toFixed(measure.precision) : undefined;
    const prefix=measure.type==='RD3' ? (measure.radius?'R ':'Ø ') : '';
    const number=value===undefined ? '' : prefix+value+(unit==='°' ? unit : unit ? ' '+unit : '');
    return [number,measure.suffix].filter(Boolean).join(' ') || measure.label || '';
}

function paintLinearAnchors(context:Context,anchors:[Point,Point],unit:number) {
    const [first,second]=anchors;
    const dx=second[0]-first[0],dy=second[1]-first[1];
    const length=Math.hypot(dx,dy);
    if (!(length>0)) return;
    const ux=dx/length,uy=dy/length;
    const dotRadius=Math.max(2,unit);
    const arrow=Math.min(length/4,Math.max(5,unit*2.5));
    for (const [point,direction] of [[first,1],[second,-1]] as const) {
        context.beginPath();
        context.arc(...point,dotRadius,0,Math.PI*2);
        context.fill();
        const x=point[0]+ux*arrow*direction,y=point[1]+uy*arrow*direction;
        context.beginPath();
        context.moveTo(...point);
        context.lineTo(x-uy*arrow*.45,y+ux*arrow*.45);
        context.lineTo(x+uy*arrow*.45,y-ux*arrow*.45);
        context.closePath();
        context.fill();
    }
}

export function paintPdfModelMeasurements(context:Context,measures:ModelMeasure[],project:Project,
    color:(value:Vector3)=>string,unit:number) {
    const displayed:string[]=[];
    for (const measure of measures) {
        const labelPoint=project(measure.textPosition);
        if (!labelPoint) continue;
        context.save();
        context.strokeStyle=color(measure.color);
        context.fillStyle=color(measure.color);
        context.lineWidth=Math.max(1,unit*0.8);
        for (const path of measurementPaths(measure)) {
            const points=path.map(project);
            if (points.length<2 || !points.every(point=>point!==undefined)) continue;
            context.beginPath();
            points.forEach((point,index)=>index ? context.lineTo(...point) : context.moveTo(...point));
            context.stroke();
        }
        if (measure.type==='LD3' && measure.anchor2) {
            const first=project(measure.anchor1),second=project(measure.anchor2);
            if (first && second) paintLinearAnchors(context,[first,second],unit);
        }
        const caption=measureCaption(measure);
        if (caption) {
            const textAxis=measure.type==='LD3' && measure.textY && measure.anchorNormal
                ? unit3(cross3(measure.textY,measure.anchorNormal)) : measure.textX;
            const direction=textAxis && project(add3(measure.textPosition,textAxis));
            const theta=direction ? Math.atan2(direction[1]-labelPoint[1],direction[0]-labelPoint[0]) : 0;
            context.translate(...labelPoint);
            context.rotate(theta);
            const radialOffset=measure.type==='RD3' ? measure.extensionLength*unit : 0;
            if (radialOffset>0) {
                context.beginPath();
                context.moveTo(0,0);
                context.lineTo(radialOffset,0);
                context.stroke();
            }
            context.font=`${Math.min(120,measure.textSize*unit)}px sans-serif`;
            context.textBaseline='bottom';
            context.fillText(caption.slice(0,200),radialOffset+2,-2);
            displayed.push(caption);
        }
        context.restore();
    }
    return displayed;
}
