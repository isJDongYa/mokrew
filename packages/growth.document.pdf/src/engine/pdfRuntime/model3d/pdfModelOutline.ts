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
import {cross3,dot3,subtract3,unit3} from './pdfModelCrossSections.js';
import type {Vector3} from './pdfModelGeometry.js';

type Face = {points:Vector3[]; line:boolean; node?:string; front:boolean; cutOverlay?:string; cutTransparent?:boolean};
type Edge = {normal:Vector3; front:boolean};

const edgeKey=(node:string|undefined,first:Vector3,second:Vector3)=>{
    const pointKey=(point:Vector3)=>point.map(channel=>Math.round(channel*1e8)).join(',');
    const a=pointKey(first),b=pointKey(second);
    return JSON.stringify([node,a<b?a:b,a<b?b:a]);
};

export function modelSilhouetteEdges(faces:Face[],signal:AbortSignal) {
    const edges=new Map<string,Edge[]>();
    for (const [index,face] of faces.entries()) {
        if (index%1024===0) signal.throwIfAborted();
        if (face.line || face.cutOverlay || face.cutTransparent) continue;
        const [first,second,third]=face.points;
        if (!first || !second || !third) continue;
        const normal=unit3(cross3(subtract3(second,first),subtract3(third,first)));
        if (!normal) continue;
        for (const [offset,point] of face.points.entries()) {
            const key=edgeKey(face.node,point,itemAt(face.points, (offset+1)%face.points.length));
            const edge={normal,front:face.front};
            const neighbors=edges.get(key);
            if (neighbors) neighbors.push(edge);
            else edges.set(key,[edge]);
        }
    }
    return (node:string|undefined,first:Vector3,second:Vector3,crease:number)=>{
        const neighbors=edges.get(edgeKey(node,first,second));
        if (!neighbors || neighbors.length===1) return true;
        const front=neighbors.filter(item=>item.front);
        if (front.length!==neighbors.length) return front.length>0;
        const cosine=Math.cos(crease*Math.PI/180);
        return front.some((first,index)=>front.slice(index+1).some(second=>dot3(first.normal,second.normal)<=cosine));
    };
}
