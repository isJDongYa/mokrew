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
import { isBox } from '@mokrew/contracts/pdf-values';
import { itemAt } from '@mokrew/contracts/field-values';
import {pdfNameValue} from '@mokrew/document/pdf/syntax/pdfValueAccessors';
import {pdfStructureResolvedDict,pdfStructureResolvedValue,pdfStructureStringValue} from './pdfDocumentStructureHelpers.js';

type Model=Parameters<typeof pdfStructureResolvedValue>[0];
type Value=Parameters<typeof pdfStructureResolvedValue>[1];
type Pair=[number,number];
type Transform=(x:number,y:number)=>Pair;
const tolerance=1e-10;
const unit=(v:number)=>v>=0 && v<=1;
const cross=(a:Pair,b:Pair,c:Pair)=>(b[0]-a[0])*(c[1]-a[1])-(b[1]-a[1])*(c[0]-a[0]);
const corners:Pair[]=[[0,0],[0,1],[1,1],[1,0]];
const points=(a:number[])=>Array.from({length:a.length/2},(_,i):Pair=>[itemAt(a, i*2),itemAt(a, i*2+1)]);

// Use all controls. A degenerate or inconsistent registration must not
// silently fall back to an arbitrary three-point subset.
function registration(local:Pair[],world:Pair[]):Transform|undefined {
    if(local.length!==world.length || local.length<3) return;
    const a=itemAt(local, 0);
    let j=1,k=2;
    const distance=(p:Pair)=>Math.hypot(p[0]-a[0],p[1]-a[1]);
    for (let i=2;i<local.length;i++) if(distance(itemAt(local, i))>distance(itemAt(local, j)))j=i;
    const b=itemAt(local, j);
    for (let i=1;i<local.length;i++) if(Math.abs(cross(a,b,itemAt(local, i)))>Math.abs(cross(a,b,itemAt(local, k))))k=i;
    const c=itemAt(local, k),det=cross(a,b,c);
    const origin=itemAt(world, 0),u=itemAt(world, j),v=itemAt(world, k);
    if (Math.abs(det)<tolerance || !cross(origin,u,v))return;
    const affine:Transform=(x,y)=>{
        const s=cross(a,[x,y],c)/det,t=cross(a,b,[x,y])/det;
        return [origin[0]+s*(u[0]-origin[0])+t*(v[0]-origin[0]),
                origin[1]+s*(u[1]-origin[1])+t*(v[1]-origin[1])];
    };
    if(local.every(([x,y],i)=>affine(x,y).every((p,n)=>Math.abs(p-itemAt(itemAt(world, i),n))<=tolerance*Math.max(1,Math.abs(p)))))return affine;
    // Four corner registrations can describe a non-parallelogram.
    if(local.length!==4)return;
    const ids=corners.map(([x,y])=>local.findIndex(([s,t])=>s===x && t===y));
    if(ids.includes(-1))return;
    const quad=ids.map(i=>itemAt(world, i));
    const winding=quad.map((p,i)=>Math.sign(cross(p,itemAt(quad, (i+1)%4),itemAt(quad, (i+2)%4))));
    if(!winding[0] || winding.some(value=>value!==winding[0]))return;
    return (x,y)=>{
        const channel=(i:0|1)=>(1-x)*((1-y)*itemAt(quad, 0)[i]+y*itemAt(quad, 1)[i])+x*((1-y)*itemAt(quad, 3)[i]+y*itemAt(quad, 2)[i]);
        return [channel(0),channel(1)];
    };
}

function contains(polygon:Pair[],point:Pair){
    let inside=false;
    const [x,y]=point;
    for(let i=0,j=polygon.length-1;i<polygon.length;j=i++){
        const p=itemAt(polygon, i),q=itemAt(polygon, j);
        if(Math.abs(cross(p,q,point))<=tolerance && (x-p[0])*(x-q[0])<=tolerance && (y-p[1])*(y-q[1])<=tolerance)return true;
        if((p[1]>y)!==(q[1]>y) && x<(q[0]-p[0])*(y-p[1])/(q[1]-p[1])+p[0])inside=!inside;
    }
    return inside;
}

// Endpoints alone are insufficient for a concave map neatline.
function insidePath(bounds:Pair[],path:Pair[]){
    if(path.some(p=>!contains(bounds,p)))return false;
    let checks=0;
    for(let i=1;i<path.length;i++){
        const p=itemAt(path, i-1),q=itemAt(path, i);
        const stops=[0,1];
        for(let j=0;j<bounds.length;j++){
            const a=itemAt(bounds, j),b=itemAt(bounds, (j+1)%bounds.length);
            const pa=cross(p,q,a),pb=cross(p,q,b);
            if(pa*pb>0 || pa===pb)continue;
            const t=cross(a,b,p)/(pb-pa);
            if(t>0 && t<1)stops.push(t);
        }
        checks+=stops.length*bounds.length;
        if(checks>4_000_000)return false;
        stops.sort((a,b)=>a-b);
        for(let j=1;j<stops.length;j++){
            const t=(itemAt(stops, j-1)+itemAt(stops, j))/2;
            if(!contains(bounds,[p[0]+(q[0]-p[0])*t,p[1]+(q[1]-p[1])*t]))return false;
        }
    }
    return true;
}

// Page viewports use 2D point pairs. Annotation world coordinates have a
// different dimensionality and are decoded by the 3D object reader.
export function projectPdfViewport(model:Model,raw:Value,box:number[],geometry:number[],close:boolean) {
    const src=pdfStructureResolvedDict(model,raw);
    if(!src)return;
    const get=(key:string)=>pdfStructureResolvedValue(model,src.entries[key]);
    const numbers=(key:string,limit:number)=>{
        const value=get(key);
        if(!Array.isArray(value)||value.length>limit)return;
        const values=value.map(item=>pdfStructureResolvedValue(model,item));
        return values.every((value):value is number=>typeof value==="number"&&Number.isFinite(value))?values:undefined;
    };
    const gcs=pdfStructureResolvedDict(model,get('GCS'));
    if(!gcs)return;
    const info=(key:string)=>pdfStructureResolvedValue(model,gcs.entries[key]);
    const type=pdfNameValue(info('Type')),epsg=info('EPSG'),wkt=pdfStructureStringValue(info('WKT'));
    if((type!=='GEOGCS' && type!=='PROJCS')||(!(typeof epsg==='number'&&Number.isSafeInteger(epsg)&&epsg>0) && !wkt))return;
    if(!isBox(box)||!geometry.length)return;
    const [x0,y0,x1,y1]=box;
    if(!(x1>x0 && y1>y0))return;
    const local=points(geometry).map(([x,y]):Pair=>[(x-x0)/(x1-x0),(y-y0)/(y1-y0)]);
    const limits=get('Bounds')==null?corners.flat():numbers('Bounds',1024);
    if(!limits || limits.length<6 || limits.length%2 || !limits.every(unit))return;
    const polygon=points(limits);
    if(!polygon.some((p,i)=>Math.abs(cross(p,itemAt(polygon, (i+1)%polygon.length),itemAt(polygon, (i+2)%polygon.length)))>tolerance))return;
    if(!insidePath(polygon,close?[...local,itemAt(local, 0)]:local))return {outside:true};
    let map:Transform|undefined;
    if(type==='PROJCS' && get('PCSM')!=null){
        const m=numbers('PCSM',12);
        if(m?.length!==12 || !(itemAt(m,0)*itemAt(m,4)-itemAt(m,1)*itemAt(m,3)))return;
        map=(x,y)=>[x*itemAt(m,0)+y*itemAt(m,3)+itemAt(m,9),x*itemAt(m,1)+y*itemAt(m,4)+itemAt(m,10)];
    }else{
        const from=numbers('LPTS',8192),to=numbers('GPTS',8192);
        if(!from || !to || from.length!==to.length || from.length%2 || !from.every(unit))return;
        if(type==='GEOGCS' && to.some((v,i)=>Math.abs(v)>(i%2?180:90)))return;
        if(type==='GEOGCS'){
            // Unwrap longitudes locally when the viewport crosses the date line.
            for(let i=3;i<to.length;i+=2){
                const delta=itemAt(to, i)-itemAt(to, 1);
                if(Math.abs(delta)>180)to[i]=itemAt(to, i)-360*Math.sign(delta);
            }
        }
        map=registration(points(from),points(to));
    }
    if(!map)return;
    const world=local.map(([x,y])=>map(x,y));
    if(type==='GEOGCS')for(const pair of world){
        if(Math.abs(pair[1])>180)pair[1]-=360*Math.sign(pair[1]);
    }
    if(world.some(([a,b])=>!Number.isFinite(a)||!Number.isFinite(b)||
        type==='GEOGCS'&&(Math.abs(a)>90||Math.abs(b)>180)))return;
    const pdu=get('PDU');
    const units=Array.isArray(pdu)&&pdu.length===3?pdu.map(v=>pdfNameValue(pdfStructureResolvedValue(model,v))):undefined;
    return {coordinateSystem:{type,...(typeof epsg==='number'&&Number.isSafeInteger(epsg)&&epsg>0?{epsg}:{}),...(wkt?{wkt}:{})},
        ...(units?.every(Boolean)?{displayUnits:units}:{}),bounds:limits,
        ...(type==='GEOGCS'?{unit:'deg',points:world.map(([latitude,longitude])=>({latitude,longitude}))}
            :{points:world.map(([easting,northing])=>({easting,northing}))})};
}
