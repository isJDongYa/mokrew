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
import { itemAt, object, numbers, isList } from '@mokrew/contracts/field-values';
// Geometry-only preview for local glTF 2.0 and STEP polyline artwork.
import {samplePdfGltfAnimation} from './pdfGltfAnimation.js';
import type {PdfModelAnimation,PdfModelAnimationFrame} from './pdfModelTimeline.js';
import type {ModelRenderMode} from './pdfModelViewDetails.js';
export type Vector3 = [number, number, number];
export type Primitive3D = { points: Vector3[]; line: boolean; color?: Vector3; side?: 'front' | 'back';
  opacity?:number; renderMode?:ModelRenderMode; node?:string };
export type Geometry3D = { primitives: Primitive3D[]; camera?: number[]; animation?:PdfModelAnimationFrame;
  hiddenByView?: boolean; visibleNodes?:Set<string> };
type Fields = Record<string, unknown>;
const faceLimit = 70_000;
const vertexLimit = 90_000;
const nodeLimit = 8_192;
const identity=[1,0,0,0, 0,1,0,0, 0,0,1,0, 0,0,0,1];
const list=(value: unknown): unknown[] => isList(value) ? value : [];
const index=(value: unknown,fallback=-1): number => typeof value==='number' && Number.isSafeInteger(value) && value>=0 ? value : fallback;
const vector=(value:unknown,length:number): number[] | undefined => numbers(value) && value.length===length ? value : undefined;

function triple(value:unknown):Vector3|undefined {
  if(!numbers(value)||value.length!==3)return;
  const [x,y,z]=value;
  if(x!==undefined && y!==undefined && z!==undefined)return [x,y,z];
  return undefined;
}

function localMatrix(node: Fields): number[] {
  const matrix=vector(node.matrix,16);
  if (matrix) return matrix;
  const [tx,ty,tz]=triple(node.translation) ?? [0,0,0];
  const [sx,sy,sz]=triple(node.scale) ?? [1,1,1];
  const [x,y,z,w]=isBox(node.rotation) ? node.rotation : [0,0,0,1];
  const q=2/(x*x+y*y+z*z+w*w || 1);
  const xx=x*x*q,yy=y*y*q,zz=z*z*q,xy=x*y*q,xz=x*z*q,yz=y*z*q,wx=w*x*q,wy=w*y*q,wz=w*z*q;
  return [(1-yy-zz)*sx, (xy+wz)*sx, (xz-wy)*sx, 0,
    (xy-wz)*sy, (1-xx-zz)*sy, (yz+wx)*sy, 0,
    (xz+wy)*sz, (yz-wx)*sz, (1-xx-yy)*sz, 0,tx,ty,tz,1];
}
function multiply(a:number[],b:number[]): number[] {
  return identity.map((_,i)=>{
    const row=i%4,column=i-row;
    return itemAt(a, row)*itemAt(b, column)+itemAt(a, row+4)*itemAt(b, column+1)+itemAt(a, row+8)*itemAt(b, column+2)+itemAt(a, row+12)*itemAt(b, column+3);
  });
}
function transform(m:number[], p:Vector3): Vector3 {
  const coordinate=(row:number)=>itemAt(m, row)*p[0]+itemAt(m, row+4)*p[1]+itemAt(m, row+8)*p[2]+itemAt(m, row+12);
    return [coordinate(0),coordinate(1),coordinate(2)];
}
function splitGlb(bytes: Buffer): { json: Buffer; binary?: Buffer } {
  if (bytes.toString('ascii',0,4)!=='glTF') return {json:bytes};
  if (bytes.length<20 || bytes.readUInt32LE(4)!==2 || bytes.readUInt32LE(8)!==bytes.length) throw new Error('Invalid glTF 2.0 container');
  let json: Buffer | undefined, binary:Buffer | undefined;
  for(let at=12;at+8<=bytes.length;) {
    const size=bytes.readUInt32LE(at);
    const type=bytes.readUInt32LE(at+4);
    const end=at+8+size;
    if (end>bytes.length || size%4) throw new Error('Invalid glTF chunk boundaries');
    if (type===0x4e4f534a && at===12) json=bytes.subarray(at+8,end);
    if (type===0x004e4942 && !binary) binary=bytes.subarray(at+8,end);
    at=end;
  }
  if (!json) throw new Error('Missing GLB JSON chunk');
  return {json,...(binary !== undefined && { binary })};
}
function finiteVertex(point:Vector3): boolean { return point.every(value=>Number.isFinite(value) && Math.abs(value)<1e15); }

export function gltfPreviewGeometry(bytes:Buffer,sceneNumber?:number,animation?:PdfModelAnimation,elapsed=0): Geometry3D {
  const source=splitGlb(bytes);
  const decoded:unknown=JSON.parse(new TextDecoder('utf-8',{fatal:true}).decode(source.json));
  const gltf=object(decoded);
  if (object(gltf.asset).version!=='2.0' || list(gltf.extensionsRequired).length) throw new Error('Unsupported glTF profile');
  const bufferItems=list(gltf.buffers);
  if (bufferItems.length>256) throw new RangeError('Too many glTF buffers');
  const buffers=bufferItems.map((item,i)=>{
    const {uri,byteLength}=object(item);
    const base64=typeof uri==='string' ? /^data:application\/(?:octet-stream|gltf-buffer);base64,([A-Za-z0-9+/=]+)$/u.exec(uri)?.[1] : undefined;
    const data=base64 ? Buffer.from(base64,'base64') : uri===undefined && i===0 ? source.binary : undefined;
    if (!data || index(byteLength)>data.length || index(byteLength)<0) throw new Error('Missing embedded glTF geometry buffer');
    return data.subarray(0,index(byteLength));
  });
  const accessors=list(gltf.accessors);
  const bufferViews=list(gltf.bufferViews);
  function access(value:unknown,kind:'vec3'|'vec4'|'scalar'|'index') {
    const item=object(accessors[index(value)]);
    const view=object(bufferViews[index(item.bufferView)]);
    const data=buffers[index(view.buffer)];
    const type=index(item.componentType);
    const components=kind==='vec3'?3:kind==='vec4'?4:1;
    const expectedType=components===1?'SCALAR':components===3?'VEC3':'VEC4';
    const size=type===5121?1:type===5123?2:type===5125||type===5126?4:0;
    const count=index(item.count);
    const offset=index(view.byteOffset,0)+index(item.byteOffset,0);
    const stride=index(view.byteStride,components*size);
    const end=offset+Math.max(0,count-1)*stride+components*size;
    if (!data || !size || item.sparse || count<1 || count>vertexLimit || stride<components*size || stride>256
        || end>data.length || end>index(view.byteOffset,0)+index(view.byteLength)
        || (kind==='index'?type===5126:type!==5126) || item.type!==expectedType) return undefined;
    const read=type===5126 ? (at:number)=>data.readFloatLE(at) : type===5125?(at:number)=>data.readUInt32LE(at)
      :type===5123?(at:number)=>data.readUInt16LE(at):(at:number)=>data.readUInt8(at);
    return {count,read:(row:number,axis=0)=>read(offset+row*stride+axis*size)};
  }
  const scene=list(gltf.scenes)[index(sceneNumber,index(gltf.scene,0))];
  const nodes=list(gltf.nodes), meshes=list(gltf.meshes), materials=list(gltf.materials);
  const animated=animation?samplePdfGltfAnimation(gltf,animation,elapsed,access):undefined;
  const primitives: Primitive3D[]=[];
  const visited=new Set<number>();
  const visibleNodes=new Set<string>();
  let steps=0;
  let remaining=vertexLimit*3;
  let camera:number[]|undefined;
  function walk(nodeNumber:number,parent:number[],depth:number) {
    if(depth>64 || ++steps>nodeLimit || visited.has(nodeNumber) || nodeNumber<0) return;
    visited.add(nodeNumber);
    const node=object(nodes[nodeNumber]);
    const primitivesBefore=primitives.length;
    const adjusted=animated?.transforms.get(nodeNumber);
    const world=multiply(parent,localMatrix(adjusted?{...node,...adjusted}:node));
    if (typeof node.camera==='number' && !camera) camera=[...world.slice(0,3),...world.slice(4,7),
      ...world.slice(8,11).map(value=>-value),...world.slice(12,15)];
    for(const primitive of list(object(meshes[index(node.mesh)]).primitives)) {
      const part=object(primitive);
      const positions=access(object(part.attributes).POSITION,'vec3');
      const indices=part.indices===undefined?undefined:access(part.indices,'index');
      if (!positions || part.indices!==undefined && !indices) continue;
      if (remaining<positions.count) throw new RangeError('glTF geometry exceeds the preview budget');
      remaining-=positions.count;
      const vertices=Array.from({length:positions.count},(_,i)=>transform(world,[positions.read(i),positions.read(i,1),positions.read(i,2)]));
      const gather=(i:number)=>vertices[indices?.read(i) ?? i];
      const size=indices?.count ?? positions.count;
      const mode=index(part.mode,4);
      const color=triple(vector(object(object(materials[index(part.material)]).pbrMetallicRoughness).baseColorFactor,4)?.slice(0,3));
      const add=(refs:number[],line=false)=>{
        if(primitives.length>=faceLimit) throw new RangeError('Too many glTF preview primitives');
        const points=refs.map(gather);
        if(points.every((value): value is Vector3=>!!value && finiteVertex(value))) primitives.push({points,line,...(color?{color}:{})});
      };
      for(let i=0;i<size;i++) {
        if (mode===4 && i%3===0 && i+2<size) add([i,i+1,i+2]);
        if (mode===5 && i+2<size) add(i%2===0?[i,i+1,i+2]:[i+1,i,i+2]);
        if (mode===6 && i>0 && i+1<size) add([0,i,i+1]);
        if ((mode===1 && i%2===0 || mode===2 || mode===3) && i+1<size) add([i,i+1],true);
      }
      if(mode===2 && size>2) add([size-1,0],true);
    }
    for(const next of list(node.children)) walk(index(next),world,depth+1);
    if (primitives.length>primitivesBefore && typeof node.name==='string') visibleNodes.add(node.name);
    visited.delete(nodeNumber);
  }
  for(const child of list(object(scene).nodes)) walk(index(child),identity,0);
  return {primitives,visibleNodes,...(camera?{camera}:{}),...(animated?{animation:animated.frame}:{})};
}

export function stepPreviewGeometry(bytes:Buffer): Geometry3D {
  const text=bytes.toString('ascii');
  if(!text.startsWith('ISO-10303-21;')) throw new Error('Invalid STEP document');
  const points=new Map<number,Vector3>();
  const paths:number[][]=[];
  const statement=/#(\d+)\s*=\s*(CARTESIAN_POINT|POLYLINE)\s*\(\s*'(?:[^']|'')*'\s*,\s*\(([^()]*)\)\s*\)\s*;/giu;
  for(const match of text.matchAll(statement)) {
    if(points.size+paths.length>vertexLimit) throw new RangeError('Too many STEP entities for preview');
    const contents=match[3]??'';
    const id=Number(match[1]);
    if (match[2]?.toUpperCase()==='CARTESIAN_POINT') {
      const values=contents.split(',').map(value=>Number(value.trim()));
      const point=triple(values);
      if (point && finiteVertex(point)) points.set(id,point);
    } else paths.push([...contents.matchAll(/#(\d+)/gu)].map(value=>Number(value[1])));
  }
  const primitives:Primitive3D[]=[];
  for(const path of paths) for(let i=1;i<path.length;i++) {
    if(primitives.length>=faceLimit) throw new RangeError('Too many STEP segments for preview');
    const first=points.get(itemAt(path, i-1));
    const second=points.get(itemAt(path, i));
    if(first && second) primitives.push({points:[first,second],line:true});
  }
  return {primitives};
}
