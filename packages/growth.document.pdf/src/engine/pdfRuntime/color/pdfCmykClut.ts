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
import {labToRgb} from './pdfColorConversion.js';

// ICC v4 A-to-B with CMYK inputs, an n-dimensional CLUT and Lab PCS.
// Other pipelines (in particular M curves and a matrix) are left to the
// general ICC runtime. Never skip a curve or interpret an offset as a color.
const d50:Parameters<typeof labToRgb>[0]={kind:'Lab',whitePoint:[.9642,1,.8249],range:[-128,127,-128,127]};
const unit=(x:number)=>Math.min(1,Math.max(0,x));
type Curve=(x:number)=>number;
export function pdfCmykLabTable(bytes:Uint8Array) {
  if(bytes.length<132 || bytes.length>16*1024*1024 || bytes[8]!==4)return;
  const icc=new DataView(bytes.buffer,bytes.byteOffset,bytes.byteLength);
  const size=icc.getUint32(0),count=icc.getUint32(128);
  if(size>bytes.length || count>(size-132)/12 || icc.getUint32(16)!==0x434d594b ||
      icc.getUint32(20)!==0x4c616220 || icc.getUint32(36)!==0x61637370)return;
  let offset=0,length=0;
  for(let entry=132;entry<132+count*12;entry+=12){
    const sig=icc.getUint32(entry);
    if(sig===0x41324231 || !offset&&sig===0x41324230){
      offset=icc.getUint32(entry+4);
      length=icc.getUint32(entry+8);
      if(sig===0x41324231)break;
    }
  }
  if(length<32||offset<132+count*12||offset+length>size)return;
  const tag=new DataView(bytes.buffer,bytes.byteOffset+offset,length);
  if(tag.getUint32(0)!==0x6d414220 || tag.getUint8(8)!==4 || tag.getUint8(9)!==3
      || tag.getUint32(16) || tag.getUint32(20))return;
  function curves(start:number,n:number){
    if(start<32 || start%4)return;
    const result:Curve[]=[];
    for(let i=0;i<n;i++){
      if(start+12>length)return;
      const kind=tag.getUint32(start);
      if(kind===0x70617261 && tag.getUint16(start+8)===0 && start+16<=length){
        const gamma=tag.getInt32(start+12)/65536;
        if(gamma<=0)return;
        result.push(x=>unit(x)**gamma);
        start+=16;
      } else if(kind===0x63757276) {
        const samples=tag.getUint32(start+8),base=start+12;
        if(samples>65536 || base+2*samples>length)return;
        const at=(index:number)=>tag.getUint16(base+index*2);
        if(samples===0)result.push(unit);
        else if(samples===1)result.push(x=>unit(x)**(at(0)/256));
        else result.push(x=>{
          const scaled=unit(x)*(samples-1),left=Math.min(samples-2,Math.floor(scaled));
          return (at(left)+(at(left+1)-at(left))*(scaled-left))/65535;
        });
        start=base+2*samples+2*(samples%2);
      } else return;
    }
    return result;
  }
  const a=curves(tag.getUint32(28),4),b=curves(tag.getUint32(12),3);
  const clut=tag.getUint32(24);
  if(!a || !b || clut<32 || clut%4 || clut+20>length)return;
  const precision=tag.getUint8(clut+16);
  const grid=Array.from({length:4},(_,i)=>tag.getUint8(clut+i));
  const base=clut+20;
  if((precision!==1 && precision!==2) || grid.some(n=>n<2) ||
    grid.reduce((p,n)=>p*n,precision*3)>length-base)return;
  return (ink:number[])=>{
    if(ink.length!==4||!ink.every(Number.isFinite))throw new Error('CMYK 分量无效。');
    const positions=grid.map((n,i)=>itemAt(a, i)(itemAt(ink, i))*(n-1));
    const lower=grid.map((n,i)=>Math.min(n-2,Math.floor(itemAt(positions, i))));
    const out=[0,0,0];
    for(let corner=0;corner<16;corner++){
      let index=0,weight=1;
      for(let i=0;i<4;i++){
        const upper=(corner>>i)&1,t=itemAt(positions, i)-itemAt(lower, i);
        weight*=upper?t:1-t;
        index=index*itemAt(grid, i)+itemAt(lower, i)+upper;
      }
      if(!weight)continue;
      for(let c=0;c<3;c++){
        const pos=base+(index*3+c)*precision;
        out[c]=itemAt(out, c)+weight*(precision===1?tag.getUint8(pos)/255:tag.getUint16(pos)/65535);
      }
    }
    const [l=0,u=0,v=0]=out.map((x,i)=>itemAt(b, i)(x));
    return labToRgb(d50,[l*100,u*255-128,v*255-128]);
  };
}
