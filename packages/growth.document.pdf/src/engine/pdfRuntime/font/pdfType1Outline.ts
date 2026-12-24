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
import { isMatrix } from '@mokrew/contracts/pdf-values';
import { pdfPredefinedEncodingNames } from './pdfStandardEncodingTables.js';

type Point = [number,number];
type Outline = (
  { type:'moveTo'|'lineTo'; x:number; y:number } |
  { type:'curveTo'; x1:number; y1:number; x2:number; y2:number; x3:number; y3:number } |
  { type:'closePath' }
)[];

function coordinate(data: Uint8Array, index: number): { number:number; extra:number } | undefined {
  const first=data[index];
  if (first===undefined) return;
  if (first<=246) return { number:first-139, extra:0 };
  if (first<255 && index+1<data.length) {
    const next=data[index+1];
    if(next===undefined)return;
    return { number:first<251 ? (first-247)*256+next+108 : (251-first)*256-next-108, extra:1 };
  }
  if (first===255 && index+4<data.length) {
    const number=new DataView(data.buffer,data.byteOffset+index+1,4).getInt32(0);
    return { number,extra:4 };
  }
  return undefined;
}

function interpret(programs: Uint8Array[], index: number, subrs: Map<number,Uint8Array>,
  names: Map<string,number>, offset: Point = [0,0], depth = 0): Outline | null {
  const program=programs[index];
  if (!program || depth>4) return null;
  const stack: number[]=[];
  const otherResults: number[]=[];
  const path: Outline=[];
  let [x,y]=offset;
  let open=false;
  let flex: Point[]|undefined;
  let operations=0;
  const close=()=>{ if(open) path.push({type:'closePath'}); open=false; };
  function move(delta: Point) {
    x+=delta[0]; y+=delta[1];
    if (flex) { flex.push([x,y]); return; }
    close(); path.push({type:'moveTo',x,y}); open=true;
  }
  function line(dx: number, dy: number) {
    x+=dx; y+=dy; path.push({type:'lineTo',x,y}); open=true;
  }
  function curve(first: Point, second: Point, last: Point) {
    path.push({type:'curveTo',x1:first[0],y1:first[1],x2:second[0],y2:second[1],x3:last[0],y3:last[1]});
    [x,y]=last;
    open=true;
  }
  function execute(bytes: Uint8Array, subrDepth: number): boolean {
    if (subrDepth>16) return false;
    for (let i=0;i<bytes.length;i++) {
      if (++operations>65_536) return false;
      const opcode=bytes[i];
      if(opcode===undefined)return false;
      if (opcode>=32) {
        const value=coordinate(bytes,i);
        if (!value || stack.length>=32) return false;
        stack.push(value.number); i+=value.extra; continue;
      }
      if (opcode===10) {
        const subroutine=subrs.get(stack.pop() ?? -1);
        if (!subroutine || !execute(subroutine,subrDepth+1)) return false;
        continue;
      }
      if (opcode===11) return subrDepth>0;
      if (opcode===14) { close(); return true; }
      if (opcode===12) {
        const escape=bytes[++i];
        if (escape===12) {
          const divisor=stack.pop(); const dividend=stack.pop();
          if (!divisor || dividend===undefined) return false;
          stack.push(dividend/divisor); continue;
        }
        if (escape===17) {
          const result=otherResults.shift();
          if (result===undefined) return false;
          stack.push(result); continue;
        }
        if (escape===16) {
          const action=stack.pop(); const argc=stack.pop();
          if (argc===undefined || !Number.isInteger(argc) || argc<0 || argc>stack.length) return false;
          const args=stack.splice(stack.length-argc);
          if (action===1) flex=[];
          else if (action===0) {
            if (!flex || flex.length<6) return false;
            const [a,b,c,d,e,f]=flex.slice(-6);
            if(!a || !b || !c || !d || !e || !f)return false;
            curve(a,b,c);
            curve(d,e,f);
            flex=undefined;
            otherResults.push(x-offset[0],y-offset[1]);
          } else if (action===3 && args.length===1 && args[0]!==undefined) otherResults.push(args[0]);
          else if (action!==2) return false;
          continue;
        }
        if (escape===7 || escape===33) {
          if (stack[0]===undefined || stack[1]===undefined) return false;
          x=offset[0]+stack[0]; y=offset[1]+stack[1];
        } else if (escape===6) {
          if (stack.length!==5) return false;
          const [asb,dx,dy,base,accent]=stack;
          if(asb===undefined || dx===undefined || dy===undefined || base===undefined || accent===undefined)return false;
          const encoding=pdfPredefinedEncodingNames.StandardEncoding;
          const baseIndex=names.get(encoding[base] ?? '');
          const markIndex=names.get(encoding[accent] ?? '');
          if (baseIndex===undefined || markIndex===undefined) return false;
          const basePath=interpret(programs,baseIndex,subrs,names,offset,depth+1);
          const mark=interpret(programs,markIndex,subrs,names,[x+dx-asb,y+dy],depth+1);
          if (!basePath || !mark) return false;
          path.push(...basePath,...mark); return true;
        } else if (escape!==0 && escape!==1 && escape!==2) return false;
        stack.length=0; continue;
      }
      const [a=0,b=0,c=0,d=0,e=0,f=0]=stack;
      if (opcode===13 && stack.length===2) { x=offset[0]+a; y=offset[1]; }
      else if (opcode===4 && stack.length===1) move([0,a]);
      else if (opcode===22 && stack.length===1) move([a,0]);
      else if (opcode===21 && stack.length===2) move([a,b]);
      else if (opcode===5 && stack.length===2) line(a,b);
      else if (opcode===6 && stack.length===1) line(a,0);
      else if (opcode===7 && stack.length===1) line(0,a);
      else if (opcode===8 && stack.length===6) curve([x+a,y+b],[x+a+c,y+b+d],[x+a+c+e,y+b+d+f]);
      else if (opcode===30 && stack.length===4) curve([x,y+a],[x+b,y+a+c],[x+b+d,y+a+c]);
      else if (opcode===31 && stack.length===4) curve([x+a,y],[x+a+b,y+c],[x+a+b,y+c+d]);
      else if (opcode===9) close();
      else if (opcode!==1 && opcode!==3) return false;
      stack.length=0;
    }
    return false;
  }
  return execute(program,0) ? path : null;
}

export function pdfType1Outline(programs: Uint8Array[], index: number, subrs: Map<number,Uint8Array>,
  names: Map<string,number>, matrix: number[]): Outline | null {
  const path=interpret(programs,index,subrs,names);
  if (!path || !isMatrix(matrix)) return null;
  const [a,b,c,d,e,f]=matrix;
  const apply=(x: number,y: number): Point=>[(a*x+c*y+e)*1000,(b*x+d*y+f)*1000];
  return path.map(op=>{
    if (op.type==='closePath') return op;
    if (op.type==='curveTo') {
      const [x1,y1]=apply(op.x1,op.y1), [x2,y2]=apply(op.x2,op.y2), [x3,y3]=apply(op.x3,op.y3);
      return {type:op.type,x1,y1,x2,y2,x3,y3};
    }
    const [x,y]=apply(op.x,op.y);
    return {type:op.type,x,y};
  });
}
