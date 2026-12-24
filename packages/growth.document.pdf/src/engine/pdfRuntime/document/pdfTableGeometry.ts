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
import { object, itemAt, finite, isList } from '@mokrew/contracts/field-values';
type Fields=Record<string,unknown>;
const list=(value:unknown):Fields[]=>isList(value)?value.map(object):[];
const num=(value:unknown):number=>typeof value==='number'?value:0;

type Stroke={cross:number;start:number;end:number};
type Point=[number,number];
type Matrix=[number,number,number,number,number,number];
const identity:Matrix=[1,0,0,1,0,0];
function apply(matrix:Matrix,x:number,y:number):Point {
  const [a,b,c,d,e,f]=matrix;
  return [a*x+c*y+e,b*x+d*y+f];
}
function gridStrokes(data:Fields) {
  const horizontal:Stroke[]=[],vertical:Stroke[]=[];
  const tiles=new Set<string>(),filledRows:Stroke[]=[],filledColumns:Stroke[]=[];
  let matrix=identity;
  const stack:Matrix[]=[];
  let pending:[Point,Point][]=[];
  let previous:Point|undefined,start:Point|undefined;
  let rectangle=false;
  const clear=()=>{rectangle=false;pending=[];previous=undefined;start=undefined;};
  const point=(x:unknown,y:unknown)=>apply(matrix,num(x),num(y));
  for(const op of list(data.renderOps)) {
    switch(op.type) {
      case 'save': stack.push(matrix); break;
      case 'restore': matrix=stack.pop()??identity; break;
      case 'transform': {
        if(!isMatrix(op.matrix))return [];
        const [a,b,c,d,e,f]=op.matrix;
        const [p,q,r,s]=matrix;
        matrix=[p*a+r*b,q*a+s*b,p*c+r*d,q*c+s*d,...apply(matrix,e,f)];
        break;
      }
      case 'beginPath': clear(); break;
      case 'moveTo': previous=start=point(op.x,op.y); break;
      case 'lineTo': {
        const next=point(op.x,op.y);
        if(previous) pending.push([previous,next]);
        previous=next;
        break;
      }
      case 'curveTo': previous=point(op.x3,op.y3); break;
      case 'closePath': if(previous && start) pending.push([previous,start]); break;
      case 'rectangle': {
        const x=num(op.x),y=num(op.y),right=x+num(op.width),top=y+num(op.height);
        const corners=[point(x,y),point(right,y),point(right,top),point(x,top)];
        rectangle=!pending.length && corners.every(([x,y],i)=>{
          const next=itemAt(corners, (i+1)%4);
          return Math.abs(x-next[0])<.01 || Math.abs(y-next[1])<.01;
        });
        corners.forEach((corner,i)=>pending.push([corner,itemAt(corners, (i+1)%4)]));
        break;
      }
      case 'stroke':
      case 'fillStroke':
        for(const [[x,y],[endX,endY]] of pending) {
          if(Math.abs(endY-y)<=.6 && Math.abs(endX-x)>=8) horizontal.push({cross:y,start:Math.min(x,endX),end:Math.max(x,endX)});
          if(Math.abs(endX-x)<=.6 && Math.abs(endY-y)>=8) vertical.push({cross:x,start:Math.min(y,endY),end:Math.max(y,endY)});
        }
        clear();
        break;
      case 'fill':
        // Thin filled rectangles can be rules, but a shaded panel isn't a grid.
        if(pending.length===4) {
          const xs=pending.map(([p])=>p[0]),ys=pending.map(([p])=>p[1]);
          const l=Math.min(...xs),r=Math.max(...xs),t=Math.max(...ys),b=Math.min(...ys);
          if(rectangle && t-b>=8 && r-l>=8 && tiles.size<=512) {
            const key=tile(l,b,r,t);
            if(!tiles.has(key)){
              tiles.add(key);
              for(const cross of [t,b]) filledRows.push({cross,start:l,end:r});
              for(const cross of [l,r]) filledColumns.push({cross,start:b,end:t});
            }
          }
          if (t-b<=1.5 && r-l>=8) horizontal.push({cross:(t+b)/2,start:l,end:r});
          if (r-l<=1.5 && t-b>=8) vertical.push({cross:(r+l)/2,start:b,end:t});
        }
        clear();
        break;
      case 'endPath': clear(); break;
    }
  }
  const groups:{horizontal:Stroke[];vertical:Stroke[];tiles?:Set<string>}[]=[{horizontal:joined(horizontal),vertical:joined(vertical),tiles:undefined}];
  if(tiles.size>=4 && tiles.size<=512) groups.push({horizontal:joined(filledRows),vertical:joined(filledColumns),tiles});
  return groups;
}


function joined(source:Stroke[]) {
  const lines:Stroke[]=[];
  for (const line of source.sort((a,b)=>a.cross-b.cross||a.start-b.start)) {
    const last=lines.at(-1);
    if(last && Math.abs(last.cross-line.cross)<.5 && line.start<=last.end+.8 && line.end>=last.start-.8) {
      last.start=Math.min(last.start,line.start);
      last.end=Math.max(line.end,last.end);
    } else lines.push({...line});
  }
  return lines;
}

const tile=(...edges:number[])=>edges.map(e=>Math.round(e*2)).join('/');
type Item={text:string;x:number;y:number;width:number;height:number;transform?:unknown;shaped?:boolean;
  astSelection?:Fields; glyphs?:{start:number;end:number;origin?:number[];endPoint?:number[]}[]};
// Never divide a text operand by estimated character width. A rule must land on
// a native glyph boundary which is also a grapheme boundary, in source order.
const graphemes=new Intl.Segmenter(undefined,{granularity:'grapheme'});
function allocate<T extends Item>(item:T,xs:number[],row:T[][]) {
  const right=item.x+item.width;
  const first=xs.findIndex((x,i)=>i<row.length && item.x>=x-.6 && item.x<itemAt(xs, i+1)-.6);
  if(first<0 || right>itemAt(xs,xs.length-1)+.6 || item.width<0) return false;
  if(right<=itemAt(xs, first+1)+.6) {
    itemAt(row, first).push(item);
    return true;
  }
  const {glyphs,astSelection}=item;
  if(!glyphs?.length || item.shaped || !astSelection?.nodeId || typeof astSelection.start!=='number'
    || Number(astSelection.end)-astSelection.start!==item.text.length) return false;
  const legal=new Set(Array.from(graphemes.segment(item.text),g=>g.index));
  let column=first,from=0,left=item.x,priorEnd=0,lastX=item.x;
  const pieces:T[]=[];
  for(const glyph of glyphs){
    const x=glyph.origin?.[0],end=glyph.endPoint?.[0];
    if(x===undefined || end===undefined || !Number.isFinite(end) || !Number.isFinite(x)
      || end<=x || Math.abs(x-lastX)>.1 || glyph.start!==priorEnd || glyph.end<=priorEnd) return false;
    lastX=end;
    priorEnd=glyph.end;
    const edge=itemAt(xs, column+1);
    if(right>edge+.6 && end<edge-.5) continue;
    if(right>edge+.6 && (end>edge+.5 || !legal.has(priorEnd))) return false;
    if(right<=edge+.6 && priorEnd<item.text.length) continue;
    const start=astSelection.start+from,stop=astSelection.start+priorEnd;
    pieces.push({...item,text:item.text.slice(from,priorEnd),x:left,width:end-left,
      astSelection:{...astSelection,start,end:stop},editTarget:undefined,
      split:{basis:'glyph-and-grapheme',operand:astSelection,start,end:stop}});
    column++;
    from=priorEnd;
    left=end;
  }
  if(from!==item.text.length || Math.abs(right-lastX)>.1 || column>row.length || pieces.length<2) return false;
  pieces.forEach((part,i)=>itemAt(row, first+i).push(part));
  return true;
}
type Grid<T extends Item>={
  evidence:'ruled'|'filled'|'alignment'|'price-list';xs:number[];ys:number[];cells:T[][][];uncertain:T[];
};
function visibleLine(item:Item) {
  const m=item.transform;
  if(!isList(m))return true;
  const [a,b,c,d]=m;
  return finite(a)&&finite(b)&&finite(c)&&finite(d)&&a>0&&Math.abs(b)<.001&&Math.abs(c)<.001&&d>0;
}
const amount=/^(?:[$€£¥￥])?[(+-]?\d[\d,.]*[)%]?$/u;

export function pdfTableGrids<T extends Item>(data:Fields,raw:T[]):Grid<T>[] {
  const grids:Grid<T>[]=[];
  const text=raw.filter(item=>visibleLine(item)&&item.text.length);
  if(text.length>20000) return grids;
  const used=new Set<T>();
  for(const {horizontal,vertical,tiles} of gridStrokes(data)) {
    if(horizontal.length>512 || vertical.length>512) continue;
    for(const edge of horizontal.sort((a,b)=>b.cross-a.cross)) {
      const xs=[...new Set(vertical.filter(line=>line.cross>=edge.start-.6 && line.cross<=edge.end+.6
          && edge.cross>=line.start-.6 && edge.cross<=line.end+.6)
        .map(line=>Math.round(line.cross*2)/2))].sort((a,b)=>a-b);
      if(xs.length<3 || xs.length>65 || Math.abs(itemAt(xs, 0)-edge.start)>.8 || Math.abs(itemAt(xs,xs.length-1)-edge.end)>.8) continue;
      const ys=[...new Set(horizontal.filter(line=>line.cross<=edge.cross+.6 && Math.abs(line.start-edge.start)<=.8
        && Math.abs(line.end-edge.end)<=.8).map(line=>Math.round(line.cross*2)/2))].sort((a,b)=>b-a);
      if(ys.length<3 || ys.length>501 || Math.abs(itemAt(ys, 0)-edge.cross)>.8 || xs.some(x=>!vertical.some(line=>
        Math.abs(line.cross-x)<=.6 && line.start<=itemAt(ys,ys.length-1)+.8 && line.end>=itemAt(ys, 0)-.8))) continue;
      if(grids.some(grid=>itemAt(grid.xs, 0)<=itemAt(xs, 0) && itemAt(grid.xs,grid.xs.length-1)>=itemAt(xs,xs.length-1) &&
          itemAt(grid.ys, 0)>=itemAt(ys, 0) && itemAt(grid.ys,grid.ys.length-1)<=itemAt(ys,ys.length-1))) continue;
      // Reject partial tilings and large decorative panels surrounding smaller boxes.
      if(tiles && ((xs.length-1)*(ys.length-1)>tiles.size || !ys.slice(1).every((b,r)=>
        xs.slice(1).every((end,c)=>tiles.has(tile(itemAt(xs, c),b,end,itemAt(ys, r))))))) continue;
      const cells=Array.from({length:ys.length-1},()=>Array.from({length:xs.length-1},():T[]=>[]));
      const uncertain:T[]=[];
      const contributors:T[]=[];
      for(const item of text) {
        if(used.has(item)||item.x>=itemAt(xs,xs.length-1)||item.x+item.width<=itemAt(xs, 0)) continue;
        const y=item.y+Math.max(0,item.height)*.25;
        const row=ys.findIndex((top,i)=>i+1<ys.length&&y<top&&y>itemAt(ys, i+1));
        if(row<0) continue;
        contributors.push(item);
        if(!allocate(item,xs,itemAt(cells, row))) uncertain.push(item);
      }
      if(cells.filter(row=>row.filter(cell=>cell.some(item=>item.text.trim())).length>=2).length<2) continue;
      for(const item of contributors) used.add(item);
      grids.push({xs,ys,evidence:tiles?'filled':'ruled',cells,uncertain});
    }
  }
  const lines:T[][]=[];
  for(const item of text.filter(row=>row.text.trim()&&!used.has(row)).sort((a,b)=>b.y-a.y||a.x-b.x)) {
    const row=lines.at(-1);
    if(row && Math.abs(itemAt(row, 0).y-item.y)<=.3*item.height) row.push(item);
    else lines.push([item]);
  }
  for(const row of lines) row.sort((a,b)=>a.x-b.x);
  // Conservatively require a heading and two consecutive aligned numeric rows.
  // Two side-by-side paragraphs or a table of contents do not establish columns.
  for(let i=0;i+2<lines.length;i++) {
    const header=itemAt(lines, i),n=header.length;
    const prices=n===2 && /^(?:price|unit price|cost|amount|单价|价格|金额)$/iu.test(itemAt(header,1).text.trim());
    if((n<3 && !prices) || n>64 || !header.every(a=>/\p{L}/u.test(a.text))) continue;
    const data:T[][]=[];
    for(let j=i+1;j<lines.length && j<=i+500;j++){
      const cells=itemAt(lines, j),previous=itemAt(lines, j-1);
      if(cells.length!==n || (prices ? !/^[$€£¥￥]\d+(?:[.,]\d+)*$/u.test(itemAt(cells, 1).text.trim()) :
          cells.filter(c=>amount.test(c.text.trim())).length<2) ||
          itemAt(previous, 0).y-itemAt(cells, 0).y>Math.max(12,itemAt(cells, 0).height*(prices?4:3.5)) ||
          !cells.every((item,c)=>{
            const prior=itemAt(header,c),space=item.height*.6;
            return Math.min(Math.abs(item.x-prior.x),Math.abs(item.x+item.width-prior.x-prior.width))<=space &&
              (c===0 || itemAt(cells, c-1).x+itemAt(cells, c-1).width+space<item.x);
          })) break;
      data.push(cells);
    }
    if(data.length<2) continue;
    const rows=[header,...data];
    const left=header.map((_,c)=>Math.min(...rows.map(r=>itemAt(r, c).x)));
    const right=header.map((_,c)=>Math.max(...rows.map(r=>itemAt(r, c).x+itemAt(r, c).width)));
    if(left.some((value,c)=>c>0 && value<=itemAt(right, c-1))) continue;
    const unit=itemAt(header,0).height;
    const xs=[itemAt(left, 0)-unit*.5,...left.slice(1).map((x,i)=>(x+itemAt(right, i))/2),itemAt(right,right.length-1)+unit*.5];
    const ys=[itemAt(header,0).y+unit*1.2,...data.map((r,k)=>(itemAt(r, 0).y+itemAt(itemAt(rows,k),0).y)/2+unit*.3),itemAt(itemAt(rows,rows.length-1),0).y-unit*.45];
    grids.push({xs,ys,evidence:prices?'price-list':'alignment',cells:rows.map(line=>line.map(item=>[item])),uncertain:[]});
    i+=data.length;
  }
  return grids;
}
