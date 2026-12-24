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
import type { SKRSContext2D } from '@napi-rs/canvas';
import type { PptxMathProjection } from '../ast/mathSelection.js';

// Locations are relative to the surrounding line baseline, in text layout
// units. Keep a formula atomic for line breaking, selection and clipping.
type Node = PptxMathProjection['ast'];
type Atom = { x:number; y:number; text:string; font:string; advance:number; ascent:number; descent:number;
  stretch?:number; role?:'left'|'right'|'separator'|'operator'|'lower'|'upper' };
type Rule = { x:number; y:number; width:number; height:number; kind:'fraction'|'radical'|'bar' };
type Box = { width:number; ascent:number; descent:number; text:Atom[]; rules:Rule[] };
const empty = ():Box => ({width:0,ascent:0,descent:0,text:[],rules:[]});
const children = (node:Node) => node.children.filter((item):item is Node =>
  item.kind === 'element' && !item.name.endsWith('Pr'));

function property(node:Node,name:string,otherwise='') {
  const group=node.children.find((n):n is Node=>n.kind==='element'&&n.name===node.name+'Pr');
  const value=group?.children.find((n):n is Node=>n.kind==='element'&&n.name===name);
  return value?value.attributes.find(a=>a.name==='val')?.value??'true':otherwise;
}
function enabled(node:Node,name:string,initial=false){
  return !['off','0','false'].includes(property(node,name,String(initial)));
}

function put(target:Box, box:Box, x:number, y:number) {
  target.width = Math.max(target.width,x+box.width);
  target.ascent = Math.max(target.ascent,box.ascent-y);
  target.descent = Math.max(target.descent,box.descent+y);
  for (const item of box.text) target.text.push({...item,x:x+item.x,y:y+item.y});
  for (const item of box.rules) target.rules.push({...item,x:x+item.x,y:y+item.y});
}

export function layoutMath(ctx:SKRSContext2D, math:PptxMathProjection, font:string, size:number, limits:Set<string>) {
  let remaining = 4096;
  function layout(node:Node|undefined, em:number, depth:number):Box {
    if (!node) return empty();
    if (--remaining < 0 || depth > 48) throw new RangeError('公式层次或节点过多。');
    const items = children(node);
    const part = (name:string, scale=1) => layout(items.find(n=>n.name===name),em*scale,depth+1);
    const out = empty();
    function leaf(text:string, height = em) {
      const face = font.replace(/[\d.]+px/u,height+'px');
      ctx.font=face;
      const m=ctx.measureText(text);
      return {width:m.width,ascent:Math.max(height*.72,m.actualBoundingBoxAscent || 0),
        descent:Math.max(height*.18,m.actualBoundingBoxDescent || 0),text:[{x:0,y:0,text,font:face,advance:m.width,ascent:m.actualBoundingBoxAscent,descent:m.actualBoundingBoxDescent}],rules:[]};
    }
    // Stretch only the visible ink vertically. Growing the entire font
    // also widens the two fences and can push the last column off the line.
    function symbol(text:string,role:Atom['role'],top:number,bottom:number,grow:boolean,height=em):Box {
      if(!text)return empty();
      const glyph:Box=leaf(text,height), item=itemAt(glyph.text, 0);
      const extent=item.ascent+item.descent;
      const stretch=grow&&extent>0?Math.max(1,(bottom-top)/extent):1;
      if (role !== undefined) item.role=role;
      item.stretch=stretch;
      item.ascent*=stretch;
      item.descent*=stretch;
      item.y=(top+bottom+item.ascent-item.descent)/2;
      glyph.ascent=Math.max(0,item.ascent-item.y);
      glyph.descent=Math.max(0,item.descent+item.y);
      return glyph;
    }
    if (node.name==='t') return leaf(node.children.map(n=>n.kind==='text'?n.text:'').join(''));
    if (node.name==='f') {
      const a=part('num',.82), b=part('den',.82), axis=-em*.24;
      const width=Math.max(a.width,b.width)+.32*em;
      put(out,a,(width-a.width)/2,axis-.16*em-a.descent);
      put(out,b,(width-b.width)/2,axis+.16*em+b.ascent);
      out.width=width;
      out.rules.push({kind:'fraction',x:.04*em,y:axis-.028*em,width:width-.08*em,height:.056*em});
    } else if (['sSup','sSub','sSubSup','sPre'].includes(node.name)) {
      const base=part('e'), sup=part('sup',.68), sub=part('sub',.68);
      const before=node.name==='sPre', x=before?0:base.width+.04*em;
      put(out,base,before?Math.max(sup.width,sub.width)+.04*em:0,0);
      if (sup.width) put(out,sup,x,-Math.max(em*.46,base.ascent-.25*em));
      if (sub.width) put(out,sub,x,Math.max(em*.28,base.descent+.12*em));
    } else if (node.name==='rad') {
      const base=part('e'), degree=part('deg',.52);
      const radical=leaf('√',Math.max(em,base.ascent+base.descent+.16*em));
      const indent=Math.max(0,degree.width-.25*em);
      if (degree.width) put(out,degree,0,-.42*em);
      put(out,radical,indent,0);
      put(out,base,indent+radical.width,0);
      out.ascent=Math.max(out.ascent,base.ascent+.16*em);
      out.rules.push({kind:'radical',x:indent+radical.width-.06*em,y:-out.ascent,width:base.width+.1*em,height:.05*em});
    } else if(node.name==='bar'){
      const body=part('e');
      put(out,body,0,0);
      const below=property(node,'pos')==='bot';
      const thickness=.052*em;
      const y=below?body.descent+.05*em:-body.ascent-.05*em-thickness;
      out.rules.push({kind:'bar',x:0,y,width:body.width,height:thickness});
      out.ascent=Math.max(out.ascent,-y);
      out.descent=Math.max(out.descent,y+thickness);
    } else if(node.name==='d'){
      const entries=items.filter(c=>c.name==='e').map(c=>layout(c,em,depth+1));
      const axis=-.24*em;
      let top=-Math.max(.72*em,...entries.map(c=>c.ascent))-.07*em;
      let bottom=Math.max(.18*em,...entries.map(c=>c.descent))+.07*em;
      if(property(node,'shp')!=='match'){
        const half=Math.max(axis-top,bottom-axis);
        top=axis-half;bottom=axis+half;
      }
      const grow=enabled(node,'grow',true);
      const fence=(key:string,defaultChar:string,role:Atom['role'])=>{
        const glyph=symbol(property(node,key,defaultChar),role,top,bottom,grow);
        put(out,glyph,out.width,0);
      };
      fence('begChr','(','left');
      for(const [index,entry] of entries.entries()){
        if(index)fence('sepChr','|','separator');
        put(out,entry,out.width+.08*em,0);
        out.width+=.08*em;
      }
      fence('endChr',')','right');
    } else if(node.name==='nary'){
      const base=part('e'),upper=enabled(node,'supHide')?empty():part('sup',.68);
      const lower=enabled(node,'subHide')?empty():part('sub',.68);
      for(const item of upper.text)item.role??='upper';
      for(const item of lower.text)item.role??='lower';
      const half=Math.max(.68*em,base.ascent-.24*em,base.descent+.24*em);
      const op=symbol(property(node,'chr','∫'),'operator',-.24*em-half,-.24*em+half,enabled(node,'grow',true),1.36*em);
      const centered=property(node,'limLoc')==='undOvr';
      const width=centered?Math.max(op.width,upper.width,lower.width):op.width;
      const x=(limit:Box)=>centered?(width-limit.width)/2:width+.04*em;
      put(out,op,(width-op.width)/2,0);
      if(upper.width)put(out,upper,x(upper),centered?-op.ascent-.08*em-upper.descent:-op.ascent+.2*em);
      if(lower.width)put(out,lower,x(lower),centered?op.descent+.08*em+lower.ascent:op.descent);
      put(out,base,out.width+.17*em,0);
    } else if (node.name==='m') {
      const rows=items.filter(x=>x.name==='mr').map(row=>children(row).filter(x=>x.name==='e').map(cell=>layout(cell,em*.9,depth+1)));
      const widths:number[]=[];
      for(const row of rows) row.forEach((cell,i)=>{widths[i]=Math.max(widths[i]??.45*em,cell.width)});
      const heights=rows.map(row=>({up:Math.max(em*.7,...row.map(c=>c.ascent)),down:Math.max(em*.2,...row.map(c=>c.descent))}));
      let y=-heights.reduce((h,v)=>h+v.up+v.down+em*.22,0)/2-em*.12;
      rows.forEach((row,i)=>{
        let x=0;
        const h=itemAt(heights, i);
        row.forEach((cell,j)=>{
          put(out,cell,x+(itemAt(widths, j)-cell.width)/2,y+h.up);
          x+=itemAt(widths, j)+.55*em;
        });
        y+=h.up+h.down+.22*em;
      });
    } else {
      if (!['r','num','den','deg','sub','sup','oMath','oMathPara','e'].includes(node.name))
        limits.add('math-approximation:'+node.name);
      for (const item of items) put(out,layout(item,em,depth+1),out.width,0);
    }
    return out;
  }
  ctx.save();
  try {
    ctx.letterSpacing='0px';
    return layout(math.ast,size,0);
  } finally { ctx.restore() }
}

export function drawMath(ctx:SKRSContext2D, box:Box, x:number, baseline:number) {
  ctx.save();
  ctx.letterSpacing='0px';
  for (const item of box.text) {
    ctx.font=item.font;
    if(item.stretch&&item.stretch!==1){
      ctx.save();
      ctx.translate(x+item.x,baseline+item.y);
      ctx.scale(1,item.stretch);
      ctx.fillText(item.text,0,0);
      ctx.restore();
    }else ctx.fillText(item.text,x+item.x,baseline+item.y);
  }
  for (const rule of box.rules) ctx.fillRect(x+rule.x,baseline+rule.y,rule.width,rule.height);
  ctx.restore();
}
