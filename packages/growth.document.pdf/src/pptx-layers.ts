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
import { itemAt, numbers, isList } from '@mokrew/contracts/field-values';
import {record} from '@mokrew/contracts/schema';

type Fields=Record<string,unknown>;
type Label={text:string;x:number;y:number;width:number;height:number;color:string;
  fontFamily:string;fontSize:number;bold:boolean;italic:boolean};
const rows=(list:unknown):Fields[]=>isList(list)?list.map(value=>record(value,'PDF page component')):[];
const textState=new Set(['beginText','endText','showGlyphRun','setFillColor','setStrokeColor','save','restore']);

// Promote only unambiguous, visible foreground runs from the current page
// projection. Leave clipped, rotated, obscured and non-native glyphs in the
// raster. A run must have exactly one matching source and one paint operation.
export function pdfPptxLayers(page:Fields,scale:number) {
  const items=rows(page.textItems),ops=rows(page.renderOps);
  const flat={background:page,labels:[]};
  const [x0,y0]=isList(page.cropBox)?page.cropBox:[0,0];
  if(page.rotation || x0 || y0 || page.userUnit!==1 || rows(page.annotations).length
    || !items.length || items.length>256 || !Number.isFinite(scale) || scale<=0) return flat;
  const index=new Map<string,Fields|null>();
  const key=(x:unknown,y:unknown)=>Number(x).toFixed(3)+','+Number(y).toFixed(3);
  for(const item of items) {
    const at=key(item.x,item.y);
    index.set(at,index.has(at)?null:item);
  }
  const excluded=new Set<number>(),labels:Label[]=[];
  if(ops.some(op=>/clip|mask|group|pattern|blend|opacity/iu.test(String(op.type))))return flat;
  for(let i=ops.length-1;i>=0;i--) {
    const op=itemAt(ops, i);
    if(!textState.has(String(op.type)))break;
    if(op.type!=='showGlyphRun') continue;
    if(op.renderingMode!==0||!isList(op.glyphs))break;
    const glyphs=op.glyphs;
    const item=index.get(key(glyphs[5],glyphs[6]));
    if(!item?.astSelection || !item.editTarget || !item.paintsVisibleInk || !item.editorAppearance
      || typeof item.text!=='string'||!item.text.trim() || /[\u0000-\u001f\ufffd]/u.test(item.text)
      || glyphs.length<Array.from(item.text.replace(/\s/gu,'')).length*7||glyphs.length>Array.from(item.text).length*7 || !isList(item.transform)
      || item.transform.slice(0,4).join(',')!=='1,0,0,1')break;
    const {text}=item;
    const {fontName,color,opacity,spacing,bold,italic}=record(item.editorAppearance,'PDF text appearance');
    if(typeof fontName!=='string'|| !fontName || /[\u0000-\u001f]/u.test(fontName) || fontName.length>128
      || opacity!==1 || spacing || !numbers(color)||color.length!==3 ||
      color.some(n=>typeof n!=='number'||!(n>=0&&n<=1))) break;
    const x=Number(item.x),baseline=Number(item.y),width=Number(item.width),fontSize=Number(item.fontSize);
    const height=fontSize*1.3, y=Number(page.height)-baseline-fontSize;
    if(!(x>=0&&y>=0&&width>0&&x+width<=Number(page.width)&&y+height<=Number(page.height)
      &&fontSize*scale>=1&&fontSize*scale<=400))break;
    const fontFamily=fontName.replace(/^[A-Z]{6}\+/u,'').replace(/[-,](Bold|Italic|Oblique|Regular)+$/iu,'');
    if(!fontFamily)break;
    labels.unshift({text,x,y,width,height,fontFamily,fontSize,bold:bold===true,italic:italic===true,
      color:'#'+color.map(n=>Math.round(n*255).toString(16).padStart(2,'0')).join('')});
    excluded.add(i);
    index.delete(key(x,baseline));
  }
  return labels.length?{background:{...page,renderOps:ops.filter((_,i)=>!excluded.has(i))},labels}:flat;
}
