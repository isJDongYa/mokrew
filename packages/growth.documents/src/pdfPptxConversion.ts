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
import { isList, itemAt } from '@mokrew/contracts/field-values';
import {randomUUID} from 'node:crypto';
import {record} from '@mokrew/contracts/schema';
import type {DocumentAsset,DocumentEngine,OpenDocument} from '@mokrew/contracts/document-engine';

type PageSize = { width:number; height:number };
type Bounds = { x:number; y:number; width:number; height:number };
const fields=(value:unknown):Record<string,unknown>=>record(value,'Office conversion projection');
const list=(value:unknown)=>isList(value)?value.map(fields):[];
const size=(input:unknown):PageSize=>{
  const value=fields(input);
  if(typeof value.width!=='number' || !Number.isFinite(value.width) || value.width<=0
    || typeof value.height!=='number' || !Number.isFinite(value.height) || value.height<=0) {
    throw new Error('Invalid page or slide dimensions');
  }
  return {width:value.width,height:value.height};
};
const open=(id:string,name:string,bytes:Uint8Array):OpenDocument=>({id,name,bytes,history:[],cursor:0,cleanCursor:0});
const imageLimit=48*1024*1024;
const emfPerPoint=12_700;
function contain(canvas:PageSize,source:PageSize):Bounds {
  const scale=Math.min(canvas.width/source.width,canvas.height/source.height);
  const width=Math.round(source.width*scale),height=Math.round(source.height*scale);
  return {x:Math.round((canvas.width-width)/2),y:Math.round((canvas.height-height)/2),width,height};
}
function slideFitsPage(first:PageSize):PageSize {
  // ECMA-376 ST_SlideSizeCoordinate, an inch to 56 inches.
  const lower=914_400,upper=51_206_400;
  const longest=Math.max(first.width,first.height),shortest=Math.min(first.width,first.height);
  const scale=Math.min(upper/longest,Math.max(emfPerPoint,lower/shortest));
  return {width:Math.max(lower,Math.round(first.width*scale)),height:Math.max(lower,Math.round(first.height*scale))};
}
function presentation(value:unknown) {
  const projected=fields(fields(value).presentation);
  return {dimensions:size(projected.slideSize),slides:list(projected.slides)};
}

type Fields=Record<string,unknown>;
type Issue={page:number;index:number;bounds?:Bounds;reason:string};
type Preview={preview?:DocumentAsset;editableLabels?:number;page:number;bounds:Bounds;image?:DocumentAsset;model?:Fields;media?:{key:string;asset:DocumentAsset}[]};
const reason=(value:unknown)=>typeof value==='string'?value:'';
function scaleBounds(value:unknown,frame:Bounds,source:PageSize):Bounds{
  const b=fields(value);
  const x=frame.width/source.width,y=frame.height/source.height;
  return {x:frame.x+Math.round(Number(b.x)*x),y:frame.y+Math.round(Number(b.y)*y),
    width:Math.max(1,Math.round(Number(b.width)*x)),height:Math.max(1,Math.round(Number(b.height)*y))};
}

interface ConversionReport {
  mode: 'layers' | 'image' | 'editable';
  text: number;
  paths: number;
  pictures: number;
  rasterized: Issue[];
  omitted: Issue[];
  objects: {page:number;slideId:string;shapeId:string;kind:string;bounds:Bounds;index:number;selection?:unknown}[];
}
export async function convertPdfToPptx(source:DocumentEngine,id:string,target:DocumentEngine,
  blank:Uint8Array,filename:string,pages:number[],signal:AbortSignal,mode:unknown='layers') {
  if(mode!=='layers'&&mode!=='image'&&mode!=='editable')throw new Error('请选择整页图片或可编辑对象。');
  const report: ConversionReport = {mode,text:0,paths:0,pictures:0,rasterized:[],omitted:[],objects:[]};
  const data=fields(await source.project(id,{view:'pdf-output-input',pageLimit:0},signal));
  const pageSizes=list(data.pageSizes);
  if(!pages.length || pages.length>80 || pages.some(page=>!Number.isSafeInteger(page)||page<1||page>pageSizes.length)) {
    throw new RangeError('请选择 1 至 80 个有效 PDF 页码。');
  }
  const dimensions=slideFitsPage(size(pageSizes[itemAt(pages, 0)-1]));
  const editId=randomUUID(),reopenedId=randomUUID();
  await target.open(open(editId,filename,blank));
  try {
    target.apply(editId,{kind:'presentation.setSlideSize',...dimensions});
    for(let at=1;at<pages.length;at++) {
      signal.throwIfAborted();
      target.apply(editId,{kind:'presentation.addSlide',position:at,name:'PDF · '+pages[at]});
    }
    const structure=presentation(await target.project(editId,{},signal));
    if(structure.slides.length!==pages.length) throw new Error('Native PDF conversion slide creation failed');
    let total=0;
    const counts:number[]=[];
    for(const [i,page] of pages.entries()) {
      signal.throwIfAborted();
      const slideId=structure.slides[i]?.id;
      if(typeof slideId!=='string') throw new Error('Missing native conversion slide');
      if (mode === 'layers') {
        const sourceSize=size(pageSizes[page-1]);
        const bounds=contain(dimensions,sourceSize);
        const scale=bounds.height/sourceSize.height, sx=bounds.width/sourceSize.width;
        const result=fields(await source.project(id,{view:'pdf-pptx-layers',page,scale:scale/emfPerPoint},signal));
        if(!(result.bytes instanceof Uint8Array)) throw new Error('缺少 PDF 页面背景。');
        total+=result.bytes.byteLength;
        if(total>imageLimit) throw new RangeError('转换后的页面图像总量超过 48 MiB，请缩小转换范围。');
        const slide=itemAt(structure.slides, i);
        target.apply(editId,{kind:'presentation.addImage',slideId,name:'PDF · '+page+'.png',mimeType:'image/png',
          dataBase64:Buffer.from(result.bytes).toString('base64'),bounds});
        const labels=list(result.labels);
        counts.push(labels.length);
        let nextId=Math.max(1,...list(slide.elements).map(shape=>Number(shape.id)||0))+2;
        for(const label of labels) {
          signal.throwIfAborted();
          const {text,color,fontFamily,bold,italic}=label;
          const shapeId=String(nextId++),fontSize=Math.round(100*scale*Number(label.fontSize)/emfPerPoint)/100;
          target.apply(editId,{kind:'presentation.addTextShape',slideId,shapeId,name:'PDF · '+page+' · '+shapeId,
            bounds:{x:bounds.x+Math.round(sx*Number(label.x)),y:bounds.y+Math.round(scale*Number(label.y)),
              width:Math.max(1,Math.round(sx*Number(label.width))),height:Math.max(1,Math.round(scale*Number(label.height)))},
            paragraphs:[{alignment:'left',runs:[{text,color,fontFamily,fontSize,bold,italic}]}]});
          target.apply(editId,{kind:'presentation.setTextBoxProperties',slideId,shapeId,
            properties:{anchor:'top',wrap:'none',leftInset:0,topInset:0,rightInset:0,bottomInset:0}});
        }
        report.text+=labels.length;
        report.pictures++;
        continue;
      }
      const sheet=size(pageSizes[page-1]);
      const frame=contain(dimensions,sheet);
      const projected=mode==='editable'?fields(await source.project(id,{view:'pdf-output-input',page,slideObjects:true},signal)):
        {objects:[{kind:'page',index:0,bounds:{x:0,y:0,...sheet},reason:'fixed-layout'}],omitted:[]};
      for(const row of list(projected.omitted))report.omitted.push({page,index:Number(row.index),reason:reason(row.reason)});
      const objects=list(projected.objects);
      for(const [position,item] of objects.entries()){
        signal.throwIfAborted();
        const kind=String(item.kind),index=Number(item.index);
        const shapeId=String(position+2);
        const bounds=scaleBounds(item.bounds,frame,sheet);
        const named={slideId,shapeId,name:'PDF · '+page+' · '+kind+' '+(index+1),bounds};
        if(kind==='text'){
          const text=reason(item.text),font=reason(item.font).replace(/^[A-Z]{6}\+/u,'');
          const run={text,fontSize:Math.max(1,Math.min(400,Number(item.fontSize)*frame.height/sheet.height/emfPerPoint)),
            color:item.color,bold:/bold|black/iu.test(font),italic:/italic|oblique/iu.test(font),
            ...(font?{fontFamily:font.replace(/[-,](Bold|Italic|Oblique|Regular).*$/iu,'')}:{} )};
          // The target engine uses the standard DrawingML insets, in EMU.
          const horizontal=91440,vertical=45720;
          bounds.x-=horizontal;bounds.y-=vertical;
          bounds.width+=2*horizontal+Math.round(bounds.width*.04);
          bounds.height+=2*vertical+Math.round(bounds.height*.25);
          target.apply(editId,{kind:'presentation.addTextShape',...named,paragraphs:[{runs:[run]}]});
          report.text++;
        }else if(kind==='rectangle'){
          target.apply(editId,{kind:'presentation.addShape',...named,preset:'rect',fill:item.fill,line:item.line});
          report.paths++;
        }else if(kind==='line'){
          target.apply(editId,{kind:'presentation.addConnector',...named,preset:'straightConnector1',line:item.line,
            flipHorizontal:item.flipHorizontal,flipVertical:item.flipVertical});
          report.paths++;
        }else{
          const image=kind==='page'?await source.render(id,page,signal):kind==='raster'?
            {mimeType:'image/png',bytes:Buffer.from(reason(item.base64),'base64')}:await source.asset(id,reason(item.resourceId));
          if(!image||!['image/png','image/jpeg'].includes(image.mimeType)){
            report.omitted.push({page,index,bounds,reason:'unavailable-image-codec'});continue;
          }
          total+=image.bytes.byteLength;
          if(total>imageLimit)throw new RangeError('转换后的页面图像总量超过 48 MiB，请缩小转换范围。');
          const ext=image.mimeType==='image/png'?'.png':'.jpg';
          target.apply(editId,{kind:'presentation.addImage',...named,name:mode==='image'?'PDF · '+page+ext:named.name+ext,
            mimeType:image.mimeType,dataBase64:Buffer.from(image.bytes).toString('base64')});
          if(kind==='picture')report.pictures++;
          else report.rasterized.push({page,index,bounds,reason:reason(item.reason)});
        }
        report.objects.push({page,slideId,shapeId,kind,bounds,index,selection:item.selection});
      }
    }
    const bytes=await target.serialize(editId,false);
    await target.open(open(reopenedId,filename,bytes));
    try {
      const final=presentation(await target.project(reopenedId,{},signal));
      const slides:Preview[]=[];
      for(const [i,slide] of final.slides.entries()) {
        signal.throwIfAborted();
        const elements=list(slide.elements);
        const expected=report.objects.filter(row=>row.slideId===slide.id);
        if(mode==='layers' ? elements.length!==1+itemAt(counts, i) || elements[0]?.type!=='image'
          : elements.length!==expected.length||elements.some((item,index)=>item.id!==expected[index]?.shapeId))
          throw new Error('PPTX 副本重开后对象数量或叠放顺序发生变化。');
        if(mode==='editable'){
          const media: NonNullable<Preview['media']> = [];
          for(const entry of elements)if(typeof entry.resourceId==='string'){
            const asset=await target.asset(reopenedId,entry.resourceId);
            if(!asset)throw new Error('Missing editable slide image');
            media.push({key:entry.resourceId,asset});
          }
          slides.push({page:itemAt(pages, i),bounds:contain(dimensions,size(pageSizes[itemAt(pages, i)-1])),model:slide,media});
          continue;
        }
        const shape=list(slide.elements).find(item=>item.type==='image');
        const image=typeof shape?.resourceId==='string' ? await target.asset(reopenedId,shape.resourceId) : undefined;
        if(!image) throw new Error('Missing picture in generated native PPTX');
        const extent=fields(shape?.bounds);
        const x=extent.x,y=extent.y;
        if(typeof x!=='number' || typeof y!=='number') throw new Error('Missing slide picture origin');
        const editableLabels=counts[i]??0;
        let preview:DocumentAsset|undefined;
        if(editableLabels) {
          const rendered=fields(await target.project(reopenedId,{view:'pptx-agent-page',selector:{page:i+1,width:1024}},signal));
          if(!(rendered.bytes instanceof Uint8Array))throw new Error('无法读取转换后的幻灯片预览。');
          preview={bytes:rendered.bytes,mimeType:'image/png'};
        }
        slides.push({page:itemAt(pages, i),bounds:{x,y,...size(extent)},image,...(preview !== undefined && { preview }),editableLabels});
      }
      return {filename,dimensions:final.dimensions,slides,bytes,report};
    } finally { target.close(reopenedId); }
  } finally { target.close(editId); }
}
