import {randomUUID} from 'node:crypto';
import {record} from '@mokrew/contracts/schema';
import type {DocumentAsset,DocumentEngine,OpenDocument} from '@mokrew/contracts/document-engine';

type PageSize = { width:number; height:number };
type Bounds = { x:number; y:number; width:number; height:number };
const fields=(value:unknown):Record<string,unknown>=>record(value,'Office conversion projection');
const list=(value:unknown)=>Array.isArray(value)?value.map(fields):[];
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

export async function convertPdfToPptx(source:DocumentEngine,id:string,target:DocumentEngine,
  blank:Uint8Array,filename:string,pages:number[],signal:AbortSignal) {
  const data=fields(await source.project(id,{view:'workbench',pageLimit:0},signal));
  const pageSizes=list(data.pageSizes);
  if(!pages.length || pages.length>80 || pages.some(page=>!Number.isSafeInteger(page)||page<1||page>pageSizes.length)) {
    throw new RangeError('请选择 1 至 80 个有效 PDF 页码。');
  }
  const dimensions=slideFitsPage(size(pageSizes[pages[0]!-1]));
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
      const sourceSize=size(pageSizes[page-1]);
      const bounds=contain(dimensions,sourceSize);
      const scale=bounds.height/sourceSize.height, sx=bounds.width/sourceSize.width;
      const result=fields(await source.project(id,{view:'pdf-pptx-layers',page,scale:scale/emfPerPoint},signal));
      if(!(result.bytes instanceof Uint8Array)) throw new Error('缺少 PDF 页面背景。');
      total+=result.bytes.byteLength;
      if(total>imageLimit) throw new RangeError('转换后的页面图像总量超过 48 MiB，请缩小转换范围。');
      const slide=structure.slides[i]!,slideId=slide.id;
      if(typeof slideId!=='string') throw new Error('Missing native conversion slide');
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
    }
    const bytes=await target.serialize(editId,false);
    await target.open(open(reopenedId,filename,bytes));
    try {
      const final=presentation(await target.project(reopenedId,{},signal));
      const slides:{page:number; bounds:Bounds; image:DocumentAsset; preview?:DocumentAsset; editableLabels:number}[]=[];
      for(const [i,slide] of final.slides.entries()) {
        signal.throwIfAborted();
        const shape=list(slide.elements).find(item=>item.type==='image');
        const image=typeof shape?.resourceId==='string' ? await target.asset(reopenedId,shape.resourceId) : undefined;
        if(!image) throw new Error('Missing picture in generated native PPTX');
        const extent=fields(shape?.bounds);
        const x=extent.x,y=extent.y;
        if(typeof x!=='number' || typeof y!=='number') throw new Error('Missing slide picture origin');
        const editableLabels=counts[i]!;
        let preview:DocumentAsset|undefined;
        if(editableLabels) {
          const rendered=fields(await target.project(reopenedId,{view:'pptx-agent-page',selector:{page:i+1,width:1024}},signal));
          if(!(rendered.bytes instanceof Uint8Array))throw new Error('无法读取转换后的幻灯片预览。');
          preview={bytes:rendered.bytes,mimeType:'image/png'};
        }
        slides.push({page:pages[i]!,bounds:{x,y,...size(extent)},image,preview,editableLabels});
      }
      return {filename,dimensions:final.dimensions,slides,bytes};
    } finally { target.close(reopenedId); }
  } finally { target.close(editId); }
}
