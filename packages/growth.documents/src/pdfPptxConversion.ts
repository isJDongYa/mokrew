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
    for(const [i,page] of pages.entries()) {
      signal.throwIfAborted();
      const image=await source.render(id,page,signal);
      total+=image.bytes.byteLength;
      if(total>imageLimit || image.mimeType!=='image/png') throw new RangeError('转换后的页面图像总量超过 48 MiB，请缩小转换范围。');
      const slideId=structure.slides[i]?.id;
      if(typeof slideId!=='string') throw new Error('Missing native conversion slide');
      target.apply(editId,{kind:'presentation.addImage',slideId,name:'PDF · '+page+'.png',mimeType:image.mimeType,
        dataBase64:Buffer.from(image.bytes).toString('base64'),bounds:contain(dimensions,size(pageSizes[page-1]))});
    }
    const bytes=await target.serialize(editId,false);
    await target.open(open(reopenedId,filename,bytes));
    try {
      const final=presentation(await target.project(reopenedId,{},signal));
      const slides:{page:number; bounds:Bounds; image:DocumentAsset}[]=[];
      for(const [i,slide] of final.slides.entries()) {
        signal.throwIfAborted();
        const shape=list(slide.elements).find(item=>item.type==='image');
        const image=typeof shape?.resourceId==='string' ? await target.asset(reopenedId,shape.resourceId) : undefined;
        if(!image) throw new Error('Missing picture in generated native PPTX');
        const extent=fields(shape?.bounds);
        const x=extent.x,y=extent.y;
        if(typeof x!=='number' || typeof y!=='number') throw new Error('Missing slide picture origin');
        slides.push({page:pages[i]!,bounds:{x,y,...size(extent)},image});
      }
      return {filename,dimensions:final.dimensions,slides,bytes};
    } finally { target.close(reopenedId); }
  } finally { target.close(editId); }
}
