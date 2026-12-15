import { zlibSync } from 'fflate';
import { pictureSurface } from './pptx-picture-batch.js';
import { applyPictureMask,type Background,type Stroke } from './sheet-picture-mask.js';
import type { Fields } from './office-ribbon.js';

export type ImageEffect={label:string;paint:(ctx:CanvasRenderingContext2D)=>void|Promise<void>};
export type Encoded={mime:string;base64:string};
export type Source=Encoded&{id:string;name:string;cell:string;bitmap:ImageBitmap;rotation:number};
export type PictureMode='all'|'quality'|'each'|'total'|'compress'|'resize'|'crop'|'correct'|'rotate'|'mask'|'text'|'watermark'|'effect'|'cutout'|'repair';
export type Settings={
  mode:PictureMode;degrees:number;mirrorX:boolean;mirrorY:boolean;
  width:number;height:number;scale:number;lock:boolean;byHeight:boolean;x:number;y:number;
  quality:number;dpi:number;target:number;
  text:string;size:number;font:string;color:string;opacity:number;position:string;
  watermark?:ImageBitmap;strokes?:Stroke[];background?:Background;effect?:ImageEffect;
};
export type Result=Encoded&{width:number;height:number;bytes:number;commands:Fields[];met:boolean};
export const pictureBytes=(encoded:Encoded)=>Math.floor(encoded.base64.replace(/=+$/u,'').length*3/4);
const count=(x:number)=>Math.max(1,Math.round(x));
const bound=(v:number)=>Math.max(0,Math.min(1,v));
function surface(width:number,height:number){
  if(!Number.isFinite(width)||!Number.isFinite(height)||width<=0||height<=0||width>8192||height>8192||width*height>16_777_216)
    throw new Error('请将图片控制在 1600 万像素以内，每边不超过 8192 像素。');
  const context=pictureSurface(count(width),count(height));
  context.imageSmoothingQuality='high';
  return context;
}

// Canvas PNGs can carry substantial overhead for tiny icons. A plain RGB
// stream also avoids the JPEG header floor for sub-kilobyte targets.
const crc=Uint32Array.from({length:256},(_,i)=>{
  let n=i;for(let j=0;j<8;j++)n=(n>>>1)^((n&1)?0xedb88320:0);return n;
});
function pngChunk(name:string,data:Uint8Array){
  const bytes=new Uint8Array(12+data.length),view=new DataView(bytes.buffer);
  view.setUint32(0,data.length);bytes.set(new TextEncoder().encode(name),4);bytes.set(data,8);
  let sum=0xffffffff;
  for(let i=4;i<bytes.length-4;i++)sum=crc[(sum^bytes[i]!)&255]!^(sum>>>8);
  view.setUint32(bytes.length-4,sum^0xffffffff);
  return bytes;
}
function compactPng(ctx:CanvasRenderingContext2D){
  const {width,height}=ctx.canvas;
  const data=ctx.getImageData(0,0,width,height).data;
  let channels=3;
  for(let i=3;i<data.length;i+=4)if(data[i]!==255){channels=4;break}
  const header=new Uint8Array(13),view=new DataView(header.buffer);
  view.setUint32(0,width);view.setUint32(4,height);header[8]=8;header[9]=channels===3?2:6;
  const pixels=new Uint8Array((width*channels+1)*height);
  for(let row=0,out=0,k=0;row<height;row++){
    pixels[out++]=0;
    for(let col=0;col<width;col++,k+=4)for(let c=0;c<channels;c++)pixels[out++]=data[k+c]!;
  }
  const parts=[new Uint8Array([137,80,78,71,13,10,26,10]),pngChunk('IHDR',header),
    pngChunk('IDAT',zlibSync(pixels,{level:9})),pngChunk('IEND',new Uint8Array())];
  let binary='';
  for(const part of parts)for(let i=0;i<part.length;i+=16384)
    binary+=String.fromCharCode(...part.subarray(i,i+16384));
  return {mime:'image/png',base64:btoa(binary)};
}
function encode(ctx:CanvasRenderingContext2D,mime='image/png',quality=1):Encoded{
  const url=ctx.canvas.toDataURL(mime,quality);
  if(!url.startsWith('data:'+mime+';base64,'))throw new Error('无法编码图片');
  return {mime,base64:url.slice(url.indexOf(',')+1)};
}
export function compress(src:Encoded&{bitmap:ImageBitmap},s:Pick<Settings,'target'|'quality'|'dpi'>){
  const {width:w,height:h}=src.bitmap;
  const limit=s.target>0?s.target:Infinity;
  let best={mime:src.mime,base64:src.base64,width:w,height:h};
  if(pictureBytes(best)<=limit&&s.target>0)return best;
  let scale=Math.min(1,s.dpi/96),q=s.quality;
  for(let pass=0;pass<24;pass++){
    const width=count(w*scale),height=count(h*scale),ctx=surface(width,height);
    ctx.drawImage(src.bitmap,0,0,width,height);
    let file=encode(ctx,src.mime,q);
    if(width*height<=1_048_576){
      const png=compactPng(ctx);
      if(pictureBytes(png)<pictureBytes(file))file=png;
    }
    if(s.dpi<96&&pass===0||pictureBytes(file)<pictureBytes(best))best={...file,width,height};
    if(pictureBytes(best)<=limit||width===1&&height===1)break;
    if(src.mime==='image/jpeg'&&q>.5){q=Math.max(.5,q-.17);continue}
    scale*=Math.max(.2,Math.min(.85,.96*Math.sqrt(limit/pictureBytes(file))));
  }
  return best;
}
function overlay(ctx:CanvasRenderingContext2D,s:Settings){
  const {width,height}=ctx.canvas;
  const image=s.mode==='watermark'?s.watermark:undefined;
  if(s.mode==='watermark'&&!image)throw new Error('请选择水印图片');
  if(!image&&!s.text.trim())throw new Error('请输入文字');
  ctx.fillStyle=s.color;ctx.globalAlpha=bound(s.opacity);
  ctx.font=s.size+'px '+s.font;ctx.textBaseline='middle';ctx.textAlign='center';
  const w=image?image.width*s.scale:ctx.measureText(s.text).width,h=image?image.height*s.scale:s.size;
  const angle=s.degrees*Math.PI/180;
  const draw=(x:number,y:number)=>{
    ctx.save();ctx.translate(x,y);ctx.rotate(angle);
    if(image)ctx.drawImage(image,-w/2,-h/2,w,h);
    else ctx.fillText(s.text,0,0);
    ctx.restore();
  };
  if(s.position==='tile'){
    const dx=Math.max(16,w+Math.max(10,h*.5)),dy=Math.max(16,h*1.6);
    if((width/dx+2)*(height/dy+2)>20000)throw new Error('平铺过密，请增大水印尺寸');
    for(let y=(height/2)%dy;y<height+dy/2;y+=dy)
      for(let x=(width/2)%dx;x<width+dx/2;x+=dx)draw(x,y);
  }else if(s.position==='custom')draw(s.x*width,s.y*height);
  else{
    const i=Number(s.position),mx=Math.min(width/2,(Math.abs(w*Math.cos(angle))+Math.abs(h*Math.sin(angle)))/2),
      my=Math.min(height/2,(Math.abs(w*Math.sin(angle))+Math.abs(h*Math.cos(angle)))/2);
    draw(mx+(width-2*mx)*(i%3)/2,my+(height-2*my)*Math.floor(i/3)/2);
  }
}
export async function processPicture(sheetId:string,src:Source,s:Settings):Promise<Result>{
  const {width:w,height:h}=src.bitmap;
  const commands:Fields[]=[];
  const replace=(file:Encoded)=>{
    if(file.base64!==src.base64||file.mime!==src.mime)commands.push({kind:'sheet.replaceDrawingImage',sheetId,drawingId:src.id,
      dataBase64:file.base64,mimeType:file.mime});
  };
  if(['quality','compress','each','total'].includes(s.mode)){
    const file=compress(src,s);replace(file);
    const bytes=pictureBytes(file);return {...file,bytes,commands,met:!s.target||bytes<=s.target};
  }
  let ctx:CanvasRenderingContext2D;
  if(s.mode==='all'||s.mode==='rotate'){
    // The worksheet stores rotation in DrawingML. Include the current angle
    // when rasterising the preview and export so repeated turns agree on disk.
    const rotation=((src.rotation+s.degrees)%360+360)%360;
    const angle=rotation*Math.PI/180,cos=Math.abs(Math.cos(angle)),sin=Math.abs(Math.sin(angle));
    ctx=surface(Math.ceil(w*cos+h*sin-1e-8),Math.ceil(w*sin+h*cos-1e-8));
    ctx.translate(ctx.canvas.width/2,ctx.canvas.height/2);
    ctx.rotate(angle);
    ctx.scale(s.mirrorX?-1:1,s.mirrorY?-1:1);ctx.drawImage(src.bitmap,-w/2,-h/2);
    if(s.mirrorX||s.mirrorY){
      const flip=surface(w,h);flip.translate(s.mirrorX?w:0,s.mirrorY?h:0);
      flip.scale(s.mirrorX?-1:1,s.mirrorY?-1:1);flip.drawImage(src.bitmap,0,0);replace(encode(flip));
    }
    if(s.degrees%360)commands.push({kind:'sheet.setDrawingRotation',sheetId,drawingId:src.id,rotation});
  }else if(s.mode==='resize'){
    const scale=s.scale||(s.byHeight?s.height/h:s.width/w);
    ctx=surface(s.lock||s.scale?w*scale:s.width,s.lock||s.scale?h*scale:s.height);
    ctx.drawImage(src.bitmap,0,0,ctx.canvas.width,ctx.canvas.height);
  }else if(s.mode==='crop'||s.mode==='correct'){
    const width=Math.min(w,count(s.width)),height=Math.min(h,count(s.height));
    const x=Math.round((w-width)*bound(s.x)),y=Math.round((h-height)*bound(s.y));
    ctx=surface(width,height);ctx.translate(width/2,height/2);
    ctx.rotate(s.degrees*Math.PI/180);ctx.drawImage(src.bitmap,-x-width/2,-y-height/2);
    if(s.mode==='crop')commands.push({kind:'sheet.setDrawingCrop',sheetId,drawingId:src.id,
      crop:{left:x/w,top:y/h,right:(w-x-width)/w,bottom:(h-y-height)/h}});
  }else{
    ctx=surface(w,h);ctx.drawImage(src.bitmap,0,0);
    if(s.mode==='text'||s.mode==='watermark')overlay(ctx,s);
    else if(s.mode==='mask'||s.mode==='cutout'||s.mode==='repair')
      applyPictureMask(ctx,s.strokes??[],s.mode==='repair',s.background);
    else if(s.mode==='effect')await s.effect!.paint(ctx);
  }
  const output=encode(ctx);
  if(!['all','rotate','crop'].includes(s.mode))replace(output);
  return {...output,width:ctx.canvas.width,height:ctx.canvas.height,bytes:pictureBytes(output),commands,met:true};
}
