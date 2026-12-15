import type {OfficeTools} from './office-ribbon.js';

type Effect='sharpen'|'document'|'gray'|'smooth'|'warm'|'bright'|'double'|'quad';
export function imageEffect(ctx:CanvasRenderingContext2D,kind:Effect){
  const {canvas}=ctx,{width,height}=canvas;
  if(kind==='double'||kind==='quad'){
    const n=kind==='double'?2:4;
    if(width*height*n*n>24_000_000||Math.max(width,height)*n>16384)throw Error('放大后的图片过大，请选择较小的图片。');
    const saved=document.createElement('canvas');
    saved.width=width;saved.height=height;
    saved.getContext('2d')!.drawImage(canvas,0,0);
    canvas.width=width*n;canvas.height=height*n;
    ctx.imageSmoothingEnabled=true;ctx.imageSmoothingQuality='high';
    ctx.drawImage(saved,0,0,canvas.width,canvas.height);
    return;
  }
  const pixels=ctx.getImageData(0,0,width,height),dst=pixels.data;
  const original=kind==='smooth'||kind==='sharpen'?dst.slice():undefined;
  for(let i=0;i<dst.length;i+=4){
    if(!dst[i+3])continue;
    const v=dst[i]!*.2126+dst[i+1]!*.7152+dst[i+2]!*.0722;
    for(let c=0;c<3;c++){
      const value=dst[i+c]!;
      if(original){
        const x=i/4%width;
        let sum=0,count=0;
        for(const offset of [-4,4,-width*4,width*4]){
          const j=i+offset;
          if(j<0||j>=dst.length||offset===-4&&x===0||offset===4&&x===width-1||!original[j+3])continue;
          const adjacent=original[j+c]!;
          if(kind==='smooth'&&Math.abs(value-adjacent)>48)continue;
          sum+=adjacent;count++;
        }
        const avg=count?sum/count:value;
        dst[i+c]=kind==='smooth'?value*.4+avg*.6:value+(value-avg)*.72;
      }else if(kind==='gray')dst[i+c]=v;
      else if(kind==='document')dst[i+c]=(v-128)*1.45+145;
      else if(kind==='warm')dst[i+c]=value+[9,2,-6][c]!;
      else dst[i+c]=value+(255-value)*.13;
    }
  }
  ctx.putImageData(pixels,0,0);
}
export function sheetPictureEffects(tools:OfficeTools){
  return ([
    ['sharpen','一键清晰','Sharpen'],['document','文本修复 · 黑白强化','Document contrast'],['gray','文本修复 · 灰度','Grayscale'],
    ['smooth','人像 · 柔和','Soften'],['warm','人像 · 暖色调','Warm tone'],['bright','提升亮度','Brighten'],
    ['double','放大 2 倍','Enlarge 2×'],['quad','放大 4 倍','Enlarge 4×'],
  ] as const).map(([kind,zh,en])=>({label:tools.label([zh,en]),paint:(ctx:CanvasRenderingContext2D)=>imageEffect(ctx,kind)}));
}
