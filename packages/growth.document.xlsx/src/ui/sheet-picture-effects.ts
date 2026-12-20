import type { OfficeTools } from '@mokrew/document/ui/office-ribbon';

type Effect='gray'|'warm'|'bright';
export function imageEffect(ctx:CanvasRenderingContext2D,kind:Effect){
  const {width,height}=ctx.canvas;
  const pixels=ctx.getImageData(0,0,width,height);
  const rgba=pixels.data;
  for(let i=0;i<rgba.length;i+=4){
    if(!rgba[i+3])continue;
    const grey=rgba[i]!*.2126+rgba[i+1]!*.7152+rgba[i+2]!*.0722;
    for(let c=0;c<3;c++){
      const channel=rgba[i+c]!;
      rgba[i+c]=kind==='gray'?grey:kind==='warm'?channel+[9,2,-6][c]!:channel+(255-channel)*.13;
    }
  }
  ctx.putImageData(pixels,0,0);
}

export function sheetPictureEffects(tools:OfficeTools){
  return ([
    ['gray','灰度','Grayscale'],['warm','暖色调','Warm tone'],['bright','提升亮度','Brighten'],
  ] as const).map(([kind,zh,en])=>({label:tools.label([zh,en]),paint:(ctx:CanvasRenderingContext2D)=>imageEffect(ctx,kind)}));
}
