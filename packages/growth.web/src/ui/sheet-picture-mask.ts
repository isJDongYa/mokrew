import { pictureSurface } from './pptx-picture-batch.js';

type Point=[number,number];
export type Stroke={tool:'brush'|'eraser'|'rectangle'|'lasso'|'sample';size:number;points:Point[]};
export type Background={kind:string;color:string;end:string;image?:ImageBitmap};
type Context=CanvasRenderingContext2D;

function mark(ctx:Context,s:Stroke,preview=false){
  const {width,height}=ctx.canvas;
  const [x,y]=s.points[0]!,[u,v]=s.points.at(-1)!;
  ctx.save();
  const erasing=s.tool==='eraser';
  ctx.fillStyle=ctx.strokeStyle=preview?(erasing?'#40c8ffb0':'#ff4158aa'):'#fff';
  if(erasing&&!preview)ctx.globalCompositeOperation='destination-out';
  ctx.lineJoin=ctx.lineCap='round';
  ctx.lineWidth=Math.max(1,s.size*Math.min(width,height));
  ctx.beginPath();ctx.moveTo(x*width,y*height);
  if(s.tool==='rectangle')ctx.fillRect(x*width,y*height,(u-x)*width,(v-y)*height);
  else{
    ctx.lineTo(x*width+.01,y*height);
    for(const [a,b] of s.points)ctx.lineTo(a*width,b*height);
    if(s.tool==='lasso'&&s.points.length>2){ctx.closePath();ctx.fill()}
    else ctx.stroke();
  }
  ctx.restore();
}

export function maskBrush(canvas:HTMLCanvasElement,start:()=>Omit<Stroke,'points'>|undefined,
  finish:(stroke?:Stroke)=>void){
  let stroke:Stroke|undefined,id:number|undefined,original:Context|undefined;
  canvas.style.cursor='crosshair';
  const point=(e:PointerEvent):Point=>{
    const r=canvas.getBoundingClientRect();
    return [(e.clientX-r.left)/r.width,(e.clientY-r.top)/r.height];
  };
  const ctx=canvas.getContext('2d')!;
  canvas.onpointerdown=e=>{
    if(stroke||e.button!==0)return;
    const next=start();if(!next)return;
    e.preventDefault();canvas.setPointerCapture(e.pointerId);
    stroke={...next,points:[point(e)]};id=e.pointerId;
    if(stroke.tool==='rectangle'||stroke.tool==='lasso'){
      original=pictureSurface(canvas.width,canvas.height);
      original.drawImage(canvas,0,0);
    }
    mark(ctx,stroke,true);
  };
  canvas.onpointermove=e=>{
    if(id!==e.pointerId||!stroke||stroke.tool==='sample')return;
    stroke.points.push(point(e));
    if(original){
      ctx.clearRect(0,0,canvas.width,canvas.height);ctx.drawImage(original.canvas,0,0);
      mark(ctx,stroke,true);
    }else mark(ctx,{...stroke,points:stroke.points.slice(-2)},true);
  };
  canvas.onpointerup=canvas.onpointercancel=canvas.onlostpointercapture=e=>{
    if(id!==e.pointerId||!stroke)return;
    if(e.type==='pointerup'&&stroke.tool!=='sample')stroke.points.push(point(e));
    finish(e.type==='pointerup'?stroke:undefined);
    stroke=undefined;id=undefined;original=undefined;
  };
}

// Select a contiguous colour region from the source. No document pixels are
// changed until the complete mask is rendered and the user confirms the edit.
function sample(ctx:Context,source:Context,[x,y]:Point){
  const {width,height}=ctx.canvas;
  const pixels=source.getImageData(0,0,width,height).data;
  const out=ctx.getImageData(0,0,width,height);
  const i=Math.min(height-1,Math.max(0,Math.floor(y*height)))*width+
    Math.min(width-1,Math.max(0,Math.floor(x*width)));
  const visited=new Uint8Array(width*height),stack=new Uint32Array(width*height);
  let size=0;
  const add=(index:number)=>{
    if(visited[index])return;
    visited[index]=1;
    for(let c=0;c<4;c++)if(Math.abs(pixels[4*index+c]!-pixels[4*i+c]!)>20)return;
    stack[size++]=index;
  };
  add(i);
  while(size>0){
    const p=stack[--size]!;
    out.data[p*4+3]=255;
    if(p%width>0)add(p-1);
    if((p+1)%width)add(p+1);
    if(p>=width)add(p-width);
    if(p<width*(height-1))add(p+width);
  }
  ctx.putImageData(out,0,0);
}

// Interpolate each selected run between its untouched neighbours. Horizontal
// and vertical passes use only pixels outside the selection as endpoints.
function repair(ctx:Context,mask:Context){
  const {width,height}=ctx.canvas;
  const alpha=mask.getImageData(0,0,width,height).data;
  const pixels=ctx.getImageData(0,0,width,height),data=pixels.data;
  const horizontal=new Uint8Array(width*height);
  let changed=false;
  for(const vertical of [false,true]){
    const count=vertical?width:height,len=vertical?height:width,stride=vertical?width:1;
    for(let row=0;row<count;row++){
      const base=vertical?row:row*width;
      for(let u=0;u<len;){
        const i=base+u*stride;
        if(!alpha[i*4+3]){u++;continue}
        const start=u;
        while(u<len&&alpha[4*(base+u*stride)+3])u++;
        if(!start&&u===len)continue;
        const left=(start?base+(start-1)*stride:base+u*stride)*4;
        const right=u<len?(base+u*stride)*4:left;
        for(let k=start;k<u;k++){
          const j=base+k*stride,offset=4*j,t=(k-start+1)/(u-start+1);
          const strength=alpha[offset+3]!/255;
          const weight=vertical&&horizontal[j]?strength/(1+strength):strength;
          for(let c=0;c<3;c++){
            const old=data[offset+c]!,next=data[left+c]!*(1-t)+data[right+c]!*t;
            data[offset+c]=old+(next-old)*weight;
            if(data[offset+c]!==old)changed=true;
          }
          if(!vertical)horizontal[j]=1;
        }
      }
    }
  }
  if(!changed)throw Error('此区域缺少可修补的邻近颜色，请调整选区。');
  ctx.putImageData(pixels,0,0);
}
export function applyPictureMask(ctx:Context,strokes:Stroke[],heal:boolean,background?:Background){
  const {width,height}=ctx.canvas;
  const mask=pictureSurface(width,height);
  for(const stroke of strokes){
    if(stroke.tool==='sample')sample(mask,ctx,stroke.points[0]!);
    else mark(mask,stroke);
  }
  if(!strokes.length||!mask.getImageData(0,0,width,height).data.some((v,i)=>(i&3)===3&&v>0))
    throw Error('请在预览图上选中要处理的区域。');
  if(heal){repair(ctx,mask);return}
  ctx.save();
  ctx.globalCompositeOperation='destination-out';ctx.drawImage(mask.canvas,0,0);
  ctx.globalCompositeOperation='destination-over';
  if(background?.kind==='image'){
    const image=background.image;if(!image)throw Error('请选择背景图片。');
    const scale=Math.max(width/image.width,height/image.height),w=image.width*scale,h=image.height*scale;
    ctx.drawImage(image,(width-w)/2,(height-h)/2,w,h);
  }else if(background?.kind==='solid'||background?.kind==='gradient'){
    if(background.kind==='gradient'){
      const g=ctx.createLinearGradient(0,0,width,height);
      g.addColorStop(0,background.color);g.addColorStop(1,background.end);ctx.fillStyle=g;
    }else ctx.fillStyle=background.color;
    ctx.fillRect(0,0,width,height);
  }
  ctx.restore();
}
