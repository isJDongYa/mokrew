import { button, element } from './dom.js';
import { numeric, object } from './office-ribbon.js';
import type { Fields } from './office-ribbon.js';

type Point = {x:number;y:number};
type Band = { onPaper:(point:Point)=>Point; fromScreen:(x:number,y:number)=>Point; signal:AbortSignal };
type Corner = [0|1,0|1];
const corners: readonly Corner[] = [[0,0],[1,0],[1,1],[0,1]];

export function pdfImageTransformHandle(image:Fields, band:Band, label:(corner:Corner)=>string,
  apply:(position:Fields)=>void): HTMLElement | undefined {
  const position=object(image.editablePlacement);
  const source=object(image.editTarget);
  const transform:unknown=image.transform;
  if (!Object.keys(source).length || !Array.isArray(transform) || transform.length!==6 || !transform.every(Number.isFinite)) return;
  const [a,b,c,d,e,f]=transform as [number,number,number,number,number,number];
  const determinant=a*d-b*c;
  if(!determinant) return;
  const width=numeric(position.width), height=numeric(position.height);
  if(width<=0 || height<=0) return;
  const root=element('div','pdf-image-transform');
  const svg=document.createElementNS('http://www.w3.org/2000/svg','svg');
  svg.setAttribute('viewBox','0 0 1000 1000');
  svg.setAttribute('preserveAspectRatio','none');
  svg.setAttribute('aria-hidden','true');
  const boundary=document.createElementNS(svg.namespaceURI,'polygon');
  svg.append(boundary);
  root.append(svg);
  const coordinates=corners.map(([u,v])=>band.onPaper({x:a*u+c*v+e,y:b*u+d*v+f}));
  boundary.setAttribute('points',coordinates.map(p=>`${p.x*1000},${p.y*1000}`).join(' '));
  const theta=numeric(position.rotation)*Math.PI/180;
  const cosine=Math.cos(theta), sine=Math.sin(theta), flip=position.flipX===true ? -1 : 1;
  for (const [index,corner] of corners.entries()) {
    const point=coordinates[index]!;
    const [u,v]=corner;
    const handle=button(label(corner),()=>{},undefined,'pdf-image-transform-handle');
    handle.dataset.pdfImageCorner=`${u},${v}`;
    handle.style.left=point.x*100+'%';
    handle.style.top=point.y*100+'%';
    root.append(handle);
    handle.addEventListener('pointerdown',event=>{
      if (event.button!==0) return;
      event.preventDefault();
      event.stopPropagation();
      const start=band.fromScreen(event.clientX,event.clientY);
      const controller=new AbortController();
      const signal=AbortSignal.any([controller.signal,band.signal]);
      const update=(next:PointerEvent)=>{
        const current=band.fromScreen(next.clientX,next.clientY);
        const x=a*u+c*v+e, y=b*u+d*v+f;
        const rawX=current.x-start.x, rawY=current.y-start.y;
        const dx=next.shiftKey ? Math.round((x+rawX)/8)*8-x : rawX;
        const dy=next.shiftKey ? Math.round((y+rawY)/8)*8-y : rawY;
        const horizontal=(d*dx-c*dy)/determinant;
        const vertical=(a*dy-b*dx)/determinant;
        const newWidth=Math.max(1,width*(1+(u ? 1 : -1)*horizontal));
        const newHeight=Math.max(1,height*(1+(v ? 1 : -1)*vertical));
        const centerX=(newWidth-width)/2*(u ? 1 : -1)*flip;
        const centerY=(newHeight-height)/2*(v ? 1 : -1);
        return {delX:dx,delY:dy,placement:{...position,width:newWidth,height:newHeight,
          x:numeric(position.x)+(width-newWidth)/2+cosine*centerX-sine*centerY,
          y:numeric(position.y)+(height-newHeight)/2+sine*centerX+cosine*centerY}};
      };
      document.addEventListener('pointermove',next=>{
        if(next.pointerId!==event.pointerId) return;
        const {delX,delY}=update(next);
        const moved=band.onPaper({x:a*u+c*v+e+delX,y:b*u+d*v+f+delY});
        handle.style.left=moved.x*100+'%';
        handle.style.top=moved.y*100+'%';
      },{signal});
      const end=(next:PointerEvent)=>{
        if (next.pointerId!==event.pointerId) return;
        controller.abort();
        handle.style.left=point.x*100+'%';
        handle.style.top=point.y*100+'%';
        if(next.type==='pointerup' && Math.hypot(next.clientX-event.clientX,next.clientY-event.clientY)>2) apply(update(next).placement);
      };
      document.addEventListener('pointerup',end,{signal,capture:true});
      document.addEventListener('pointercancel',end,{signal,capture:true});
    },{signal:band.signal});
  }
  return root;
}
