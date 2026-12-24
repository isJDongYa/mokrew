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
import type { SKRSContext2D } from '@napi-rs/canvas';
import { pptxPictureCanvas } from '../presentation/pictureRaster.js';
import type { PresentationDrawing } from '../presentationTypes.js';

const unit = 12700;
const clamp = (n:number) => Math.max(0,Math.min(1,n));
const supported = new Set(['outerShdw','glow','reflection','softEdge','innerShdw']);

// Paint an object once, including the alpha of a clipped picture, before
// applying the DrawingML effects. Allocate in local pixels, never in EMUs.
export function effectLayer(parent:SKRSContext2D, shape:PresentationDrawing, budget:{pixels:number},
  limitations:Set<string>, signal?:AbortSignal) {
  const effects:readonly {
    type:string; radius?:number; direction?:number; distance?:number; color?:string; transparency?:number;
    scaleX?:number; scaleY?:number; fadeDirection?:number; startPosition?:number; startOpacity?:number;
    endPosition?:number; endOpacity?:number;
  }[] = shape.effects ?? [];
  const alpha = shape.children?.length ? clamp(1-(shape.transparency ?? 0)/100) : 1;
  if (!effects.length && alpha===1) return;
  if (effects.length>16 || effects.some(e=>!supported.has(e.type))) {
    limitations.add('effects:'+shape.id);
    return;
  }
  const transform=parent.getTransform();
  const scale=Math.max(Math.hypot(transform.a,transform.b),Math.hypot(transform.c,transform.d));
  const w=shape.bounds.width, h=shape.bounds.height;
  const padding=unit*((shape.line?.width ?? 0)/2 + Math.max(1,...effects.map(e=>(e.radius ?? 0)*2+(e.distance ?? 0))));
  const reflected=effects.some(e=>e.type==='reflection');
  const extent={x:-padding,y:-padding,width:w+2*padding,height:h*(reflected?2:1)+2*padding};
  const width=Math.ceil(extent.width*scale),height=Math.ceil(extent.height*scale);
  if (!(width>0 && height>0 && width<=8192 && height<=8192 && width*height<=Math.min(4_194_304,budget.pixels))) {
    limitations.add('effect-budget:'+shape.id);
    return;
  }
  budget.pixels-=width*height;
  const pad=padding*scale;
  const content=pptxPictureCanvas(width,height);
  content.translate(pad,pad);
  content.scale(scale,scale);
  function compose() {
    content.resetTransform();
    const mask=pptxPictureCanvas(width,height), composite=pptxPictureCanvas(width,height);
    const pixels=unit*scale;
    for (const effect of effects) {
      signal?.throwIfAborted();
      const {type}=effect;
      const blur=Math.max(0,(effect.radius ?? 0)*pixels*.5);
      const distance=(effect.distance ?? 0)*pixels;
      const radians=(effect.direction ?? 0)*Math.PI/180;
      const dx=distance*Math.cos(radians),dy=distance*Math.sin(radians);
      mask.clearRect(0,0,width,height);
      mask.save();
      if (blur>0) mask.filter='blur('+blur+'px)';
      if (type==='reflection') {
        if ((effect.scaleX ?? 100)!==100 || (effect.scaleY ?? -100)!==-100 ||
          (effect.fadeDirection ?? 90)!==90) limitations.add('reflection-transform:'+shape.id);
        const top=pad+h*scale+dy;
        mask.translate(dx,top+h*scale+pad);
        mask.scale(1,-1);
        mask.drawImage(content.canvas,0,0);
        mask.restore();
        mask.save();
        const gradient=mask.createLinearGradient(0,top,0,top+h*scale);
        for (const [offset,weight] of [[effect.startPosition ?? 0,effect.startOpacity ?? 50],
          [effect.endPosition ?? 100,effect.endOpacity ?? 0]] as const) {
          gradient.addColorStop(clamp(offset/100),'rgba(0,0,0,'+clamp(weight/100)+')');
        }
        mask.globalCompositeOperation='destination-in';
        mask.fillStyle=gradient;
        mask.fillRect(0,0,width,height);
      } else {
        mask.drawImage(content.canvas,dx,dy);
        mask.restore();
        mask.save();
        if (type==='softEdge') {
          if (blur>0) {
            content.save();
            content.globalCompositeOperation='destination-in';
            content.drawImage(mask.canvas,0,0);
            content.restore();
          }
          mask.restore();
          continue;
        }
        mask.globalCompositeOperation=type==='innerShdw'?'source-out':'source-in';
        mask.fillStyle=effect.color ?? '#000000';
        mask.globalAlpha=clamp(1-(effect.transparency ?? 0)/100);
        mask.fillRect(0,0,width,height);
        if (type==='innerShdw') {
          content.save();
          content.globalCompositeOperation='source-atop';
          content.drawImage(mask.canvas,0,0);
          content.restore();
          mask.restore();
          continue;
        }
      }
      mask.restore();
      composite.drawImage(mask.canvas,0,0);
    }
    composite.drawImage(content.canvas,0,0);
    parent.save();
    parent.globalAlpha*=alpha;
    parent.drawImage(composite.canvas,-padding,-padding,width/scale,height/scale);
    parent.restore();
  }
  return { content,compose,extent };
}
