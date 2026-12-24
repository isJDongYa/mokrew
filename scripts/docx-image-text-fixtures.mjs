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
import {createCanvas} from '@napi-rs/canvas';

// Purpose-built local samples. Markers outside the crop must never enter the request.
export const excerpt=['北岸观测站','Harbor 308','当日记录 25'];
export const bulletin=['北岸观测站记录','Left report 21','North gate 22','Open channel 23','Right report 31','South gate 32','Close channel 33'];

export function imageSample(columns=false){
  const canvas=createCanvas(columns?1800:1200,680);
  const ctx=canvas.getContext('2d');
  ctx.fillStyle='#fff';ctx.fillRect(0,0,canvas.width,canvas.height);
  ctx.fillStyle='#181c28';
  const put=(text,x,y,size=54)=>{
    ctx.font=size+'px "'+(/\p{Script=Han}/u.test(text)?'Heiti SC':'Arial')+'"';
    ctx.fillText(text,x,y);
  };
  if(columns){
    ctx.textAlign='center';put(bulletin[0],900,110,72);ctx.textAlign='left';
    for(let i=0;i<3;i++){
      put(bulletin[i+1],100,280+130*i);
      put(bulletin[i+4],1040,280+130*i);
    }
  }else{
    put('Outside rule 99',80,80,44);
    excerpt.forEach((s,i)=>put(s,80,215+116*i));
    put('Outside rule 89',80,625,44);
  }
  return canvas;
}
