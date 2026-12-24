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
import { element } from '@mokrew/workbench/ui/elements';
import { itemAt, numeric, stringValue, type Fields } from '@mokrew/contracts/field-values';

export const originals=new WeakMap<HTMLImageElement,string>();
export function paintPictureColors(image:HTMLImageElement,settings:Fields){
  const process=()=>{
    const {naturalWidth,naturalHeight}=image;
    if(!naturalWidth||!naturalHeight)return;
    const scale=Math.min(1,16384/Math.max(naturalWidth,naturalHeight),Math.sqrt(32000000/(naturalWidth*naturalHeight)));
    const width=Math.max(1,Math.round(naturalWidth*scale)),height=Math.max(1,Math.round(naturalHeight*scale));
    const canvas=element('canvas');canvas.width=width;canvas.height=height;
    const ctx=canvas.getContext('2d');
    if(!ctx)return;
    ctx.drawImage(image,0,0,width,height);
    const pixels=ctx.getImageData(0,0,width,height);
    const color=Number.parseInt(stringValue(settings.transparent).slice(1),16);
    const light=numeric(settings.brightness),contrast=numeric(settings.contrast);
    const threshold=Number(settings.threshold??.5)*255;
    const values=pixels.data;
    for(let i=0;i<values.length;i+=4){
      if(!values[i+3])continue;
      if((itemAt(values, i)<<16|itemAt(values, i+1)<<8|itemAt(values, i+2))===color){
        values[i+3]=0;continue;
      }
      const grey=.2126*itemAt(values, i)+.7152*itemAt(values, i+1)+.0722*itemAt(values, i+2);
      for(let c=i;c<i+3;c++){
        const source=itemAt(values, c);
        const value=settings.mode==='grayscale'?grey:settings.mode==='mono'?(grey>=threshold?255:0):
          settings.mode==='wash' ? .3*source+.7*255:source;
        const v=(value-127.5)*(contrast<0?1+contrast:1/Math.max(.001,1-contrast))+127.5;
        values[c]=light<0?v*(1+light):v+(255-v)*light;
      }
    }
    ctx.putImageData(pixels,0,0);
    originals.set(image,image.currentSrc||image.src);
    image.src=canvas.toDataURL();
  };
  if(image.complete&&image.naturalWidth)process();
  else image.addEventListener('load',process,{once:true});
}
