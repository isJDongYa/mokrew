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
import assert from 'node:assert/strict';
import { createCanvas, loadImage } from '@napi-rs/canvas';
import { unzipSync, zipSync } from 'fflate';

export const sourceFile = 'pptx-25-picture-sources-and-vector-graphics.pptx';
export const photo = 'ppt/media/photo-source.png', display = 'ppt/media/rendition.png';
export const crop = { left:10, top:10, right:25, bottom:10 };
export const slideId = '257', shapeId = '5';

export function addHighResolutionPreview(pkg,discard) {
  // The entire red perimeter falls outside the authored crop. An encoded
  // image retaining this perimeter reveals a physically incomplete crop.
  const surface=createCanvas(1440,960),g=surface.getContext('2d');
  g.fillStyle='#f80000';g.fillRect(0,0,surface.width,surface.height);
  const noise=g.createImageData(936,768);
  let seed=725;
  for(let i=0;i<noise.data.length;i+=4) {
    seed=(Math.imul(seed,1664525)+1013904223)>>>0;
    noise.data[i+1]=128+((seed>>>16)&127);
    noise.data[i+2]=seed>>>24;
    noise.data[i+3]=255;
  }
  g.putImageData(noise,144,96);
  pkg[display]=surface.encodeSync('png');
  const path='ppt/presProps.xml',slide='ppt/slides/slide2.xml';
  pkg[path]=Buffer.from(Buffer.from(pkg[path]).toString().replace('discardImageEditData val="0"','discardImageEditData val="'+Number(discard)+'"'));
  const xml=Buffer.from(pkg[slide]).toString();
  const next=xml.replace('</a14:imgProps></a:ext></a:extLst></a:blip>','</a14:imgProps></a:ext></a:extLst></a:blip><a:srcRect l="10000" t="10000" r="25000" b="10000"/>');
  assert.notEqual(next,xml);
  pkg[slide]=Buffer.from(next);
}

export function sample(bytes,discard) {
  const pkg=unzipSync(bytes);
  addHighResolutionPreview(pkg,discard);
  return zipSync(pkg);
}

export async function inspectPixels(bytes,resourceId,discard) {
  const pkg=unzipSync(bytes),image=await loadImage(Buffer.from(pkg[resourceId]));
  const surface=createCanvas(image.width,image.height),g=surface.getContext('2d');
  g.drawImage(image,0,0);
  const pixels=g.getImageData(0,0,image.width,image.height).data;
  let red=0;
  for(let index=0;index<pixels.length;index+=4)if(pixels[index]>180&&pixels[index+1]<50)red++;
  if(discard)assert.equal(red,0);else assert(red>1000);
  return {width:image.width,height:image.height,red};
}
