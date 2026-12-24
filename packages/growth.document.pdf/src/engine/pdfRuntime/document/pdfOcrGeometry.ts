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
import { finite, isList, isObject } from '@mokrew/contracts/field-values';
import { isMatrix } from '@mokrew/contracts/pdf-values';
import type { OcrLine } from '@mokrew/document/canvas/image-recognition';

type Box=OcrLine['rect'];
const segmenter=new Intl.Segmenter(undefined,{granularity:'grapheme'});

export function reviewCharacters(line:OcrLine){
  const alternatives=(line.alternatives??[]).map(({text})=>{
    const value=text.trim();
    let start=0,last=line.text.length,tail=value.length;
    while(start<last&&line.text[start]===value[start])start++;
    while(tail>start&&last>start&&line.text[last-1]===value[tail-1]){last--;tail--}
    return {start,last,inserted:tail>start};
  });
  const marks:{start:number;end:number;basis:string}[]=[];
  // Vision's confidence describes an entire observation. Alternate spellings
  // narrow the review range without assigning a fictitious glyph score.
  for(const {segment,index} of segmenter.segment(line.text)){
    const end=index+segment.length;
    const uncertain=alternatives.some(diff=>diff.start===diff.last ? diff.inserted&&index<=diff.start&&end>=diff.start :
      index<diff.last&&end>diff.start);
    if((uncertain||line.confidence<.75)&&segment.trim())
      marks.push({start:index,end,basis:uncertain?'alternative':'line-confidence'});
  }
  return marks;
}

export function imagePlacements(input:unknown,operations:unknown){
  const sizes=new Map<string,{width:number;height:number}>();
  if(isList(operations)) for(const op of operations) {
    if(!isObject(op)||op.type!=='drawImage'||typeof op.resourceId!=='string'||!op.resourceId)continue;
    const {width,height}=op;
    if(finite(width)&&width>0&&finite(height)&&height>0)sizes.set(op.resourceId,{width,height});
  }
  if(!isList(input))return [];
  return input.flatMap(image=>{
    if(!isObject(image))return [];
    const {transform,occurrenceId}=image;
    const resourceId=typeof image.resourceId==='string'?image.resourceId:undefined;
    const extent=resourceId?sizes.get(resourceId):undefined;
    const {width,height}=extent&&(!image.width||!image.height)?extent:image;
    if(typeof occurrenceId!=='string'||!occurrenceId||!finite(width)||!finite(height)||width<=0||height<=0||!isMatrix(transform))return [];
    const [a,b,c,d,e,f]=transform;
    const det=a*d-b*c;
    if(!Number.isFinite(det)||Math.abs(det)<1e-10)return [];
    return [{occurrenceId,resourceId,width,height,transform,pageToPixel:[
      width*d/det,height*b/det,-width*c/det,-height*a/det,width*(c*f-d*e)/det,height*(1+(a*f-b*e)/det)] as const}];
  });
}

export function imageRegions(rect:Box,images:ReturnType<typeof imagePlacements>){
  return images.flatMap(({occurrenceId,pageToPixel:m,width,height})=>{
    const x=(rect[0]+rect[2])/2,y=(rect[1]+rect[3])/2;
    function point(x:number,y:number){return [m[0]*x+m[2]*y+m[4],m[1]*x+m[3]*y+m[5]] as const}
    const [u,v]=point(x,y);
    if(u<0||u>width||v<0||v>height)return [];
    // Preserve the quadrilateral even for rotated or sheared nested forms.
    const corners=[point(rect[0],rect[3]),point(rect[2],rect[3]),point(rect[2],rect[1]),point(rect[0],rect[1])];
    return [{occurrenceId,space:'image-pixels',origin:'top-left',corners}];
  });
}
