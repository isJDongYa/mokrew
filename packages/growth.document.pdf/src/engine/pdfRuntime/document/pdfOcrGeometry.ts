import type { OcrLine } from '@mokrew/document/canvas/image-recognition';

type Box=OcrLine['rect'];
type Raster={occurrenceId?:string;resourceId?:string;width:number;height:number;transform:number[]};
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
  if(Array.isArray(operations))for(const op of operations)
    if(op?.type==='drawImage'&&op.resourceId&&op.width>0&&op.height>0)sizes.set(op.resourceId,op);
  const images=Array.isArray(input)?input as Raster[]:[];
  return images.flatMap(({transform,occurrenceId,resourceId,width,height})=>{
    const extent=resourceId?sizes.get(resourceId):undefined;
    if(extent&&(!width||!height)){width=extent.width;height=extent.height}
    if(!occurrenceId||!(width>0&&height>0)||!Array.isArray(transform)||transform.length!==6||!transform.every(Number.isFinite))return [];
    const [a,b,c,d,e,f]=transform as [number,number,number,number,number,number];
    const det=a*d-b*c;
    if(!Number.isFinite(det)||Math.abs(det)<1e-10)return [];
    return [{occurrenceId,resourceId,width,height,transform,pageToPixel:[
      width*d/det,height*b/det,-width*c/det,-height*a/det,width*(c*f-d*e)/det,height*(1+(a*f-b*e)/det)]}];
  });
}

export function imageRegions(rect:Box,images:ReturnType<typeof imagePlacements>){
  return images.flatMap(({occurrenceId,pageToPixel:m,width,height})=>{
    const x=(rect[0]+rect[2])/2,y=(rect[1]+rect[3])/2;
    function point(x:number,y:number){return [m[0]!*x+m[2]!*y+m[4]!,m[1]!*x+m[3]!*y+m[5]!] as const}
    const [u,v]=point(x,y);
    if(u<0||u>width||v<0||v>height)return [];
    // Preserve the quadrilateral even for rotated or sheared nested forms.
    const corners=[point(rect[0],rect[3]),point(rect[2],rect[3]),point(rect[2],rect[1]),point(rect[0],rect[1])];
    return [{occurrenceId,space:'image-pixels',origin:'top-left',corners}];
  });
}
