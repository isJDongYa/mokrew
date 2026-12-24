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
type Point=[number,number];

export function pdfTextMarkupLine(kind:'Underline'|'StrikeOut'|'Squiggly', quad:readonly number[]) {
  const [x1,y1,x2,y2,x3,y3,x4,y4]=quad;
  if (x1===undefined || y1===undefined || x2===undefined || y2===undefined ||
      x3===undefined || y3===undefined || x4===undefined || y4===undefined)
    throw new RangeError('Expected four PDF text markup points');
  const height=Math.max(Math.hypot(x1-x3,y1-y3),Math.hypot(x2-x4,y2-y4));
  const fraction=kind==='Underline' ? .09 : kind==='StrikeOut' ? .5 : .22;
  const start:Point=[x3+fraction*(x1-x3),y3+fraction*(y1-y3)];
  const end:Point=[x4+fraction*(x2-x4),y4+fraction*(y2-y4)];
  const width=Math.min(height*.25,Math.max(.5,height*.08));
  if (kind!=='Squiggly') return {points:[start,end],width};
  const dx=end[0]-start[0],dy=end[1]-start[1];
  const length=Math.hypot(dx,dy);
  const count=Math.max(2,Math.ceil(length/Math.max(2,height*.35)));
  const normalX=length>0 ? -dy/length : 0,normalY=length>0 ? dx/length : 1;
  const amplitude=Math.min(height*.15,Math.max(.75,height*.12));
  const points=[start];
  for (let index=1;index<count;index++) {
    const progress=index/count, offset=index%2===0 ? -amplitude : amplitude;
    points.push([start[0]+dx*progress+normalX*offset,start[1]+dy*progress+normalY*offset]);
  }
  points.push(end);
  return {points,width};
}
