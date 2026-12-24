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
type Outline = { points: readonly number[] };

// Exact outline extents in page space. The caller has already applied the font
// and text matrices to all control points. Stroke expansion and clipping are
// separate paint operations.
export function pdfGlyphBounds(outlines:readonly Outline[]|undefined) {
  if (!outlines?.length)return;
  let x=0,y=0,firstX=0,firstY=0;
  let left=Infinity,bottom=Infinity,right=-Infinity,top=-Infinity;
  const include=(u:number,v:number)=>{
    left=Math.min(left,u);
    right=Math.max(right,u);
    bottom=Math.min(bottom,v);
    top=Math.max(top,v);
  };
  for(const {points} of outlines){
    for(let i=0;i<points.length;){
      switch(points[i++]) {
        case 0:
          firstX=x=points[i++] ?? NaN;
          firstY=y=points[i++] ?? NaN;
          break;
        case 1:
          include(x,y);
          x=points[i++] ?? NaN;
          y=points[i++] ?? NaN;
          include(x,y);
          break;
        case 2: {
          const u=points[i++] ?? NaN,v=points[i++] ?? NaN,s=points[i++] ?? NaN,t=points[i++] ?? NaN;
          const endX=points[i++] ?? NaN,endY=points[i++] ?? NaN;
          include(x,y);
          include(endX,endY);
          const point=(a:number)=>{
            if (!(a>0 && a<1))return;
            const b=1-a,c=b*b*b,d=3*b*b*a,e=3*b*a*a,f=a*a*a;
            include(c*x+d*u+e*s+f*endX,c*y+d*v+e*t+f*endY);
          };
          cubicExtrema(x,u,s,endX,point);
          cubicExtrema(y,v,t,endY,point);
          x=endX;
          y=endY;
          break;
        }
        case 3:
          x=firstX;
          y=firstY;
          break;
        default:return;
      }
    }
  }
  if(left<right && bottom<top && [left,bottom,right,top].every(Number.isFinite))return [left,bottom,right,top];
  return undefined;
}

function cubicExtrema(p0:number,p1:number,p2:number,p3:number,include:(t:number)=>void) {
  const a=p3-p0+3*(p1-p2),b=2*(p2-2*p1+p0),c=p1-p0;
  if(a===0) {
    if(b!==0)include(-c/b);
    return;
  }
  const delta=b*b-4*a*c;
  if(delta<0)return;
  const q=-.5*(b+(b<0?-1:1)*Math.sqrt(delta));
  include(q/a);
  if(q!==0)include(c/q);
}
