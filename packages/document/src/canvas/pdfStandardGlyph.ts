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
import { itemAt } from '@mokrew/contracts/field-values';
import type { PdfCanvas, PdfPaintContext } from './canvasSurface.js';
// Rasterize small, axis-aligned Standard 14 substitute outlines. The PDF
// text matrix stays at full precision for selection, editing and writing.
type Mask = { left:number; top:number; width:number; height:number; data:Uint8ClampedArray };

function glyphCoverage(path:ArrayLike<number>,a:number,b:number,c:number,d:number,x:number,y:number):Mask|undefined {
    if (path.length > 4096) return;
    const coords:number[]=[], edges:number[]=[];
    let x0=0, y0=0, startX=0, startY=0;
    let left=Infinity,top=Infinity,right=-Infinity,bottom=-Infinity;
    function line(u:number,v:number) {
        if(y0!==v)edges.push(x0,y0,u,v);
        left=Math.min(x0,u,left);right=Math.max(x0,u,right);
        top=Math.min(y0,v,top);bottom=Math.max(y0,v,bottom);
        x0=u;y0=v;
    }
    function cubic(u:number,v:number,s:number,t:number,h:number,k:number,depth:number) {
        const deviation=Math.max(Math.abs(x0-2*u+s),Math.abs(y0-2*v+t),Math.abs(u-2*s+h),Math.abs(v-2*t+k));
        if(depth>=8 || deviation<0.035){line(h,k);return}
        const p=(x0+u)/2,q=(y0+v)/2,r=(u+s)/2,w=(v+t)/2,m=(s+h)/2,n=(t+k)/2;
        const i=(p+r)/2,j=(q+w)/2,l=(r+m)/2,o=(w+n)/2;
        cubic(p,q,i,j,(i+l)/2,(j+o)/2,depth+1);
        cubic(l,o,m,n,h,k,depth+1);
    }
    for(let cursor=0;cursor<path.length;){
        const op=path[cursor++];
        if(op===3){line(startX,startY);continue}
        if(op!==0 && op!==1 && op!==2)return;
        const count=op===2?6:2;
        if(cursor+count>path.length || edges.length>32768)return;
        for(let i=0;i<count;i+=2){
            const u=itemAt(path, cursor++),v=itemAt(path, cursor++);
            if(!Number.isFinite(u)||!Number.isFinite(v))return;
            coords[i]=Math.round((a*u+c*v+x)*64)/64;
            coords[i+1]=Math.round((b*u+d*v+y)*64)/64;
        }
        if(op===0){x0=startX=itemAt(coords, 0);y0=startY=itemAt(coords, 1)}
        else if(op===1)line(itemAt(coords, 0),itemAt(coords, 1));
        else cubic(itemAt(coords, 0),itemAt(coords, 1),itemAt(coords, 2),itemAt(coords, 3),itemAt(coords, 4),itemAt(coords, 5),0);
    }
    left=Math.floor(left);top=Math.floor(top);
    const width=Math.ceil(right)-left,height=Math.ceil(bottom)-top;
    if(!edges.length || !(width>0 && height>0 && width<=192 && height<=192))return;
    // In each scanline an edge contributes the signed area on its right.
    // Store successive differences so the row only needs one prefix sum.
    const stride=width+1;
    const coverage=new Float64Array(stride*height);
    for(let i=0;i<edges.length;i+=4){
        let x1=itemAt(edges, i)-left,y1=itemAt(edges, i+1)-top,x2=itemAt(edges, i+2)-left,y2=itemAt(edges, i+3)-top;
        const winding=y1<y2?1:-1;
        if(winding<0){[x1,x2]=[x2,x1];[y1,y2]=[y2,y1]}
        const slope=(x2-x1)/(y2-y1);
        for(let row=Math.floor(y1);row<y2;row++){
            const from=Math.max(row,y1),to=Math.min(row+1,y2);
            const u=x1+slope*(from-y1),v=x1+slope*(to-y1);
            const lo=Math.min(u,v),hi=Math.max(u,v),span=hi-lo;
            const h=(to-from)*winding,offset=row*stride;
            let prev=0,col=Math.max(0,Math.floor(lo));
            for(;col<=Math.floor(hi)&&col<width;col++){
                const boundary=col+1;
                const area=hi<=boundary?h*(boundary-(lo+hi)/2):h*(boundary-lo)**2/(2*span);
                coverage[offset+col] = itemAt(coverage, offset+col) + (area-prev);
                prev=area;
            }
            coverage[offset+col] = itemAt(coverage, offset+col) + (h-prev);
        }
    }
    const data=new Uint8ClampedArray(width*height);
    for(let row=0;row<height;row++){
        let sum=0;
        for(let col=0;col<width;col++){
            sum+=itemAt(coverage, row*stride+col);
            data[row*width+col]=Math.min(1,Math.abs(sum))*255;
        }
    }
    return {left,top,width,height,data};
}

type Glyph={canvas:PdfCanvas; left:number; top:number};
export function standardGlyphPainter(createCanvas:()=>PdfCanvas) {
    const cache=new Map<string,Glyph>();
    let pixels=0;
    return (context:PdfPaintContext, path:ArrayLike<number>, id:number, em:number, alpha:number) => {
        if(typeof context.fillStyle!=='string' || context.globalCompositeOperation!=='source-over')return false;
        const {a,b,c,d,e,f}=context.getTransform();
        const vertical=a===0 && d===0;
        if(!vertical && (b!==0 || c!==0))return false;
        const size=em*Math.hypot(a,b);
        if(!(size>=4 && size<=96 && Math.hypot(c,d)*em<=96 && Number.isFinite(e) && Number.isFinite(f)))return false;
        // Keep the baseline on one row. Use finer phases for small text.
        const steps=size<24-1e-5?4:size<48-1e-5?2:1;
        const x=vertical?Math.round(e):Math.round(e*steps)/steps;
        const y=vertical?Math.round(f*steps)/steps:Math.round(f);
        const fx=x-Math.floor(x),fy=y-Math.floor(y);
        const key=[id,a,b,c,d,fx,fy,context.fillStyle].join('/');
        let glyph=cache.get(key);
        if(!glyph){
            const mask=glyphCoverage(path,a,b,c,d,fx,fy);
            if(!mask)return false;
            const canvas=createCanvas();
            canvas.width=mask.width;canvas.height=mask.height;
            const ctx=canvas.getContext('2d');
            if(!ctx)return false;
            const image=ctx.createImageData(mask.width,mask.height);
            for(let i=0;i<mask.data.length;i++)image.data[i*4+3]=itemAt(mask.data, i);
            ctx.putImageData(image,0,0);
            ctx.globalCompositeOperation='source-in';
            ctx.fillStyle=context.fillStyle;
            ctx.fillRect(0,0,mask.width,mask.height);
            glyph={canvas,left:mask.left,top:mask.top};
            if(cache.size>=512 || pixels+mask.data.length>1048576){
                cache.clear();
                pixels=0;
            }
            cache.set(key,glyph);
            pixels+=mask.data.length;
        }
        context.setTransform(1,0,0,1,0,0);
        context.globalAlpha=alpha;
        context.drawImage(glyph.canvas,Math.floor(x)+glyph.left,Math.floor(y)+glyph.top);
        return true;
    };
}
