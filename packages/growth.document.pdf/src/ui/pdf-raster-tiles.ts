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
import { renderPdfPageToCanvas, resolvePdfCanvasBitmapSize } from '@mokrew/document/canvas/pdfCanvasDevice';
import { element } from '@mokrew/workbench/ui/elements';
import type { PdfPreviewPage, PdfRenderResources } from '@mokrew/document/canvas/images';

type Tile={x:number;y:number;width:number;height:number};
const tileSide=1024;
const viewportOverscan=112;
const tileLimit=32;
const imageLimit=64*1024*1024;

// One active render retains its own image promise. Eviction only relinquishes
// cache ownership and never invalidates an in-flight draw.
class TileImages extends Map<string,Promise<HTMLImageElement>> {
  bytes=0;
  private sizes=new Map<string,number>();
  override get(key:string) {
    const value=super.get(key);
    if(value) {super.delete(key);super.set(key,value);}
    return value;
  }
  override set(key:string,value:Promise<HTMLImageElement>) {
    this.delete(key);
    super.set(key,value);
    void value.then(image=>{
      if(super.get(key)!==value) return;
      const bytes=(image.naturalWidth||image.width)*(image.naturalHeight||image.height)*4;
      if(!Number.isSafeInteger(bytes) || bytes>imageLimit) {this.delete(key);return;}
      this.sizes.set(key,bytes);
      this.bytes+=bytes;
      this.trim();
    },()=>{if(super.get(key)===value)this.delete(key);});
    this.trim();
    return this;
  }
  private trim() {
    while(this.size>8 || this.bytes>imageLimit) {
      const first=this.keys().next();
      if(first.done) break;
      this.delete(first.value);
    }
  }
  override delete(key:string) {
    this.bytes-=this.sizes.get(key)??0;
    this.sizes.delete(key);
    return super.delete(key);
  }
  override clear() {
    super.clear();
    this.sizes.clear();
    this.bytes=0;
  }
}

export function pdfRasterPreviewScale(page:{width:number;height:number}, scale:number, ratio:number): number {
  const {width,height}=resolvePdfCanvasBitmapSize(page,scale,ratio);
  return width<=4096 && height<=4096 && width*height<=12_000_000 ? scale
    : Math.min(scale,1600/(Math.max(page.width,page.height)*ratio));
}

function boundsOnPage(paper:DOMRect, view:DOMRect, rotation:number): [number,number,number,number] | undefined {
  const left=Math.max(0,(view.left-viewportOverscan-paper.left)/paper.width);
  const right=Math.min(1,(view.right+viewportOverscan-paper.left)/paper.width);
  const top=Math.max(0,(view.top-viewportOverscan-paper.top)/paper.height);
  const bottom=Math.min(1,(view.bottom+viewportOverscan-paper.top)/paper.height);
  if (!(left<right && top<bottom)) return;
  if (rotation===90) return [top,1-right,bottom,1-left];
  if (rotation===180) return [1-right,1-bottom,1-left,1-top];
  if (rotation===270) return [1-bottom,left,1-top,right];
  return [left,top,right,bottom];
}

export function mountPdfRasterTiles(stage:HTMLElement, viewport:HTMLElement, page:PdfPreviewPage, resources:PdfRenderResources, scale:number, ratio:number) {
  const {width,height}=resolvePdfCanvasBitmapSize(page,scale,ratio);
  const layer=element('div','pdf-page-tiles');
  layer.setAttribute('aria-hidden','true');
  const live = new Map<string,HTMLCanvasElement>();
  const images=new TileImages();
  let painting:HTMLCanvasElement|undefined;
  let evictions=0;
  function release(canvas:HTMLCanvasElement) {
    canvas.remove();
    if(canvas===painting) return;
    canvas.width=canvas.height=0;
    evictions++;
  }
  function account() {
    let bytes=0;
    for(const canvas of live.values()) bytes+=canvas.width*canvas.height*4;
    if(painting && ![...live.values()].includes(painting)) bytes+=painting.width*painting.height*4;
    layer.dataset.tileBytes=String(bytes);
    layer.dataset.tileEvictions=String(evictions);
    layer.dataset.imageBytes=String(images.bytes);
    layer.dataset.imageEntries=String(images.size);
  }
  const controller=new AbortController();
  const signal=controller.signal;
  let wanted = new Map<string,Tile>();
  const failed=new Set<string>();

  async function pump() {
    if (painting || signal.aborted) return;
    const target=[...wanted].find(([key])=>!live.has(key) && !failed.has(key));
    if (!target) return;
    const [key,tile]=target;
    const canvas=element('canvas','pdf-page-tile');
    live.set(key,canvas);
    painting=canvas;
    try {
      await renderPdfPageToCanvas({canvas,
  page: page,
  renderResources: resources,scale,devicePixelRatio:ratio,rasterTile:tile,sharedImageCache:images,
        signal,browserRuntime:{window,document}});
      if (signal.aborted || live.get(key)!==canvas || !wanted.has(key)) return;
      const {x,y,width:w,height:h}=tile;
      canvas.style.left=x/width*100+'%';
      canvas.style.top=y/height*100+'%';
      canvas.style.inlineSize=w/width*100+'%';
      canvas.style.blockSize=h/height*100+'%';
      canvas.dataset.tileX=String(x);
      canvas.dataset.tileY=String(y);
      layer.append(canvas);
    } catch {
      // Fall back to the overview until the next refresh.
      if(live.get(key)===canvas) {live.delete(key);failed.add(key);}
    } finally {
      painting=undefined;
      if(live.get(key)!==canvas) release(canvas);
      account();
      void pump();
    }
  }

  return {
    layer,
    refresh(rotation:number) {
      if (signal.aborted) return;
      const bounds=boundsOnPage(stage.getBoundingClientRect(),viewport.getBoundingClientRect(),rotation);
      const next = new Map<string,Tile>();
      if (bounds) {
        const [left,top,right,bottom]=bounds;
        const fromX=Math.floor(left*width/tileSide)*tileSide, fromY=Math.floor(top*height/tileSide)*tileSide;
        for(let y=fromY; y<bottom*height; y+=tileSide) {
          for(let x=fromX; x<right*width; x+=tileSide) {
            next.set(`${x}:${y}`,{x,y,width:Math.min(tileSide,width-x),height:Math.min(tileSide,height-y)});
          }
        }
      }
      // At exceptional zoom or DPI keep the nearest tiles over the overview.
      if(next.size>tileLimit && bounds) {
        const cx=(itemAt(bounds, 0)+itemAt(bounds, 2))*width/2,cy=(itemAt(bounds, 1)+itemAt(bounds, 3))*height/2;
        const distance=(t:Tile)=>Math.hypot(t.x+t.width/2-cx,t.y+t.height/2-cy);
        for(const [key] of [...next].sort((a,b)=>distance(a[1])-distance(b[1])).slice(tileLimit)) next.delete(key);
      }
      wanted=next;
      failed.clear();
      for (const [key,canvas] of live) if (!wanted.has(key)) { release(canvas); live.delete(key); }
      account();
      void pump();
    },
    dispose() {
      controller.abort();
      layer.remove();
      wanted.clear();
      failed.clear();
      for(const canvas of live.values()) release(canvas);
      live.clear();
      images.clear();
      account();
    },
  };
}
