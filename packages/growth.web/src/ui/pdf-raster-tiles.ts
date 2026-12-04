import { renderPdfPageToCanvas, resolvePdfCanvasBitmapSize } from '@mokrew/document/canvas/pdfCanvasDevice';
import { element } from './dom.js';
import type { Fields } from './office-ribbon.js';

type Tile={x:number;y:number;width:number;height:number};
const tileSide=1024;
const viewportOverscan=112;

export function pdfRasterPreviewScale(page:{width:number;height:number}, scale:number, ratio:number): number {
  const {width,height}=resolvePdfCanvasBitmapSize(page,scale,ratio);
  return width<=4096 && height<=4096 && width*height<=12_000_000 ? scale
    : Math.min(scale,1600/(Math.max(page.width,page.height)*ratio));
}

function boundsOnPage(paper:DOMRect, view:DOMRect, rotation:number) {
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

export function mountPdfRasterTiles(stage:HTMLElement, viewport:HTMLElement, page:Fields, resources:unknown, scale:number, ratio:number) {
  const {width,height}=resolvePdfCanvasBitmapSize(page,scale,ratio);
  const layer=element('div','pdf-page-tiles');
  layer.setAttribute('aria-hidden','true');
  const live = new Map<string,HTMLCanvasElement>();
  const images = new Map();
  const controller=new AbortController();
  const signal=controller.signal;
  let wanted = new Map<string,Tile>();
  let busy=false;

  async function pump() {
    if (busy || signal.aborted) return;
    const target=[...wanted].find(([key])=>!live.has(key));
    if (!target) return;
    const [key,tile]=target;
    const canvas=element('canvas','pdf-page-tile');
    live.set(key,canvas);
    busy=true;
    try {
      await renderPdfPageToCanvas({canvas,page,renderResources:resources,scale,devicePixelRatio:ratio,rasterTile:tile,sharedImageCache:images,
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
    } catch { /* Keep the overview for a tile that cannot be rendered. */ }
    finally { busy=false; void pump(); }
  }

  return {
    layer,
    refresh(rotation:number) {
      if (signal.aborted) return;
      const bounds=boundsOnPage(stage.getBoundingClientRect(),viewport.getBoundingClientRect(),rotation);
      const next = new Map<string,Tile>();
      if (bounds) {
        const [left,top,right,bottom]=bounds;
        const fromX=Math.floor(left!*width/tileSide)*tileSide, fromY=Math.floor(top!*height/tileSide)*tileSide;
        for(let y=fromY; y<bottom!*height; y+=tileSide) {
          for(let x=fromX; x<right!*width; x+=tileSide) {
            next.set(`${x}:${y}`,{x,y,width:Math.min(tileSide,width-x),height:Math.min(tileSide,height-y)});
          }
        }
      }
      wanted=next;
      for (const [key,canvas] of live) if (!wanted.has(key)) { canvas.remove(); live.delete(key); }
      void pump();
    },
    dispose() {
      controller.abort();
      layer.remove();
      wanted.clear();
      live.clear();
      images.clear();
    },
  };
}
