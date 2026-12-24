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
import { optionalField } from '@mokrew/contracts/field-values';
import { element } from '@mokrew/workbench/ui/elements';
import { chartCanvasHeight, chartCanvasWidth } from '@mokrew/document/ui/office-chart-hit';
import type { ChartHit, ChartHitList } from '@mokrew/document/ui/office-chart-hit';

type Part = ChartHit | (Omit<ChartHit,'kind'> & {kind:'series'|'grid'});

export function installSheetChartSelection(node:HTMLElement,regions:ChartHitList,active:()=>boolean,zoom:()=>number,
  rotation:number,local:(zh:string,en:string)=>string,changed:(series:number|undefined)=>void,signal:AbortSignal) {
  let selected:Part|undefined;
  let pressed:{id:number;x:number;y:number;target:ChartHit} | undefined;
  const marker=element('div','worksheet-chart-part');
  marker.hidden=true;
  marker.setAttribute('aria-hidden','true');
  node.append(marker);
  const layout = () => {
    const scale = Math.min(node.clientWidth/chartCanvasWidth,node.clientHeight/chartCanvasHeight);
    return {scale,left:(node.clientWidth-chartCanvasWidth*scale)/2,top:(node.clientHeight-chartCanvasHeight*scale)/2};
  };
  function paint(): void {
    if (!selected) { marker.hidden=true; return }
    const {scale,left,top}=layout(),[x,y,width,height]=selected.box;
    marker.hidden=false;
    Object.assign(marker.style,{left:left+x*scale+'px',top:top+y*scale+'px',width:width*scale+'px',height:height*scale+'px'});
  }
  function show(part?:Part): void {
    selected=part;
    if(part?.kind==='axis'||part?.kind==='grid')node.dataset.chartAxis=part.label;
    else delete node.dataset.chartAxis;
    if (!part) {
      node.removeAttribute('data-chart-part');
      node.removeAttribute('aria-description');
      delete node.dataset.chartSeries;
      delete node.dataset.chartPoint;
    } else {
      node.dataset.chartPart=part.kind;
      if (part.seriesIndex!==undefined) node.dataset.chartSeries=String(part.seriesIndex);
      else delete node.dataset.chartSeries;
      if (part.kind==='point' && part.pointIndex!==undefined) node.dataset.chartPoint=String(part.pointIndex);
      else delete node.dataset.chartPoint;
      const label = ({
        title:local('图表标题','Chart title'),grid:local('主要网格线','Major gridlines'),axis:local('坐标轴','Axis'),plot:local('绘图区','Plot area'),
        legend:local('图例','Legend'),series:local('数据系列','Series'),point:local('数据点','Data point'),
      })[part.kind];
      const detail = part.kind==='axis' ? part.label==='category' ? local('类别','Category')
        : part.label==='secondary' ? local('次要数值','Secondary value') : local('数值','Value') : part.label;
      node.setAttribute('aria-description',[label,detail].filter(Boolean).join(' · '));
    }
    paint();
    changed(part?.seriesIndex);
  }
  function series(index:number) {
    const entries=regions.filter(part=>part.kind==='point' && part.seriesIndex===index);
    if (!entries.length) return;
    const left=Math.min(...entries.map(part=>part.box[0])),top=Math.min(...entries.map(part=>part.box[1]));
    const right=Math.max(...entries.map(part=>part.box[0]+part.box[2])),bottom=Math.max(...entries.map(part=>part.box[1]+part.box[3]));
    const name=regions.find(part=>part.kind==='legend' && part.seriesIndex===index)?.label;
    return {kind:'series',seriesIndex:index,box:[left,top,right-left,bottom-top],...optionalField('label', name)} satisfies Part;
  }
  node.addEventListener('worksheet-chart-target',event=>{
    if(!active())return;
    if (!(event instanceof CustomEvent)) return;
    const detail: unknown = event.detail;
    if(typeof detail!=='string')return;
    const [kind,source,point]=detail.split(':');
    if(kind==='chart'){show();return}
    if(kind==='series'){show(series(Number(source)));return}
    if(kind==='axis'||kind==='grid'){
      const part=regions.find(r=>r.kind==='axis'&&r.label===source);
      const plot=regions.find(r=>r.kind==='plot');
      if(part)show(kind==='axis'?part:{...part,kind:'grid',box:plot?.box??part.box});
      return;
    }
    const region=regions.find(r=>r.kind===kind&&(kind!=='point'||r.seriesIndex===Number(source)&&r.pointIndex===Number(point)));
    if(region)show(region);
  },{signal});
  function hit(x:number,y:number): ChartHit | undefined {
    const {scale,left,top}=layout();
    if (!scale) return;
    const frame=node.getBoundingClientRect();
    const physical=zoom(),angle=-rotation*Math.PI/180;
    const dx=(x-frame.left-frame.width/2)/physical,dy=(y-frame.top-frame.height/2)/physical;
    const px=(dx*Math.cos(angle)-dy*Math.sin(angle)+node.clientWidth/2-left)/scale;
    const py=(dx*Math.sin(angle)+dy*Math.cos(angle)+node.clientHeight/2-top)/scale;
    return regions.findLast(region=>{
      if (region.contains) return region.contains(px,py);
      const [x,y,width,height]=region.box;
      return px>=x&&px<x+width&&py>=y&&py<y+height;
    });
  }
  function select(target:ChartHit): void {
    if (target.kind!=='point') { show(target); return }
    if (!selected || !['plot','series','point'].includes(selected.kind)) show(regions.find(part=>part.kind==='plot'));
    else if (selected.kind==='plot' || selected.seriesIndex!==target.seriesIndex) {
      show(target.seriesIndex===undefined ? target : series(target.seriesIndex) ?? target);
    } else show(target);
  }
  node.addEventListener('pointerdown',event=>{
    if (event.button!==0 || !active() || event.altKey || !(event.target instanceof HTMLCanvasElement)) return;
    const target=hit(event.clientX,event.clientY);
    if (!target) return;
    event.preventDefault();
    event.stopImmediatePropagation();
    node.focus({preventScroll:true});
    pressed={id:event.pointerId,x:event.clientX,y:event.clientY,target};
  },{capture:true,signal});
  window.addEventListener('pointerup',event=>{
    if (!pressed || pressed.id!==event.pointerId) return;
    const pick=pressed;
    pressed=undefined;
    if (active() && Math.hypot(pick.x-event.clientX,pick.y-event.clientY)<4) select(pick.target);
  },{signal});
  window.addEventListener('pointercancel',event=>{ if (event.pointerId===pressed?.id) pressed=undefined },{signal});
  const observer=new ResizeObserver(paint);
  observer.observe(node);
  signal.addEventListener('abort',()=>observer.disconnect(),{once:true});
  return {
    clear() { pressed=undefined; show() },
    escape() {
      if (!selected) return false;
      const plot=regions.find(part=>part.kind==='plot');
      show(selected.kind==='point' && selected.seriesIndex!==undefined ? series(selected.seriesIndex) ?? plot
        : selected.kind==='series' ? plot : undefined);
      return true;
    },
  };
}
