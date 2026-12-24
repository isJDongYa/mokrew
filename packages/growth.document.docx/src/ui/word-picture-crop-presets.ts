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
import { records, stringValue, type Fields } from '@mokrew/contracts/field-values';
import { type Caption } from '@mokrew/workbench/ui/values';
import type { OfficeTools } from '@mokrew/document/ui/office-ribbon';
import { wordPictureShapeNames } from './word-shape-menu.js';

// Use the same DrawingML geometry as shape insertion. A scalable alpha mask
// leaves the uncropped media in the document and keeps resize handles separate.
export function pictureMask(target:HTMLElement,picture:Fields,width:number,height:number) {
  const preset=stringValue(picture.cropShape);
  if (!preset || preset==='rect') return;
  const adjustments=records(picture.cropAdjustments).map(g=>({name:stringValue(g.name),formula:stringValue(g.formula)}));
  void import('@mokrew/document/drawing/shape-geometry-core').then(({resolveDrawingShapeGeometry})=>{
    const geometry=resolveDrawingShapeGeometry({kind:'preset',preset,adjustments},width,height);
    if(!('paths' in geometry))return;
    const namespace='http://www.w3.org/2000/svg';
    const artwork=document.createElementNS(namespace,'svg');
    for(const part of geometry.paths){
      if(part.fill==='none')continue;
      const path=document.createElementNS(namespace,'path');
      path.setAttribute('d',part.d);
      artwork.append(path);
    }
    if(!artwork.childElementCount)return;
    let view=[0,0,width,height];
    // DrawingML callouts may have a tail outside the nominal shape bounds.
    // Map the full silhouette into the frame instead of clipping the tail.
    if(/callout$/i.test(preset)){
      const probe=document.createElementNS(namespace,'svg');
      probe.style.cssText='position:fixed;visibility:hidden;pointer-events:none;width:0;height:0';
      probe.append(artwork);
      document.body.append(probe);
      try{
        const bounds=artwork.getBBox();
        const x=Math.min(0,bounds.x),y=Math.min(0,bounds.y);
        view=[x,y,Math.max(width,bounds.x+bounds.width)-x,Math.max(height,bounds.y+bounds.height)-y];
      }finally{probe.remove()}
    }
    artwork.setAttribute('viewBox',view.join(' '));
    artwork.setAttribute('preserveAspectRatio','none');
    const svg=new XMLSerializer().serializeToString(artwork);
    target.style.maskImage='url("data:image/svg+xml,'+encodeURIComponent(svg)+'")';
    target.style.maskSize='100% 100%';
    target.dataset.wordPictureMask=preset;
  });
}

const groups: [Caption, RegExp][]=[
  [['矩形','Rectangles'], /rect$/i],
  [['基本形状','Basic shapes'],/^(ellipse|triangle|rtTriangle|trapezoid|parallelogram|diamond|pentagon|hexagon|octagon|decagon|heart|moon|sun|cloud|can|cube|donut|pie|teardrop|plaque|bevel|gear6)$/],
  [['箭头总汇','Block arrows'], /arrow$/i],
  [['公式形状','Equation shapes'], /^math/],
  [['流程图','Flowchart'], /^flowChart/],
  [['星与旗帜','Stars and banners'], /^(star|ribbon|irregularSeal|ellipseRibbon|wave|doubleWave|verticalScroll|horizontalScroll)/],
  [['标注','Callouts'], /^(wedge|cloudCallout)/],
];

export function pictureCropPresets(tools:OfficeTools,anchor:HTMLElement,picture:Fields,start:(ratio:number)=>void) {
  const panel=element('div','menu word-picture-presets'),tabs=element('div'),body=element('div');
  tabs.setAttribute('role','tablist');
  panel.append(tabs,body);
  const names=wordPictureShapeNames();
  const shape=element('button','',tools.label(['按形状裁剪','Crop to shape']));
  const ratio=element('button','',tools.label(['按比例裁剪','Aspect ratio']));
  const close=()=>tools.app.popups.close();
  for(const tab of [shape,ratio]){
    tab.type='button';
    tab.setAttribute('role','tab');
    tab.onclick=()=>{
      for(const candidate of [shape,ratio])candidate.setAttribute('aria-selected',String(candidate===tab));
      body.replaceChildren();
      if(tab===ratio){
        const row=element('div','word-picture-ratios');
        for(const [w,h] of [[1,1],[3,2],[4,3],[5,4],[7,5],[16,9],[16,10],[2,3],[3,4],[4,5],[5,7],[9,16],[10,16]] as const){
          const b=element('button','',w+':'+h);
          b.type='button';
          b.onclick=()=>{close();start(w/h)};
          row.append(b);
        }
        body.append(row);
      }else for(const [caption,include] of groups){
        const row=element('div','word-picture-masks');
        body.append(element('strong','',tools.label(caption)),row);
        for(const [preset,zh,en] of names){
          if(!include.test(preset))continue;
          const b=element('button'),sample=element('span');
          b.type='button';
          b.dataset.wordPicturePreset=preset;
          b.title=tools.label([zh,en]);
          b.setAttribute('aria-label',b.title);
          b.setAttribute('aria-pressed',String((picture.cropShape??'rect')===preset));
          pictureMask(sample,{cropShape:preset},28,22);
          b.append(sample);
          b.onclick=()=>{
            close();
            if((picture.cropShape??'rect')!==preset)
              tools.app.act(()=>tools.dispatch({kind:'word.setImageProperties',drawingId:picture.drawingId,cropShape:preset}));
          };
          row.append(b);
        }
      }
      body.scrollTop=0;
    };
    tabs.append(tab);
  }
  shape.click();
  tools.app.popups.open(anchor.getBoundingClientRect(),panel,true,false,'bottom');
}
