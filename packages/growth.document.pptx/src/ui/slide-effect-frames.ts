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
import { pptxNumericLabel,type PptxEffectPreset,type PptxEffectTracks } from '@mokrew/pptx-shared/pptx-timeline';
import { transitionStart } from './slide-transition-player.js';

// Interpolate every property at the union of the authored key times. Combining
// both axes here avoids a late transform replacing a simultaneous movement.
export function effectFrames(node:HTMLElement,surface:HTMLElement,tracks:PptxEffectTracks) {
  const times=new Set<number>();
  for (const values of Object.values(tracks)) values.forEach((_,i)=>times.add(i/(values.length-1)));
  const frameHeight=tracks.stageY?surface.offsetHeight:0;
  return [...times].sort((a,b)=>a-b).map(offset=>{
    const sample=(values:readonly number[]|undefined,initial=0)=>{
      if(!values)return initial;
      const index=offset*(values.length-1),i=Math.floor(index);
      return itemAt(values, i)+(index-i)*((values[i+1]??itemAt(values, i))-itemAt(values, i));
    };
    const result:Keyframe={offset};
    if(tracks.x||tracks.y||tracks.stageY) {
      const y=tracks.stageY?sample(tracks.stageY)*frameHeight+'px':sample(tracks.y)*100+'%';
      result.translate=sample(tracks.x)*100+'% '+y;
    }
    if(tracks.rotate)result.rotate=sample(tracks.rotate)+'deg';
    if(tracks.scaleX||tracks.scaleY)result.scale=sample(tracks.scaleX,1)+' '+sample(tracks.scaleY,1);
    if(tracks.opacity)result.opacity=sample(tracks.opacity);
    return result;
  });
}

export function revealEffect(key:string) {
  const name=key.replace(/-out$/u,'').replace(/-in$/u,'');
  const masks: Record<string, string> = {checkerboard:'checker','random-bars':'randomBar',plus:'plus',circle:'circle',wedge:'wedge',
    split:'split',dissolve:'dissolve'};
  const mask = masks[name];
  if(mask)return transitionStart(mask,'out',0,0,{orientation:'vert'});
  if(name==='random-effects') {
    const choices=['checker','randomBar','circle','plus','wedge','split'];
    return transitionStart(itemAt(choices, Math.floor(Math.random()*choices.length)),'out',0,0,{orientation:'vert'});
  }
  if(name==='peek')return [{translate:'0 100%',clipPath:'inset(0 0 100% 0)'},{translate:'0 0',clipPath:'inset(0)'}];
  return undefined;
}

function animatedText(node:HTMLElement) {
  const elements=[...node.querySelectorAll<HTMLElement>('.slide-text-paragraph > :not(.slide-paragraph-marker)')];
  return elements.length?elements:[node];
}

export function emphasize(node:HTMLElement,surface:HTMLElement,entry:PptxEffectPreset,color:string,options:KeyframeAnimationOptions) {
  const animations:Animation[]=[];
  if(entry.tracks)animations.push(node.animate(effectFrames(node,surface,entry.tracks),options));
  if(entry.style) {
    const [name,value]=entry.style;
    const key=name.slice('style.'.length);
    for(const text of animatedText(node)) {
      const initial=getComputedStyle(text).getPropertyValue(key.replace(/[A-Z]/gu, letter => '-' + letter.toLowerCase()));
      const changed=key==='fontSize'?parseFloat(initial)*1.5+'px':value;
      const frames=entry.key==='bold-flash'?[initial,changed,initial]:[initial,changed];
      animations.push(text.animate(frames.map(item=>({[key]:item})),options));
    }
  }
  if(entry.tint){
    const [hue,saturation,lightness]=entry.tint;
    const target='hue-rotate('+hue+'deg) saturate('+(100+saturation)+'%) brightness('+(100+lightness)+'%)';
    const frames=[{filter:'hue-rotate(0deg) saturate(100%) brightness(100%)'},{filter:target}];
    animations.push(node.animate(frames,options));
  }
  if(entry.colorAttribute&&/^#[0-9a-f]{6}$/iu.test(color)){
    if(entry.colorAttribute==='style.color'){
      for(const text of animatedText(node)) {
        const original=getComputedStyle(text).color;
        const values=entry.key==='color-wave'?[original,color,original]:[original,color];
        animations.push(text.animate(values.map(color=>({color})),options));
      }
    }else{
      const key=entry.colorAttribute==='stroke.color'?'stroke':'fill';
      const paths=[...node.querySelectorAll<SVGPathElement>(':scope > svg.office-slide-geometry > path')]
        .filter(path=>path.style[key]!=='none');
      for(const path of paths)animations.push(path.animate([{[key]:getComputedStyle(path)[key]},{[key]:color}],options));
      if(!paths.length) {
        const paint=key==='stroke'?'borderColor':'backgroundColor';
        animations.push(node.animate([{[paint]:getComputedStyle(node)[paint]},{[paint]:color}],options));
      }
    }
  }
  return animations;
}


// Apply digits only to the playback DOM. Use the animation clock for pause,
// seek, repeats and reversal. Restore the original run boundaries on cancel.
export function animateCounter(node:HTMLElement,options:KeyframeAnimationOptions) {
  const paragraph=node.querySelector<HTMLElement>('.slide-text-paragraph')??node;
  const walker=node.ownerDocument.createTreeWalker(paragraph,NodeFilter.SHOW_TEXT);
  const pieces:{node:Text;value:string}[]=[];
  for(let part=walker.nextNode();part;part=walker.nextNode()) {
    if (part instanceof Text) pieces.push({ node: part, value: part.data });
  }
  const original=pieces.map(part=>part.value).join('');
  if(!pptxNumericLabel(original)||paragraph.isContentEditable)return;
  const raw=original.trim(),digits=raw.replace(/%$/u,''),value=Number(digits);
  const places=digits.includes('.')?itemAt(digits.split('.'), 1).length:0;
  const suffix=raw.endsWith('%')?'%':'';
  const prefix=raw.startsWith('+')?'+':'';
  const animation=node.animate([{opacity:1,visibility:'visible'},{opacity:1,visibility:'visible'}],options);
  let next=0;
  const restore=()=>{
    cancelAnimationFrame(next);
    for(const piece of pieces)piece.node.data=piece.value;
  };
  const paint=()=>{
    const progress=animation.effect?.getComputedTiming().progress;
    if(progress!=null&&progress<1) {
      const text=prefix+(value*progress).toFixed(places)+suffix;
      let offset=0;
      for(const [i,piece] of pieces.entries()){
        piece.node.data=text.slice(offset,i===pieces.length-1?undefined:offset+piece.value.length);
        offset+=piece.value.length;
      }
    }else restore();
    if(animation.playState!=='idle'&&animation.playState!=='finished')next=requestAnimationFrame(paint);
  };
  animation.addEventListener('finish',restore,{once:true});
  animation.addEventListener('cancel',restore,{once:true});
  next=requestAnimationFrame(paint);
  return animation;
}
