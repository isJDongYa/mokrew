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
import { pictureCarousel, pictureCarouselSpeeds } from '@mokrew/pptx-shared/pptx-picture-effects';
import type { PictureCarouselOptions } from '@mokrew/pptx-shared/pptx-picture-effects';
import { button, element, textButton } from '@mokrew/workbench/ui/elements';
import { hasKey, itemAt, numeric, object } from '@mokrew/contracts/field-values';
import { officeLabel } from '@mokrew/workbench/ui/values';
import type { Fields } from '@mokrew/contracts/field-values';
import { playSlideEffect } from './slide-animation-playback.js';
import type { Workbench } from '@mokrew/growth.web/ui/web';

export function openPictureCarousel(app: Workbench, page: {width:number;height:number}, surface: HTMLElement,
  shapes: Fields[], signal: AbortSignal, apply: (settings:PictureCarouselOptions)=>Promise<void>) {
  const label = (zh:string,en:string)=>officeLabel(app,[zh,en]);
  const dialog = element('dialog','office-picture-background pptx-picture-adjustment');
  const title = label('多图轮播','Picture carousel');
  dialog.setAttribute('aria-label',title);
  const close = ()=>dialog.close();
  const header=element('header');
  header.append(element('strong','',title),button(app.tr('close'),close,'x'));
  const body=element('div','pptx-adjustment-body');
  const controls=element('div','pptx-adjustment-fields');
  const view=element('div','pptx-carousel-preview');
  const stage=element('div','pptx-carousel-stage');
  stage.style.aspectRatio = page.width+'/'+page.height;
  stage.tabIndex=0;
  stage.setAttribute('aria-label',label('播放区域','Playback area'));
  const pictures=shapes.map(shape=>{
    const source=surface.querySelector<HTMLElement>('[data-slide-shape="'+CSS.escape(String(shape.id))+'"]');
    const frame=source?.querySelector('.slide-picture-frame');
    if(!source || !frame)throw new Error(label('请先在当前页选择可显示的图片','Select visible pictures on this slide'));
    const {width,height}=object(shape.bounds);
    return {bounds:{width:numeric(width),height:numeric(height)},rotation:numeric(shape.rotation),
      transform:source.style.transform, frame};
  });
  const status=element('span');
  status.setAttribute('role','status');
  const styles=[
    ['product',label('产品展示','Showcase')],['alternate',label('上下交替','Alternating')],
    ['center',label('中心展示','Center stage')],['detail',label('细节展示','Close up')],['arc',label('弧形滚动','Arc')],
  ] as const;
  let settings:PictureCarouselOptions={mode:'carousel',style:'product',durationMs:pictureCarouselSpeeds.normal,
    repeatTimes:1,trigger:'afterPrevious'};
  function choices(title:string,items:readonly (readonly [string,string])[],active:string,choose:(value:string)=>void) {
    const wrap=element('div','pptx-carousel-options');
    wrap.setAttribute('role','group');
    wrap.setAttribute('aria-label',title);
    wrap.append(element('strong','',title));
    for(const [value,caption] of items){
      const option=element('button','',caption);
      option.type='button';
      option.value=value;
      option.setAttribute('aria-pressed',String(value===active));
      option.onclick=()=>{
        for(const item of wrap.querySelectorAll('button'))item.setAttribute('aria-pressed',String(item===option));
        choose(value);
        render();
      };
      wrap.append(option);
    }
    return wrap;
  }
  const gallery=element('div','pptx-carousel-gallery');
  function showGroup(id:string) {
    const items=id==='stack'?styles.slice(0,2):styles.slice(2);
    settings.style=itemAt(items, 0)[0];
    gallery.replaceChildren(choices(label('样式','Style'),items,settings.style,value=>{
      const style=items.find(([id])=>id===value);
      if(style)settings.style=style[0];
    }));
  }
  showGroup('stack');
  controls.append(choices(label('分类','Category'),[['stack',label('叠压','Stacked')],['row',label('水平','Horizontal')]],'stack',showGroup),
    gallery,choices(label('速度','Speed'),[['verySlow',label('很慢','Very slow')],['slow',label('慢','Slow')],
      ['normal',label('正常','Normal')],['fast',label('快','Fast')]],'normal',value=>{
      if (hasKey(pictureCarouselSpeeds, value)) settings.durationMs=pictureCarouselSpeeds[value];
    }),choices(label('切换','Advance'),[['afterPrevious',label('自动','Automatic')],['onClick',label('手动','Manual')]],
      settings.trigger,value=>{settings.trigger=value==='onClick'?'onClick':'afterPrevious'}),
    choices(label('轮播次数','Cycles'),[1,2,5,10].map(n=>[String(n),n+label(' 次','×')]),'1',
      value=>{settings.repeatTimes=Number(value)}),
    element('small','',label('应用后每张图都能单独替换和编辑。可在动画窗格调整路径和时长。',
      'Each picture remains editable. Change paths and durations in the animation pane.')));
  const preview=textButton(label('预览效果','Preview'),()=>settings.trigger==='onClick'?arm():play(),'play');
  const stop=textButton(label('停止','Stop'),()=>reset(),'square');
  const save=textButton(label('应用轮播','Apply carousel'),()=>app.act(async()=>{
    reset();
    save.disabled=true;
    controls.inert=true;
    try {await apply({...settings});close()} finally {save.disabled=false;controls.inert=false}
  }),'check');
  const footer=element('footer');
  footer.append(status,preview,stop,textButton(label('取消','Cancel'),close,'x'),save);
  let cards=pictureCarousel(page,pictures,settings);
  let running:Animation[]=[];
  let waiting=false;
  function reset() {
    waiting=false;
    const active=running;
    running=[];
    active.forEach(animation=>animation.cancel());
    preview.disabled=false;
    stop.disabled=true;
    status.textContent=cards.length+label(' 张',' pictures')+' · '+settings.durationMs/1000+label(' 秒 / 次',' s / cycle');
  }
  function render(){
    cards=pictureCarousel(page,pictures,settings);
    reset();
    stage.replaceChildren(...cards.map(({source,bounds})=>{
      const picture=itemAt(pictures, source);
      const node=element('div','pptx-carousel-card');
      Object.assign(node.style,{left:bounds.x/page.width*100+'%',top:bounds.y/page.height*100+'%',
        width:bounds.width/page.width*100+'%',height:bounds.height/page.height*100+'%',transform:picture.transform});
      node.append(picture.frame.cloneNode(true));
      return node;
    }));
  }
  function arm(){
    reset();
    waiting=true;
    stop.disabled=false;
    preview.disabled=true;
    status.textContent=label('单击播放区域开始','Click the preview to start');
    stage.focus();
  }
  function play(){
    reset();
    stop.disabled=false;
    preview.disabled=true;
    status.textContent=label('正在预览','Playing');
    const active=cards.flatMap((card,i)=>{
      const node = stage.children[i];
      return node instanceof HTMLElement ? playSlideEffect(node,stage,
      {...settings,presetClass:'path',motionPath:card.motionPath},0,false,'preview') : [];
    });
    running=active;
    void Promise.allSettled(active.map(animation=>animation.finished)).then(()=>{if(active===running)reset()});
  }
  stage.onclick=()=>{if(waiting)play()};
  stage.onkeydown=event=>{
    if(waiting && ['Enter',' '].includes(event.key)){event.preventDefault();play()}
  };
  view.append(stage);
  body.append(view,controls);
  dialog.append(header,body,footer);
  signal.addEventListener('abort',close,{once:true});
  dialog.addEventListener('close',()=>{
    reset();
    signal.removeEventListener('abort',close);
    dialog.remove();
  },{once:true});
  document.body.append(dialog);
  dialog.showModal();
  render();
}
