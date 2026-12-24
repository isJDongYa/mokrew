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
import type { SlideCommand } from './slide-command.js';
import type { OfficeOption, OfficeTools } from '@mokrew/document/ui/office-ribbon';
import { button, element, field, input } from '@mokrew/workbench/ui/elements';
import { itemAt, object, records, stringValue, type Fields } from '@mokrew/contracts/field-values';
import { type Caption } from '@mokrew/workbench/ui/values';

export function presentationAddress(address:string) {
  const target = address.trim();
  if (!target) return null;
  if (target.startsWith('/') && !target.startsWith('//')) {
    const url = new URL('file:///');
    url.pathname = target;
    return {kind:'file',target:url.href};
  }
  return {kind:/^file:/iu.test(target)?'file':'external',target};
}

export function openDrawingActions(tools:OfficeTools<SlideCommand>,anchor:HTMLElement,shape:Fields,slide:Fields,pages:Fields[],pageOptions:OfficeOption[],
  change:(event:string,action:NonNullable<SlideCommand['action']>|null)=>SlideCommand) {
  const label=(caption:Caption)=>tools.label(caption);
  const panel=element('div','menu form-popover');
  panel.setAttribute('aria-label',label(['动作设置','Action settings']));
  const form=element('form');
  panel.append(form);
  const sounds=new Map<string,string>();
  for(const item of records(slide.elements)){
    for(const key of ['clickAction','hoverAction']){
      const sound=object(object(item[key]).sound);
      const resource=stringValue(sound.resourceId);
      if(resource&&sound.relationshipId)sounds.set(resource,stringValue(sound.name)||resource.split('/').pop()||resource);
    }
  }
  const restrictions:Record<string,Caption>={
    program:['运行程序（不支持执行）','Run program (execution unavailable)'],
    macro:['宏（不支持执行）','Macro (execution unavailable)'],
    ole:['对象动作（无可用宿主）','Object action (host unavailable)'],
  };
  const events=(['click','hover'] as const).map(event=>{
    const previous=object(shape[event+'Action']),setting=object(previous.actionSetting);
    const operation=stringValue(setting.kind);
    const page=pages.find(item=>item.partPath===previous.target||item.id===previous.targetSlideId);
    const media=event==='click'&&(shape.type==='audio'||shape.type==='video');
    const file=operation==='file',addressable=file||previous.kind==='external';
    const initial=previous.kind==='slide'&&page?stringValue(page.id)
      : previous.kind==='relative'?stringValue(previous.jump):media&&operation==='media'?'media'
      : addressable?'address':previous.kind?'keep':'';
    const options:OfficeOption[]=[
      ['',['无动作','No action']],
      ['nextSlide',['下一张幻灯片','Next slide']],['previousSlide',['上一张幻灯片','Previous slide']],
      ['firstSlide',['第一张幻灯片','First slide']],['lastSlide',['最后一张幻灯片','Last slide']],
      ['endShow',['结束放映','End show']],['address',['网址或本机文件','Web address or local file']],
      ...pageOptions,
    ];
    if(media)options.splice(1,0,['media',['播放媒体','Play media']]);
    const unavailable=previous.kind==='unresolved' && operation==='slide';
    if(initial==='keep')options.unshift(['keep',unavailable
      ? ['保留失效动作（不跳转）','Keep unavailable action (no jump)'] : ['保留原动作','Keep existing action']]);
    const title=label(event==='click'?['单击时','On click']:['鼠标悬停时','On hover']);
    const select=element('select');
    select.dataset.actionTrigger=event;
    select.setAttribute('aria-label',title);
    for(const [value,caption] of options)select.append(new Option(label(caption),value));
    for(const [value,caption] of Object.entries(restrictions)){
      const choice=new Option(label(caption),value);choice.disabled=true;select.append(choice);
    }
    select.value=initial;
    form.append(field(title,select));
    const original=stringValue(file?previous.relationshipTarget:previous.target);
    const address=input(label(['网址或本机文件','Web address or local file']),addressable?original:'');
    address.setAttribute('aria-label',title+label(['地址',' address']));
    const addressField=field(title+label(['地址',' address']),address);
    const imported=input('',stringValue(previous.relationshipTarget??setting.name??previous.rawAction));
    imported.disabled=true;
    const importedLabel=title+' · '+label(unavailable
      ? ['目标幻灯片不可用，请重选目标或清除动作','Target missing. Choose a slide or clear this action']
      : restrictions[operation]??['已有动作（只读）','Existing action (read only)']);
    imported.setAttribute('aria-label',importedLabel);
    const importedField=field(importedLabel,imported);
    const sound=object(previous.sound),cue=stringValue(sound.resourceId);
    const audio=element('select');
    audio.setAttribute('aria-label',title+label(['播放声音',' sound']));
    audio.dataset.actionSound=event;
    audio.append(new Option(label(['无声音','No sound']),''));
    for(const [id,name] of sounds)audio.append(new Option(name,id));
    if(sound.name&&!cue)audio.append(new Option(stringValue(sound.name),'keep'));
    audio.value=cue||(sound.name?'keep':'');
    const originalAudio=audio.value;
    const soundField=field(title+label(['播放声音',' sound']),audio);
    const update=()=>{
      addressField.hidden=select.value!=='address';
      address.disabled=addressField.hidden;
      importedField.hidden=select.value!=='keep';
      soundField.hidden=!sounds.size&&!originalAudio;
      audio.disabled=!select.value||select.value==='keep';
    };
    select.addEventListener('change',update);
    update();
    return {
      fields:[addressField,importedField,...(sounds.size||originalAudio?[soundField]:[])],
      command(){
        const value=select.value;
        if(value==='keep'||value===initial&&(value!=='address'||address.value.trim()===original)&&
          (audio.disabled||audio.value===originalAudio)) return [];
        if(value==='')return [change(event,null)];
        if(value==='address'&&!address.value.trim())throw new Error(label(['请输入链接地址','Enter a link address']));
        const action=value==='address'?presentationAddress(address.value):value==='media'?{kind:'media'}
          :pageOptions.some(([id])=>id===value)?{kind:'slide',targetSlideId:value}:{kind:'relative',jump:value};
        if (!action) return [change(event,null)];
        return [change(event,{...action,...(audio.value!==originalAudio?{soundResourceId:audio.value||null}:{})})];
      },
    };
  });
  for(const handler of events)form.append(...handler.fields);
  form.append(element('p','',label(['程序、宏和嵌入对象动作仅保留。本机文件链接不会自动打开。','Programs, macros and embedded actions are preserved only. Local file links do not open automatically.'])));
  const feedback=element('p','form-popover-error');
  feedback.hidden=true;
  feedback.setAttribute('role','alert');
  const actions=element('div','actions form-popover-actions');
  const submit=element('button','primary-button',tools.app.tr('confirm'));
  submit.type='submit';
  const cancel=button(tools.app.tr('cancel'),()=>close(),undefined,'flat-button');
  actions.append(cancel,submit);form.append(feedback,actions);
  const close=tools.app.popups.dialog(anchor.getBoundingClientRect(),panel,()=>{
    if(anchor.isConnected)anchor.focus({preventScroll:true});
  });
  form.addEventListener('submit',event=>{
    event.preventDefault();
    if(submit.disabled)return;
    submit.disabled=cancel.disabled=true;
    tools.app.act(async()=>{
      try {
        const commands=events.flatMap(item=>item.command());
        if(commands.length)await tools.dispatch(commands.length===1?itemAt(commands, 0):{kind:'document.batch',commands});
        close();
      } catch(error){
        feedback.textContent=error instanceof Error?error.message:String(error);feedback.hidden=false;
      } finally {submit.disabled=cancel.disabled=false}
    });
  });
}
