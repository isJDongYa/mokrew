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
import { button, element, field, input, textButton } from '@mokrew/workbench/ui/elements';
import { officeLabel, type Caption } from '@mokrew/workbench/ui/values';
import type { Workbench } from '@mokrew/growth.web/ui/web';

type Settings = { seconds:number; signal:boolean; reminder:number };
type Label = (caption:Caption)=>string;
const preferences=new WeakMap<AbortSignal,Settings>();
const defaults=(parent:AbortSignal)=>preferences.get(parent)??{seconds:1200,signal:false,reminder:0};
function beep() {
  const audio=new AudioContext();
  const source=audio.createOscillator();
  const gain=audio.createGain();
  source.frequency.value=880;
  gain.gain.value=.09;
  gain.gain.exponentialRampToValueAtTime(.001,audio.currentTime+.45);
  source.connect(gain).connect(audio.destination);
  source.onended=()=>{void audio.close()};
  source.start();
  source.stop(audio.currentTime+.46);
}

function countdown(local:Label,output:HTMLOutputElement,settings:Settings,done:()=>void) {
  let remaining=settings.seconds*1000;
  let deadline=0;
  let interval:number|undefined;
  const stop=()=>{window.clearInterval(interval);interval=undefined};
  function paint() {
    const seconds=Math.ceil(remaining/1000);
    const clock=[Math.floor(seconds/3600),Math.floor(seconds/60)%60,seconds%60].map(value=>String(value).padStart(2,'0')).join(':');
    output.classList.toggle('office-clock-alert',seconds<=settings.reminder*60);
    output.value=clock+(interval===undefined && seconds?' · '+local(['已暂停','Paused']):'');
  }
  function tick() {
    remaining=Math.max(0,deadline-performance.now());
    paint();
    if (remaining>0) return;
    stop();
    if (settings.signal) beep();
    done();
  }
  function resume() {
    if (interval!==undefined) return;
    if(!remaining) remaining=settings.seconds*1000;
    deadline=performance.now()+remaining;
    interval=window.setInterval(tick,100);
    tick();
  }
  function pause() {
    if (interval===undefined) return;
    stop();
    tick();
  }
  resume();
  return {pause,resume,stop,running:()=>interval!==undefined,ended:()=>remaining===0};
}

export function openSlideCountdown(app:Workbench,parent:AbortSignal,start:()=>void,live=false) {
  if (parent.aborted) return;
  const local:Label=label=>officeLabel(app,label);
  const settings=defaults(parent);
  const dialog=element('dialog','office-slide-countdown');
  const title=local(['放映倒计时','Slide show countdown']);
  dialog.setAttribute('aria-label',title);
  const form=element('form');
  const setup=element('div','office-slide-timer-setup');
  function number(caption:Caption,value:number,max:number) {
    const name=local(caption);
    const control=input(name,String(value),'number');
    control.min='0';
    control.max=String(max);
    control.required=true;
    setup.append(field(name,control));
    return control;
  }
  const h=number(['时','Hours'],Math.floor(settings.seconds/3600),99);
  const m=number(['分','Minutes'],Math.floor(settings.seconds/60)%60,59);
  const s=number(['秒','Seconds'],settings.seconds%60,59);
  const reminder=number(['高亮提醒（剩余分钟，0 关闭）','Highlight at minutes left (0 off)'],settings.reminder,5999);
  const sound=local(['结束时播放声音','Play sound when finished']);
  const signal=input(sound,'','checkbox');
  signal.checked=settings.signal;
  setup.append(field(sound,signal));
  const output=element('output');
  output.hidden=true;
  const go=textButton(local(['开始倒计时','Start countdown']),()=>{},'timer','primary-button');
  go.type='submit';
  const row=element('div','office-row');
  let timer:ReturnType<typeof countdown>|undefined;
  const save=button(local(['保存设置','Save settings']),()=>{if(form.reportValidity())commit(false)},'check');
  const pause=local(['暂停倒计时','Pause countdown']);
  const toggle=button(pause,()=>{
    if (!timer) return;
    if(timer.running())timer.pause();else timer.resume();
    const label=timer.running()?pause:local(['继续倒计时','Resume countdown']);
    toggle.title=label;
    toggle.setAttribute('aria-label',label);
  },'timer');
  toggle.hidden=true;
  row.append(button(app.tr('cancel'),()=>dialog.close(),'x'),toggle,save,go);
  form.append(element('strong','',title),setup,output,row);
  dialog.append(form);
  const close=()=>{timer?.stop();dialog.close();dialog.remove()};
  parent.addEventListener('abort',close,{once:true});
  dialog.addEventListener('close',()=>{parent.removeEventListener('abort',close);close()},{once:true});
  const total=()=>h.valueAsNumber*3600+m.valueAsNumber*60+s.valueAsNumber;
  function validate() {
    s.setCustomValidity(total()===0?local(['倒计时必须大于零','Enter a positive duration']):'');
  }
  form.onchange=form.oninput=validate;
  function commit(run:boolean) {
    validate();
    if(timer || !form.reportValidity())return;
    const next={seconds:total(),signal:signal.checked,reminder:reminder.valueAsNumber};
    preferences.set(parent,next);
    if(!run||live) {
      close();
      if(run)start();
      return;
    }
    go.hidden=setup.hidden=save.hidden=true;
    toggle.hidden=output.hidden=false;
    toggle.focus();
    timer=countdown(local,output,next,()=>{if (dialog.open && !parent.aborted) {close();start()}});
  }
  form.onsubmit=event=>{event.preventDefault();commit(true)};
  document.body.append(dialog);
  dialog.showModal();
  m.select();
  return close;
}

export function showTimer(app:Workbench,parent:AbortSignal,dialog:HTMLDialogElement) {
  const local:Label=label=>officeLabel(app,label);
  const output=element('output','office-show-clock');
  output.setAttribute('aria-label',local(['倒计时','Countdown']));
  let active:ReturnType<typeof countdown>|undefined;
  let close:(()=>void)|undefined;
  function start() {
    active?.stop();
    dialog.append(output);
    active=countdown(local,output,defaults(parent),()=>{});
  }
  function dispose() {
    active?.stop();
    active=undefined;
    output.remove();
    close?.();
    close=undefined;
  }
  const entries=()=>[
    {label:local(['编辑倒计时','Edit countdown']),run:()=>{close=openSlideCountdown(app,parent,start,true)}},
    {label:local(['开始倒计时','Start countdown']),run:start,disabled:!!active&&!active.ended()},
    {label:local(['暂停倒计时','Pause countdown']),run:()=>active?.pause(),disabled:!active?.running()},
    {label:local(['继续倒计时','Resume countdown']),run:()=>active?.resume(),disabled:!active||active.running()||active.ended()},
    {label:local(['关闭倒计时','Close countdown']),run:dispose,disabled:!active},
  ];
  return {entries,dispose};
}
