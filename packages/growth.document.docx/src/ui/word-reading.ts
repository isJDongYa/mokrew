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
type Reading = {paused:boolean; pause():void; resume():void; stop():void};

export function wordReading(signal:AbortSignal, unavailable:()=>void){
  let active:Reading|undefined;
  const stop=()=>{
    const previous=active;
    active=undefined;
    previous?.stop();
  };
  signal.addEventListener('abort',stop,{once:true});
  const start=(text:string)=>{
    if(signal.aborted||!text.trim())return;
    stop();
    const synth=window.speechSynthesis;
    const language=/\p{Script=Han}/u.test(text)?'zh-CN':navigator.language;
    const locale=itemAt(language.split('-'), 0).toLowerCase();
    let pending=true, timer:number|undefined;
    const task:Reading={
      paused:false,
      pause(){task.paused=true;if(!pending)synth.pause()},
      resume(){task.paused=false;if(!pending)synth.resume()},
      stop(){
        clear();
        if(!pending){
          synth.cancel();
          if(task.paused)synth.resume();
        }
      },
    };
    const clear=()=>{
      window.clearTimeout(timer);
      synth.removeEventListener('voiceschanged',load);
    };
    const fail=()=>{
      if(active!==task)return;
      clear();active=undefined;unavailable();
    };
    const load=()=>{
      if(active!==task||!pending)return;
      const voices=synth.getVoices().filter(v=>v.localService);
      if(!voices.length)return;
      const matching=voices.filter(v=>v.lang.toLowerCase().split(/[-_]/u)[0]===locale);
      const voice=matching.find(v=>v.lang.replace('_','-')===language&&v.default)
        ??matching.find(v=>v.lang.replace('_','-')===language)
        ??matching[0]??voices.find(v=>v.default)??voices[0];
      if(!voice)return;
      clear();
      const next=new SpeechSynthesisUtterance(text);
      next.voice=voice;
      next.lang=voice.lang;
      next.onend=()=>{if(active===task)active=undefined};
      next.onerror=fail;
      pending=false;
      synth.speak(next);
      if(task.paused)synth.pause();
    };
    active=task;
    // Chromium discovers system voices asynchronously on the first request.
    // Waiting avoids sending the selection to an unspecified default service.
    synth.addEventListener('voiceschanged',load);
    timer=window.setTimeout(fail,5000);
    load();
  };
  return {start,stop,current:()=>active};
}
