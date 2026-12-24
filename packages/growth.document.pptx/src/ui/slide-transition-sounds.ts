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
import { itemAt } from '@mokrew/contracts/field-values';
import type { OfficeTools } from '@mokrew/document/ui/office-ribbon';
import { button, element, input } from '@mokrew/workbench/ui/elements';
import { encodeBase64, type Caption } from '@mokrew/workbench/ui/values';
import type { Fields } from '@mokrew/contracts/field-values';

const cues = [
  ['boom', '爆炸', 'Boom'], ['breath', '抽气', 'Inhale'], ['hammer', '锤打', 'Hammer'],
  ['typewriter', '打字机', 'Typewriter'], ['click', '单击', 'Click'], ['electric', '电压', 'Electric'],
  ['chimes', '风铃', 'Chimes'], ['wind', '风声', 'Wind'], ['drum', '鼓声', 'Drum'],
  ['applause', '鼓掌', 'Applause'], ['laser', '激光', 'Laser'], ['drive', '疾驰', 'Drive'],
  ['arrow', '箭头', 'Arrow'], ['register', '收款机', 'Cash register'], ['push', '推动', 'Push'],
  ['breeze', '微风', 'Breeze'], ['coin', '硬币', 'Coin'], ['burst', '炸弹', 'Burst'], ['camera', '照相机', 'Camera'],
] as const;

// Original mono PCM cues. Audition and the embedded OOXML sound use identical
// samples, without a runtime dependency on installed system sounds.
function makeCue(id: typeof cues[number][0]): Uint8Array<ArrayBuffer> {
  const rate = 22050;
  const count = Math.ceil(rate * (id === 'click' ? .18 : id === 'applause' ? 1.4 : 1.05));
  const bytes = new Uint8Array(44+count*2);
  const view = new DataView(bytes.buffer);
  const tag = (offset:number, value:string) => bytes.set(new TextEncoder().encode(value),offset);
  tag(0,'RIFF'); tag(8,'WAVEfmt '); tag(36,'data');
  for (const [offset,value] of [[4,bytes.length-8],[16,16],[24,rate],[28,rate*2],[40,count*2]] as const)
    view.setUint32(offset,value,true);
  for (const [offset,value] of [[20,1],[22,1],[32,2],[34,16]] as const) view.setUint16(offset,value,true);
  let seed = 47, noise = 0;
  const sin = (cycles:number) => Math.sin(2*Math.PI*cycles);
  for (let i=0;i<count;i++) {
    const t = i/rate;
    seed = (Math.imul(seed,1664525)+1013904223) >>> 0;
    const hiss = seed / 2147483648 - 1;
    noise = noise*.86+hiss*.14;
    const ping = (freq:number, start:number, decay:number) =>
      t<start ? 0 : sin(freq*(t-start))*Math.exp(-decay*(t-start));
    const strike = (start:number, decay:number) => t<start ? 0 : hiss*Math.exp(-decay*(t-start));
    const wave = Math.sin(Math.PI*i/count);
    let value: number;
    switch (id) {
      case 'boom': value = (noise*3+sin(54*t)) * Math.exp(-4*t); break;
      case 'breath': value = (hiss-noise)*t*wave; break;
      case 'hammer': value = strike(.01,32)+ping(462,.01,13)+.45*ping(1270,.01,9); break;
      case 'typewriter': value = (hiss+.4*sin(1150*t))*Math.exp(-55*(t%.147)); break;
      case 'click': value = strike(.004,110)+ping(1700,.004,85); break;
      case 'electric': value = (.6*Math.sign(sin(118*t))+.2*hiss)*wave*Math.abs(sin(6*t)); break;
      case 'chimes': value = ping(988,0,5)+ping(1318,.14,5)+ping(1568,.32,5)+ping(1976,.47,6); break;
      case 'wind': value = (noise*2+.08*sin(230*t+15*t*t))*wave; break;
      case 'drum': value = sin(70*t+3*(1-Math.exp(-36*t)))*Math.exp(-8*t)+strike(0,65); break;
      case 'applause': value = (hiss+noise)*wave*(.3+.7*(Math.abs(sin(t*15)*sin(t*22)))); break;
      case 'laser': value = sin(2150*t-1700*t*t)*Math.exp(-5*t); break;
      case 'drive': value = (noise+sin(270*t-95*t*t)*.4)*wave**3; break;
      case 'arrow': value = .55*sin(1220*t-520*t*t)*wave**8+strike(.64,39); break;
      case 'register': value = strike(.01,17)+ping(1320,.17,5)+ping(1314,.17,7); break;
      case 'push': value = (sin(180*t+220*t*t)*.55+noise)*wave**5; break;
      case 'breeze': value = noise*wave*(.7+.3*sin(2.5*t)); break;
      case 'coin': value = ping(1930,0,9)+ping(2637,.097,10)+ping(2220,.27,7); break;
      case 'burst': value = t<.36 ? .35*sin(1930*t-1510*t*t) : (3*noise+sin(64*t))*Math.exp(-6*(t-.36)); break;
      case 'camera': value = strike(.02,48)+strike(.135,28)+ping(782,.135,65); break;
    }
    const taper = Math.min(1,(count-i)/360);
    view.setInt16(44+i*2,Math.round(13700*taper*Math.tanh(value)),true);
  }
  return bytes;
}

export function openTransitionSounds(tools:OfficeTools<SlideCommand>, anchor:HTMLElement, current:Fields, save:(action: NonNullable<SlideCommand['action']>)=>Promise<void>) {
  const label = (caption:Caption) => tools.label(caption);
  const panel = element('div','menu form-popover office-slide-cues');
  const title = label(['预设声音','Sound presets']);
  panel.setAttribute('aria-label',title);
  const list = element('div','office-slide-cue-list');
  const play = element('audio');
  play.hidden = true;
  const loop = input(label(['循环播放','Loop']), '', 'checkbox');
  loop.checked = current.loop === true;
  const names = cues.map(([,zh,en]) => label([zh,en]));
  let selected = Math.max(0,names.findIndex(name=>name===current.name));
  let url = '';
  const stop = () => {
    play.pause();
    play.removeAttribute('src');
    play.load();
    if (url) URL.revokeObjectURL(url);
    url = '';
  };
  const choices = names.map((name,index) => {
    const item = button(name,()=>{
      stop();
      selected = index;
      update();
    },undefined,'office-slide-cue-choice');
    item.dataset.soundPreset = itemAt(cues, index)[0];
    list.append(item);
    return item;
  });
  function update() {
    choices.forEach((item,index) => item.setAttribute('aria-pressed',String(selected===index)));
  }
  const cancel = button(label(['取消','Cancel']),()=>close());
  const preview = button(label(['试听','Listen']),()=>{
    stop();
    url = URL.createObjectURL(new Blob([makeCue(itemAt(cues, selected)[0])],{type:'audio/wav'}));
    play.src = url;
    play.loop = loop.checked;
    tools.app.act(async()=>{
      try { await play.play() } catch (error) { if (!(error instanceof DOMException && error.name==='AbortError')) throw error }
    });
  });
  const end = button(label(['停止试听','Stop listening']),stop);
  loop.addEventListener('change',()=>{play.loop=loop.checked});
  const apply = button(label(['确定','OK']),()=>{
    const bytes = makeCue(itemAt(cues, selected)[0]);
    const action = { kind:'start', name:itemAt(names, selected), mimeType:'audio/wav', dataBase64:encodeBase64(bytes), loop:loop.checked };
    close();
    tools.app.act(()=>save(action));
  },undefined,'primary-button');
  const repeat = element('label','office-slide-check');
  repeat.append(loop, label(['播放下一段声音前一直循环','Loop until the next sound']));
  const actions = element('footer','form-actions');
  actions.append(preview,end,cancel,apply);
  panel.append(element('h3','',title),list,play,repeat,actions);
  update();
  const close = tools.app.popups.dialog(anchor.getBoundingClientRect(),panel,()=>{
    stop();
    if (anchor.isConnected) anchor.focus({preventScroll:true});
  });
  choices[selected]?.focus();
}
