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
import { button, element, input } from '@mokrew/workbench/ui/elements';
import { officeLabel } from '@mokrew/workbench/ui/values';
import type { Workbench } from '@mokrew/growth.web/ui/web';

export function pdfNumberProperty(app:Workbench,label:string,initial:string,write:(value:number)=>Promise<void>,
  min?:number,max?:number) {
  const local=(zh:string,en:string)=>officeLabel(app,[zh,en]);
  const control=input(label,initial,'number');
  control.step='any';
  if (min!==undefined) control.min=String(min);
  if (max!==undefined) control.max=String(max);
  const row=element('div','pdf-number-editor');
  const buttons=element('div','pdf-number-steppers');
  const feedback=element('div','pdf-number-feedback');
  feedback.setAttribute('role','status');
  const view=element('div','field');
  const caption=element('label','',label);
  control.id='pdf-number-'+crypto.randomUUID();
  caption.htmlFor=control.id;
  feedback.id=control.id+'-feedback';
  control.setAttribute('aria-describedby',feedback.id);
  const increment=max===100 && min===0 ? 1 : .1;
  let accepted=initial;
  let pressed:{pointer:number;button:HTMLButtonElement;original:string;timer?:number;interval?:number}|undefined;
  let pending=false;

  function resetError():void {
    control.removeAttribute('aria-invalid');
    feedback.textContent='';
  }
  function invalid(message:string):void {
    control.setAttribute('aria-invalid','true');
    feedback.textContent=message;
  }
  async function commit():Promise<void> {
    if (pending || pressed) return;
    const amount=control.valueAsNumber;
    if (!Number.isFinite(amount) || !control.validity.valid) {
      invalid(control.validationMessage || local('请输入允许的数值。','Enter a number in the allowed range.'));
      return;
    }
    resetError();
    if (amount===Number(accepted) && accepted!=='') return;
    pending=true;
    try {
      await write(amount);
      accepted=String(amount);
    } catch (error) {
      invalid(error instanceof Error ? error.message : String(error));
    } finally { pending=false }
  }
  function step(direction:number):void {
    const amount=Number.isFinite(control.valueAsNumber) ? control.valueAsNumber : Number(accepted) || 0;
    const next=Math.min(max ?? Infinity,Math.max(min ?? -Infinity,Math.round((amount+increment*direction)*100)/100));
    control.value=String(next);
    resetError();
  }
  function stop(restore:boolean):void {
    const grip=pressed;
    pressed=undefined;
    if (!grip) return;
    window.clearTimeout(grip.timer);
    window.clearInterval(grip.interval);
    document.removeEventListener('keydown',stopOnEscape,true);
    if (grip.button.hasPointerCapture(grip.pointer)) grip.button.releasePointerCapture(grip.pointer);
    if (restore) { control.value=grip.original;resetError() }
  }
  function stopOnEscape(event:KeyboardEvent):void {
    if (event.key!=='Escape' || event.isComposing) return;
    event.preventDefault();
    event.stopPropagation();
    stop(true);
  }
  for (const [direction,zh,en,glyph] of [[1,'增加','Increase','chevron-up'],[-1,'减少','Decrease','chevron-down']] as const) {
    const grip=button(label+' · '+local(zh,en),event=>{
      if (event.detail===0 && !pending) { step(direction);app.act(commit) }
    },glyph);
    grip.addEventListener('pointerdown',event=>{
      if (event.button!==0 || pending || pressed) return;
      event.preventDefault();
      const hold={pointer:event.pointerId,button:grip,original:control.value,timer:0,interval:0};
      pressed=hold;
      grip.setPointerCapture(event.pointerId);
      step(direction);
      const repeat=()=>{if(!grip.isConnected)stop(true);else step(direction)};
      hold.timer=window.setTimeout(()=>{repeat();if(pressed===hold)hold.interval=window.setInterval(repeat,65)},330);
      document.addEventListener('keydown',stopOnEscape,true);
    });
    grip.addEventListener('pointerup',event=>{
      if (pressed?.pointer!==event.pointerId) return;
      stop(false);
      app.act(commit);
    });
    for (const name of ['pointercancel','lostpointercapture']) grip.addEventListener(name,()=>stop(true));
    buttons.append(grip);
  }
  control.addEventListener('input',resetError);
  control.addEventListener('change',()=>app.act(commit));
  control.addEventListener('blur',()=>{if(control.value!==accepted)app.act(commit)});
  control.addEventListener('keydown',event=>{
    if (event.isComposing || pending) return;
    if (event.key==='ArrowUp' || event.key==='ArrowDown') {
      event.preventDefault();
      step(event.key==='ArrowUp'?1:-1);
    } else if (event.key==='Escape') {
      event.preventDefault();
      event.stopPropagation();
      control.value=accepted;
      resetError();
    } else if (event.key==='Enter') {
      event.preventDefault();
      app.act(commit);
    }
  });
  row.append(control,buttons);
  view.append(caption,row,feedback);
  return view;
}
