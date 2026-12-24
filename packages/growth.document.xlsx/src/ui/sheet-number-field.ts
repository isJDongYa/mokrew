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
import { button, element } from '@mokrew/workbench/ui/elements';
import { officeLabel } from '@mokrew/workbench/ui/values';
import type { Caption } from '@mokrew/workbench/ui/values';
import type { OfficeField } from '@mokrew/document/ui/office-ribbon';
import type { Workbench } from '@mokrew/growth.web/ui/web';

type Bounds = { minimum:number; maximum?:number; increment:number; unit?:Caption; integer?:boolean };
let fieldNumber = 0;

export function sheetNumberField(app:Workbench,id:string,label:Caption,value:number,bounds:Bounds) {
  return {id,label,value:String(value),type:'number',decorateInput:control=>numberControl(app,control,bounds)} satisfies OfficeField;
}

function numberControl(app:Workbench,control:HTMLInputElement,bounds:Bounds): HTMLElement {
  const {minimum,maximum,increment,unit,integer} = bounds;
  const local = (value:Caption)=>officeLabel(app,value);
  const layout = element('div','sheet-number-field');
  const line = element('div','sheet-number-entry');
  const actions = element('div','sheet-number-steps');
  const status = element('small','sheet-number-status');
  const name = control.getAttribute('aria-label') ?? '';
  control.min = String(minimum);
  if (maximum!==undefined) control.max = String(maximum);
  control.step = integer ? '1' : 'any';
  control.required = true;
  status.id = 'sheet-number-status-' + ++fieldNumber;
  status.setAttribute('aria-live','polite');
  control.setAttribute('aria-describedby',status.id);
  let timer: number | undefined;
  function stop(): void { window.clearTimeout(timer); timer=undefined }
  function step(direction:number): boolean {
    const value = Number.isFinite(control.valueAsNumber) ? control.valueAsNumber : minimum;
    const stepped = Number((value+direction*increment).toFixed(8));
    const next = Math.max(minimum,Math.min(maximum ?? Infinity,stepped));
    if (next===control.valueAsNumber) return false;
    control.value = String(next);
    control.dispatchEvent(new Event('input',{bubbles:true}));
    return true;
  }
  function stepper(direction:number,caption:Caption,glyph:string): HTMLButtonElement {
    const action = button(local(caption)+' · '+name,event=>{
      if (event.detail===0) step(direction);
    },glyph,'sheet-number-step');
    action.addEventListener('pointerdown',event=>{
      if (event.button!==0) return;
      event.preventDefault();
      stop();
      if (!step(direction)) return;
      action.setPointerCapture(event.pointerId);
      const repeat = () => {
        if (action.isConnected && step(direction)) timer = window.setTimeout(repeat,80);
        else stop();
      };
      timer = window.setTimeout(repeat,400);
    });
    for (const event of ['pointerup','pointercancel','lostpointercapture']) action.addEventListener(event,stop);
    return action;
  }
  const up = stepper(1,['增加','Increase'],'chevron-up');
  const down = stepper(-1,['减少','Decrease'],'chevron-down');
  actions.append(up,down);
  line.append(control);
  if (unit) line.append(element('span','sheet-number-unit',local(unit)));
  line.append(actions);
  layout.append(line,status);
  let validated = false;
  const shown = new Intl.NumberFormat(app.language,{maximumFractionDigits:8});
  function refresh(): void {
    const value = control.valueAsNumber;
    up.disabled = Number.isFinite(value) && maximum!==undefined && value>=maximum;
    down.disabled = Number.isFinite(value) && value<=minimum;
    control.setCustomValidity('');
    if (!validated || control.validity.valid) {
      status.textContent = '';
      control.removeAttribute('aria-invalid');
      return;
    }
    const range = maximum===undefined ? shown.format(minimum)+'+' : shown.format(minimum)+'–'+shown.format(maximum);
    status.textContent = local(integer ? ['请输入范围内的整数','Enter an integer within'] : ['请输入范围内的数值','Enter a value within'])
      +' '+range+(unit ? ' '+local(unit) : '');
    control.setAttribute('aria-invalid','true');
  }
  control.addEventListener('input',refresh);
  for (const event of ['blur','invalid']) control.addEventListener(event,()=>{validated=true; refresh()});
  control.addEventListener('keydown',event=>{
    if (event.isComposing || event.key!=='ArrowUp' && event.key!=='ArrowDown') return;
    event.preventDefault();
    step(event.key==='ArrowUp' ? 1 : -1);
  });
  refresh();
  return layout;
}
