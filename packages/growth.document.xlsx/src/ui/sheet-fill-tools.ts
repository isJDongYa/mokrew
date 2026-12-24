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
import { readFillEdits } from './sheet-planned-edits.js';
import type { SingleEdit, SheetTools, SheetSelection } from './sheet-workbench.js';
import { button, element, field, input, type MenuAction } from '@mokrew/workbench/ui/elements';
import { type Fields } from '@mokrew/contracts/field-values';

type Operation = 'add' | 'subtract' | 'multiply' | 'divide';
type Direction = 'above' | 'below' | 'left' | 'right' | 'text';
type Apply = (options:Fields)=>Promise<void>;

export function sheetFillTools(tools:SheetTools, active:()=>SheetSelection, read:(request:Fields)=>Promise<Fields>,
    batch:(commands:SingleEdit[])=>Promise<void>): MenuAction[] {
  const label=(zh:string,en:string)=>tools.label([zh,en]);
  const selection=()=>{
    const current=active();
    if (current.writable===false) throw new Error(label('选区不可编辑','This selection cannot be edited.'));
    if ((current.ranges?.length??1)>1 && !current.visibleRange)
      throw new Error(label('请选择连续区域','Select a continuous range.'));
    return {sheet:current.sheet,range:current.visibleRange??current.range,cell:current.cell,visibleOnly:!!current.visibleRange};
  };
  const prepare=():Apply=>{
    const target=selection();
    const verify=()=>{
      const current=selection();
      if (current.sheet!==target.sheet || current.range!==target.range || current.cell!==target.cell ||
          current.visibleOnly!==target.visibleOnly) throw new Error(label('选区已更改，请重新选择。','The selection has changed.'));
    };
    return async options=>{
      verify();
      const plan=await read({view:'selection-fill',...target,...options});
      verify();
      const commands=readFillEdits(plan.commands ?? []);
      if (commands.length) await batch(commands);
    };
  };
  const ordinal=(title:string,series:string):MenuAction=>({
    label:title,run:()=>tools.app.act(()=>prepare()({mode:'ordinal',series})),
  });
  const blanks=label('填充空白单元格','Fill blank cells');
  const calculate=(title:string,operation:Operation,verb:string):MenuAction=>({
    label:title,run:()=>tools.app.act(()=>openFillDialog(tools,prepare(),label('统一计算','Calculate range'),operation,verb)),
  });
  return [
    ordinal(label('录入 123 序列','Enter 123 series'),'numeric'),
    ordinal(label('录入 ABC 序列','Enter ABC series'),'alphabetic'),
    ordinal(label('录入罗马数字序列','Enter Roman numerals'),'roman'),
    {label:blanks,run:()=>tools.app.act(()=>openFillDialog(tools,prepare(),blanks))},
    calculate(label('加上常数','Add a constant'),'add',label('加上','Add')),
    calculate(label('减去常数','Subtract a constant'),'subtract',label('减去','Subtract')),
    calculate(label('乘以常数','Multiply by a constant'),'multiply',label('乘以','Multiply by')),
    calculate(label('除以常数','Divide by a constant'),'divide',label('除以','Divide by')),
  ];
}

function openFillDialog(tools:SheetTools,apply:Apply,title:string,operation?:Operation,verb?:string) {
  const label=(zh:string,en:string)=>tools.label([zh,en]);
  const dialog=element('dialog','sheet-settings sheet-fill-dialog');
  dialog.setAttribute('aria-label',title);
  const form=element('form');
  const status=element('div','sheet-setup-error');
  status.setAttribute('role','alert');
  const cancel=button(label('取消','Cancel'),()=>dialog.close());
  const ok=button(label('确定','OK'),()=>{},undefined,'primary-button');
  ok.type='submit';
  const actions=element('div','sheet-settings-actions');
  actions.append(cancel,ok);
  const entry=input(verb??label('指定字符','Custom text'));
  let direction:Direction='above';
  if (operation) {
    entry.inputMode='decimal';
    form.append(field(verb??'',entry));
  } else {
    dialog.classList.add('sheet-fill-blanks');
    const controls=element('fieldset');
    controls.append(element('legend','',label('填充值','Fill with')));
    const preview=element('div','sheet-fill-preview');
    preview.setAttribute('aria-hidden','true');
    function showPreview(){
      preview.replaceChildren();
      const horizontal=direction==='left'||direction==='right';
      for (const after of [false,true]) {
        if (after) preview.append(element('span','','→'));
        const group=element('div',horizontal?'horizontal':'');
        const value=direction==='text'?entry.value:direction==='below'||direction==='right'?'B':'A';
        for (const v of ['A',after?value:'','B']) group.append(element('span','',v));
        preview.append(group);
      }
    }
    for (const [id,zh,en] of [
      ['above','与上方的值一样','Value above'],['below','与下方的值一样','Value below'],
      ['left','与左侧的值一样','Value on the left'],['right','与右侧的值一样','Value on the right'],
      ['text','指定字符','Custom text'],
    ] as const) {
      const option=input(label(zh,en),id,'radio');
      option.name='direction';
      option.checked=id===direction;
      option.onchange=()=>{
        if (!option.checked) return;
        direction=id;
        entry.disabled=id!=='text';
        if (!entry.disabled) entry.focus();
        showPreview();
      };
      const row=element('div','sheet-fill-option');
      const name=element('label');
      name.append(option,document.createTextNode(label(zh,en)));
      row.append(name);
      if (id==='text') row.append(entry);
      controls.append(row);
    }
    entry.disabled=true;
    entry.maxLength=32767;
    entry.oninput=showPreview;
    showPreview();
    const body=element('div','sheet-fill-body');
    body.append(controls,preview);
    form.append(body);
  }
  form.append(status,actions);
  dialog.append(element('strong','',title),form);
  dialog.onclose=()=>dialog.remove();
  dialog.oncancel=event=>{if (ok.disabled) event.preventDefault()};
  form.onsubmit=event=>{
    event.preventDefault();
    if (ok.disabled) return;
    const number=Number(entry.value);
    status.textContent='';
    if (operation && (!entry.value.trim() || !Number.isFinite(number))) status.textContent=label('请输入有效数字','Enter a valid number.');
    else if (operation==='divide' && number===0) status.textContent=label('除数不能为零','The divisor cannot be zero.');
    else if (!operation && direction==='text' && !entry.value) status.textContent=label('请输入指定字符','Enter the replacement text.');
    if (status.textContent) {entry.focus();return}
    cancel.disabled=ok.disabled=true;
    const options=operation?{mode:'constant',operation,constant:number}:{mode:'blanks',direction,text:entry.value};
    void apply(options).then(()=>dialog.close()).catch((error: unknown)=>{
      cancel.disabled=ok.disabled=false;
      status.textContent=error instanceof Error?error.message:String(error);
    });
  };
  document.body.append(dialog);
  dialog.showModal();
  if (operation) entry.focus();
}
