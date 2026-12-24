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
import { finite, flag, list, reader, shape, text } from '@mokrew/contracts/response-checks';
import { itemAt } from '@mokrew/contracts/field-values';
import type { SheetSelection } from './sheet-workbench.js';
import { button, element } from '@mokrew/workbench/ui/elements';
import type { Workbench } from '@mokrew/growth.web/ui/web';
import type { Fields } from '@mokrew/contracts/field-values';

const readEvaluation=reader(shape({
  expression:text,limited:flag,
  steps:list(shape({depth:finite,expression:text,result:text,kind:text})),
}), 'formula evaluation');

export function openSheetFormulaSteps(app:Workbench,anchor:HTMLElement,selection:SheetSelection,
  read:(request:Fields,signal:AbortSignal)=>Promise<unknown>):void {
  const local=(zh:string,en:string)=>app.language.startsWith('zh')?zh:en;
  const label=local('公式求值','Evaluate formula');
  const panel=element('div','menu form-popover sheet-formula-steps');
  panel.setAttribute('role','dialog');
  panel.setAttribute('aria-label',label);
  const heading=element('strong','',label+' · '+selection.cell);
  const original=element('code','sheet-formula-original');
  const content=element('div','sheet-formula-step-output');
  content.setAttribute('role','status');
  const progress=element('span','muted');
  const operand=element('code','sheet-formula-step-expression');
  const result=element('strong','sheet-formula-step-result');
  content.append(progress,operand,result);
  const actions=element('div','actions');
  const steps:{ depth:number;expression:string;result:string;kind:string }[]=[];
  let position=0,limited=false;
  const previous=button(local('上一步','Previous step'),()=>{position=Math.max(0,position-1);paint()},undefined,'flat-button');
  const next=button(local('求值','Evaluate'),()=>{position=Math.min(steps.length-1,position+1);paint()},undefined,'primary-button');
  const close=button(local('关闭','Close'),()=>app.popups.close(true),undefined,'flat-button');
  const stack:number[]=[];
  const enter=button(local('步入','Step in'),()=>{
    const step=steps[position];
    if (!step) return;
    // The evaluator records the actual branch in postorder. Its subtree ends immediately before the parent.
    let first=position;
    while (first>0 && itemAt(steps, first-1).depth>step.depth) first--;
    if (first===position) return;
    stack.push(position);
    position=first;
    paint();
  },'corner-down-right','flat-button');
  const leave=button(local('步出','Step out'),()=>{
    const depth=steps[position]?.depth??0;
    const target=stack.pop() ?? steps.findIndex((step,i)=>i>position && step.depth<depth);
    if (target>=0) position=target;
    paint();
  },'corner-up-left','flat-button');
  enter.disabled=leave.disabled=true;
  actions.append(previous,next,enter,leave,close);
  const inner=element('div','sheet-formula-step-content');
  inner.append(heading,original,content,actions);
  panel.append(inner);
  const controller=new AbortController();
  previous.disabled=true;
  next.disabled=true;
  app.popups.open(anchor.getBoundingClientRect(),panel,true,false,'bottom',()=>controller.abort());
  async function load(){
    progress.textContent=local('正在求值','Evaluating');
    try {
      const response=readEvaluation(await read({view:'formula-steps',sheet:selection.sheet,cell:selection.cell},controller.signal));


      if (controller.signal.aborted) return;
      steps.push(...response.steps);
      limited=response.limited;
      original.textContent='='+response.expression;
      paint();
    } catch(error) {
      if (!controller.signal.aborted) progress.textContent=error instanceof Error ? error.message : String(error);
    }
  }
  function paint(){
    const step=steps[position];
    if(!step){progress.textContent=local('暂无可显示的求值步骤','No evaluation steps are available');return}
    progress.textContent=(position+1)+' / '+steps.length+(limited?'+':'');
    operand.textContent=step.expression;
    const source=original.textContent??'';
    let cursor=0;
    for(let i=0;i<position;i++){
      const prior=itemAt(steps, i);
      if(prior.expression!==step.expression)continue;
      const seen=source.indexOf(step.expression,cursor);
      if(seen>=0)cursor=seen+step.expression.length;
    }
    const offset=source.indexOf(step.expression,cursor);
    if(offset>=0)original.replaceChildren(source.slice(0,offset),element('u','',step.expression),source.slice(offset+step.expression.length));
    else original.textContent=source;
    result.textContent=step.result;
    content.dataset.depth=String(step.depth);
    while (stack.length && itemAt(stack,stack.length-1)<=position) stack.pop();
    enter.disabled=!position || itemAt(steps, position-1).depth<=step.depth;
    leave.disabled=!stack.length && !steps.some((item,index)=>index>position && item.depth<step.depth);
    previous.disabled=position===0;
    next.disabled=position+1>=steps.length;
  }
  void load();
}
