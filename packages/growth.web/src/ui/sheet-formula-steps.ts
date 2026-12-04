import {button,element} from './dom.js';
import type {Workbench} from './web.js';
import type {Fields} from './office-ribbon.js';
import type {SheetSelection} from './office-workbench.js';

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
  const next=button(local('下一步','Next step'),()=>{position=Math.min(steps.length-1,position+1);paint()},undefined,'primary-button');
  const close=button(local('关闭','Close'),()=>app.popups.close(true),undefined,'flat-button');
  actions.append(previous,next,close);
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
      const response=await read({view:'formula-steps',sheet:selection.sheet,cell:selection.cell},controller.signal) as {
        expression:string;steps:typeof steps;limited:boolean;
      };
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
    result.textContent=step.result;
    content.dataset.depth=String(step.depth);
    previous.disabled=position===0;
    next.disabled=position+1>=steps.length;
  }
  void load();
}
