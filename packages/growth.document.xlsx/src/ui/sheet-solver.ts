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
import type { SingleEdit, SheetSelection } from './sheet-workbench.js';
import { button, element, field, input } from '@mokrew/workbench/ui/elements';
import { officeLabel, type Caption } from '@mokrew/workbench/ui/values';
import { type Fields } from '@mokrew/contracts/field-values';
import type { Workbench } from '@mokrew/growth.web/ui/web';

type Result = { status: string; objective?: string; optimum?: number; original?: number|null;
  values?: { cell:string; before:number|null; after:number }[];
  constraints?: { cell:string; op:string; value:number; right?:number }[][]; commands?: SingleEdit[] };
export type SheetSolverPlan = Result & { id:string; revision:number };

const relations: [string, Caption][] = [
  ['le',['≤','≤']], ['eq',['=','=']], ['ge',['≥','≥']], ['integer',['整数','Integer']],
  ['binary',['二进制','Binary']], ['different',['互不相同','All different']],
];
const statuses: Record<string,Caption> = {
  infeasible:['当前约束下没有可行解。','There is no feasible solution under these constraints.'],
  unbounded:['目标无界。请补充限制变量取值的约束。','The objective is unbounded. Add constraints to bound the changing cells.'],
  limit:['本次计算未能在求解上限内证明最优。','The solver reached its calculation limit before proving an optimum.'],
  unverified:['工作簿重算未能验证此结果。','Workbook recalculation could not verify this result.'],
};

export function openSheetSolver(app:Workbench,anchor:HTMLElement,selection:SheetSelection,
  read:(fields:Fields,signal:AbortSignal)=>Promise<SheetSolverPlan>,write:(plan:SheetSolverPlan)=>Promise<boolean>):void {
  const label=(caption:Caption)=>officeLabel(app,caption);
  const title=label(['规划求解','Solver']);
  const panel=element('div','menu form-popover sheet-solver');
  panel.setAttribute('role','dialog');
  panel.setAttribute('aria-label',title);
  const header=element('header','sheet-find-title',label(['规划求解参数','Solver parameters']));
  header.append(element('small','muted',label(['线性规划','Linear programming'])));
  const form=element('form','sheet-solver-form');
  const definition=element('div','sheet-solver-fields');
  const objectiveLabel=label(['目标公式单元格','Objective formula cell']);
  const objective=input(objectiveLabel,selection.cell.replace(/^([A-Z]+)(\d+)$/u,'$$$1$$$2'));
  const modeLabel=label(['目标','Goal']);
  const mode=select(modeLabel,[['max',['最大值','Maximize']],['min',['最小值','Minimize']],['value',['指定值','Value of']]]);
  const valueLabel=label(['目标数值','Target value']);
  const target=input(valueLabel,'','number');
  target.step='any';
  const targetField=field(valueLabel,target);
  targetField.hidden=true;
  const variableLabel=label(['可变单元格','Changing cells']);
  const variables=input(variableLabel,selection.range!==selection.cell ? (selection.ranges ?? [selection.range]).join(',') : '');
  variables.placeholder='B4:C4, B7';
  const nonnegativeLabel=label(['未设下限时限制为非负值','Make unconstrained variables nonnegative']);
  const nonnegative=input(nonnegativeLabel,'','checkbox');
  nonnegative.checked=true;
  const nonnegativeField=field(nonnegativeLabel,nonnegative);
  nonnegativeField.classList.add('sheet-solver-nonnegative');
  definition.append(field(objectiveLabel,objective),field(modeLabel,mode),targetField,field(variableLabel,variables),nonnegativeField);
  const constraintHeader=element('div','sheet-solver-constraint-title');
  const constraintTitle=element('strong','',label(['约束','Constraints']));
  const constraintList=element('div','sheet-solver-constraints');
  const rows=new Map<HTMLElement,{left:HTMLInputElement;op:HTMLSelectElement;right:HTMLInputElement}>();
  const add=button(label(['添加约束','Add constraint']),()=>addConstraint(true),undefined,'flat-button');
  constraintHeader.append(constraintTitle,add);
  const message=element('output','sheet-solver-message');
  message.setAttribute('aria-live','polite');
  const result=element('div','sheet-solver-result');
  const actions=element('footer','sheet-data-actions');
  const cancel=button(label(['关闭','Close']),()=>app.popups.close(true),undefined,'flat-button');
  const solve=button(label(['求解并预览','Solve and preview']),()=>app.act(preview),undefined,'primary-button');
  const apply=button(label(['应用所选解','Apply selected solution']),()=>app.act(commit),undefined,'primary-button');
  actions.append(cancel,solve,apply);
  form.append(definition,constraintHeader,constraintList,message,result,actions);
  panel.append(header,form);
  let plan:SheetSolverPlan|undefined;
  let pending:AbortController|undefined;
  let applying=false;
  addConstraint(false);
  apply.disabled=true;
  form.addEventListener('submit',event=>{event.preventDefault();app.act(preview)});
  form.addEventListener('input',event=>{
    if (!(event.target instanceof HTMLElement) || !result.contains(event.target)) clear();
  });
  mode.addEventListener('change',()=>{targetField.hidden=mode.value!=='value';clear()});
  const rect=anchor.getBoundingClientRect();
  app.popups.open(new DOMRect(Math.max(8,Math.min(rect.left,innerWidth-590)),rect.bottom,0,0),panel,true,false,'bottom',()=>pending?.abort());
  objective.focus({preventScroll:true});

  function select(name:string,options:[string,Caption][]):HTMLSelectElement {
    const control=element('select');
    control.setAttribute('aria-label',name);
    for (const [value,caption] of options) {
      const option=element('option','',label(caption));
      option.value=value;
      control.append(option);
    }
    return control;
  }
  function addConstraint(focus:boolean):void {
    if (rows.size>=120) return;
    const row=element('div','sheet-solver-constraint');
    const left=input(label(['约束单元格或区域','Constraint cell or range']));
    const op=select(label(['约束关系','Constraint relation']),relations);
    const right=input(label(['约束上限、下限或区域','Constraint limit or range']));
    const remove=button(label(['删除约束','Remove constraint']),()=>{
      rows.delete(row);
      row.remove();
      clear();
      add.disabled=rows.size>=120;
      add.focus({preventScroll:true});
    },'x','flat-button');
    op.addEventListener('change',()=>{
      right.disabled=!['le','eq','ge'].includes(op.value);
      clear();
    });
    row.append(left,op,right,remove);
    constraintList.append(row);
    rows.set(row,{left,op,right});
    add.disabled=rows.size>=120;
    if (focus) { clear(); left.focus() }
  }
  function clear():void {
    if (applying) return;
    pending?.abort();
    pending=undefined;
    plan=undefined;
    result.replaceChildren();
    message.textContent='';
    delete message.dataset.solverStatus;
    apply.disabled=true;
    solve.disabled=false;
    panel.removeAttribute('aria-busy');
  }
  async function preview():Promise<void> {
    if (applying) return;
    clear();
    const request=new AbortController();
    pending=request;
    solve.disabled=true;
    panel.setAttribute('aria-busy','true');
    try {
      const next=await read({objective:objective.value.replaceAll('$',''),mode:mode.value,value:target.value,variables:variables.value,
        nonnegative:nonnegative.checked,constraints:[...rows.values()].filter(({left,right})=>left.value.trim()||right.value.trim())
          .map(({left,op,right})=>({left:left.value,op:op.value,right:right.disabled?'':right.value}))},request.signal);
      if (request.signal.aborted || !panel.isConnected) return;
      message.dataset.solverStatus=next.status;
      if (next.status!=='optimal') {
        message.textContent=label(statuses[next.status] ?? statuses.unverified??['未验证','Unverified']);
        return;
      }
      plan=next;
      message.textContent=label(['已验证可行最优解。','Verified feasible optimum.']);
      showResult(next);
    } catch (error) {
      if (!request.signal.aborted) message.textContent=error instanceof Error ? error.message : String(error);
    } finally {
      if (!request.signal.aborted) {
        pending=undefined;
        solve.disabled=false;
        panel.removeAttribute('aria-busy');
      }
    }
  }
  function showResult(candidate:SheetSolverPlan):void {
    const show=(value:number|null|undefined)=>value==null ? '—' : Intl.NumberFormat(app.language,{maximumSignificantDigits:13}).format(value);
    const selected=input(label(['选择此解','Select this solution']),'','radio');
    selected.name='solver-solution';
    selected.disabled=!candidate.commands?.length;
    selected.addEventListener('change',()=>{apply.disabled=!selected.checked || !plan?.commands?.length});
    const choice=element('label','sheet-solver-choice');
    choice.append(selected,element('strong','',label(['目标','Objective'])+' '+candidate.objective+' · '+show(candidate.original)+' → '+show(candidate.optimum)));
    result.append(choice);
    const table=element('table','sheet-solver-values');
    const head=element('thead');
    const row=element('tr');
    for (const caption of [['单元格','Cell'],['当前值','Current'],['建议值','Proposed']] as const) row.append(element('th','',label(caption)));
    head.append(row);
    const body=element('tbody');
    for (const value of candidate.values??[]) {
      const line=element('tr');
      line.dataset.solverCell=value.cell;
      line.append(element('th','',value.cell),element('td','',show(value.before)),element('td','',show(value.after)));
      body.append(line);
    }
    table.append(head,body);
    result.append(table);
    if (candidate.constraints?.length) {
      const checks=element('details','sheet-solver-checks');
      checks.append(element('summary','',label(['查看验证的约束','View verified constraints'])));
      for (const [index,group] of candidate.constraints.entries()) {
        const facts=group.map(row=>{
          const relation=relations.find(([key])=>key===row.op)?.[1];
          const symbol=relation ? label(relation) : '';
          return `${row.cell}: ${show(row.value)} ${symbol}`+(row.right===undefined?'':` ${show(row.right)}`);
        });
        const check=element('p','',`${index+1}. `+facts.join(' · '));
        checks.append(check);
      }
      result.append(checks);
    }
    if (!candidate.commands?.length) message.textContent=label(['工作簿已处于这个最优解。','The workbook already holds this optimum.']);
  }
  async function commit():Promise<void> {
    if (!plan?.commands?.length || applying || !result.querySelector<HTMLInputElement>('input:checked')) return;
    applying=true;
    const controls=[...form.querySelectorAll<HTMLInputElement|HTMLSelectElement|HTMLButtonElement>('input,select,button')];
    const enabled=controls.filter(control=>!control.disabled);
    for (const control of enabled) control.disabled=true;
    try {
      if (await write(plan)) app.popups.close(true);
      else message.textContent=label(['未写入任何单元格。','No cells were written.']);
    } catch(error) {
      plan=undefined;
      result.replaceChildren();
      message.textContent=error instanceof Error?error.message:String(error);
    } finally {
      applying=false;
      for (const control of enabled) control.disabled=false;
      apply.disabled=!plan?.commands?.length;
    }
  }
}
