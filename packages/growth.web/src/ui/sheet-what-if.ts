import {button,element,field,input} from './dom.js';
import type {Workbench} from './web.js';
import type {Fields} from './office-ribbon.js';
import type {SheetSelection} from './office-workbench.js';

export type SheetWhatIfTool = 'whatIfScenario' | 'whatIfTable' | 'whatIfSeek';

export function openSheetWhatIf(app:Workbench,anchor:HTMLElement,tool:SheetWhatIfTool,selection:SheetSelection,
  read:(request:Fields,signal:AbortSignal)=>Promise<unknown>,
  apply:(command:Fields)=>Promise<void>):void {
  const local=(zh:string,en:string)=>app.language.startsWith('zh') ? zh : en;
  const label=tool==='whatIfScenario' ? local('方案管理器','Scenario manager')
    : tool==='whatIfTable' ? local('模拟数据表','What-if data table') : local('单变量求解','Goal Seek');
  const panel=element('div','menu form-popover sheet-what-if');
  panel.setAttribute('aria-label',label);
  panel.setAttribute('role','dialog');
  const shell=element('div','sheet-what-if-shell');
  panel.append(shell);
  shell.append(element('strong','',label));
  const form=element('div','sheet-what-if-fields');
  const content=element('div','sheet-what-if-results');
  const message=element('div','muted');
  message.setAttribute('role','status');
  shell.append(form,content,message);
  const controller=new AbortController();
  const raw=async (action:string,fields:Fields={}) => read({view:'what-if',sheetId:selection.sheet,action,...fields},controller.signal);
  const command=(kind:string, fields:Fields={})=>apply({kind,sheetId:selection.sheet,...fields});
  const change=(action:()=>Promise<void>)=>app.act(async()=>{
    if(panel.hasAttribute('aria-busy')) return;
    panel.setAttribute('aria-busy','true');
    message.textContent='';
    try {await action()}
    catch(error) {message.textContent=error instanceof Error ? error.message : String(error)}
    finally {panel.removeAttribute('aria-busy')}
  });
  const createInput=(zh:string,en:string,value='',type='text')=>{
    const name=local(zh,en);
    const control=input(name,value,type);
    if(type==='number')control.step='any';
    form.append(field(name,control));
    return control;
  };
  const actions=element('div','actions');
  const close=button(local('关闭','Close'),()=>app.popups.close(true),undefined,'flat-button');
  actions.append(close);
  shell.append(actions);

  if(tool==='whatIfScenario'){
    const name=createInput('方案名称','Scenario name');
    const comment=createInput('备注','Comment');
    const values=element('textarea');
    const inputs=local('变量（单元格=数值或文本，每行一个）','Variables (cell=value, one per line)');
    values.setAttribute('aria-label',inputs);
    form.append(field(inputs,values));
    const save=button(local('保存方案','Save scenario'),()=>change(async()=>{
      const variables=values.value.split(/\r?\n/u).map(line=>line.trim()).filter(Boolean).map(line=>{
        const separator=line.indexOf('=');
        if(separator<=0) throw new Error(local('每个变量需要单元格和值','Each variable needs a cell and value'));
        return {reference:line.slice(0,separator).trim(),value:line.slice(separator+1)};
      });
      await command('sheet.saveWhatIfScenario',{name:name.value,comment:comment.value,inputs:variables});
      name.value='';
      await refreshScenarios();
    }),undefined,'primary-button');
    actions.prepend(save);
    async function refreshScenarios() {
      const response=await raw('scenarios') as {items:{name:string;comment?:string;hidden?:boolean;
        inputs:{reference:string;value:string;deleted?:boolean;undone?:boolean}[]}[];current?:number};
      if(controller.signal.aborted)return;
      content.replaceChildren(...response.items.flatMap((item,index)=>{
        if(item.hidden) return [];
        const row=element('div','sheet-what-if-scenario');
        row.dataset.scenario=item.name;
        row.toggleAttribute('data-active',response.current===index);
        const title=element('strong','',item.name);
        title.title=item.comment??'';
        const variables=item.inputs.filter(input=>!input.deleted&&!input.undone).map(input=>input.reference+' = '+input.value).join(' · ');
        row.append(title,element('span','',variables),button(local('应用方案','Apply scenario'),()=>change(async()=>{
          await command('sheet.applyWhatIfScenario',{name:item.name});
          await refreshScenarios();
        }),undefined,'flat-button'));
        return [row];
      }));
    }
    change(refreshScenarios);
  } else {
    let last:Fields | undefined;
    const invalidate=()=>{last=undefined;commit.disabled=true;content.replaceChildren()};
    let fields:()=>Fields;
    let action:'table'|'seek';
    if(tool==='whatIfTable') {
      action='table';
      const area=createInput('模拟表区域','Table range',selection.range);
      const mode=element('select');
      mode.setAttribute('aria-label',local('模拟表类型','Table orientation'));
      mode.append(new Option(local('单变量按列','One variable in a column'),'column'),
        new Option(local('单变量按行','One variable in a row'),'row'),new Option(local('双变量','Two variables'),'two'));
      form.append(field(local('模拟表类型','Table orientation'),mode));
      const input1=createInput('第一输入单元格','First input cell');
      const input2=createInput('第二输入单元格','Second input cell');
      const setOrientation=()=>{ input2.disabled=mode.value!=='two'};
      mode.addEventListener('change',setOrientation);
      setOrientation();
      fields=()=>({range:area.value,orientation:mode.value,input1:input1.value,input2:input2.value});
    } else {
      action='seek';
      const target=createInput('结果公式单元格','Result formula cell',selection.cell);
      const input=createInput('可变单元格','Input variable cell');
      const goal=createInput('目标值','Desired result','','number');
      const min=createInput('试算下界','Minimum input','0','number');
      const max=createInput('试算上界','Maximum input','100','number');
      fields=()=>({target:target.value,input:input.value,goal:goal.value,minimum:min.value,maximum:max.value});
    }
    const preview=button(local('预览','Preview'),()=>change(async()=>{
      const parameters=fields();
      invalidate();
      const response=await raw(action,parameters) as {rows?:unknown[][];range?:string;found?:boolean;
        current?:number;baseline?:number;proposed?:number;result?:number};
      if(controller.signal.aborted || JSON.stringify(parameters)!==JSON.stringify(fields())) return;
      if(response.rows) {
        content.append(element('strong','',response.range));
        const table=element('table');
        const body=element('tbody');
        body.append(...response.rows.map(row=>{
          const line=element('tr');
          line.append(...row.map(cell=>element('td','',String(cell))));
          return line;
        }));
        table.append(body);
        content.append(table);
        last=parameters;
      } else {
        const format=(value:number|undefined)=>value===undefined?'':String(Number(value.toPrecision(12)));
        content.append(element('p','',
          local('当前输入 ','Current input ')+format(response.current)+' → '+format(response.baseline)));
        if(response.found) {
          const result=element('p','',local('建议输入 ','Proposed input ')+format(response.proposed)+' → '+format(response.result));
          result.dataset.proposed=String(response.proposed);
          content.append(result);
          last={...parameters,proposed:response.proposed};
        } else content.append(element('p','muted',local('在当前区间未找到目标值。','The target could not be reached in the chosen interval.')));
      }
      commit.disabled=!last;
    }),undefined,'flat-button');
    const commit=button(local('应用结果','Apply result'),()=>change(async()=>{
      if(!last)return;
      await command(action==='table'?'sheet.createWhatIfTable':'sheet.applyGoalSeek',last);
      if(panel.isConnected)app.popups.close(true);
    }),undefined,'primary-button');
    commit.disabled=true;
    form.addEventListener('input',invalidate);
    form.addEventListener('change',invalidate);
    actions.prepend(preview,commit);
  }
  app.popups.open(anchor.getBoundingClientRect(),panel,true,false,'bottom',()=>controller.abort());
  form.querySelector<HTMLElement>('input:not([disabled])')?.focus();
}
