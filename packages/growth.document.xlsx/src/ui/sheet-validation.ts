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
import { readValidation, readValidationAnchor, validationCategory, validationOperator, validationImeMode, validationErrorStyle } from './sheet-planned-edits.js';
import type { SourceCommand, SingleEdit, SpreadsheetEdit } from './sheet-workbench.js';
import { optionalField, itemAt, records as list, stringValue as text, type Fields } from '@mokrew/contracts/field-values';
import { formatXlsxQuotedItems, xlsxQuotedItems } from '@mokrew/xlsx-shared/validation-list';
import { parseSheetDateEntry } from './sheet-date-entry.js';
import type { RangePicker } from './sheet-page-setup.js';
import { gridPickButton } from './sheet-tool-controls.js';
import { button, element, field, icon, input } from '@mokrew/workbench/ui/elements';
import { officeLabel } from '@mokrew/workbench/ui/values';
import type { Workbench } from '@mokrew/growth.web/ui/web';

export type SheetValidationRule = {
  id: string; source: 'base' | 'x14'; ranges: string[]; type: string; errorStyle: string; operator: string;
  allowBlank: boolean; showDropDown: boolean; showInputMessage: boolean; showErrorMessage: boolean;
  promptTitle?: string; prompt?: string; errorTitle?: string; error?: string;
  formula1?: string; formula2?: string; listText?: string; imeMode?: string; referenceState?: Record<string, boolean>;
};
type PromptSettings = { disablePrompts?: boolean; xWindow?: number; yWindow?: number };
export type SheetValidationCollection = Partial<Record<SheetValidationRule['source'], PromptSettings>>;

// OOXML stores worksheet-wide coordinates in application-window pixels.
// At the default (0, 0) keep the prompt next to the current selection.
export function positionValidationPrompt(prompt: HTMLElement, grid: HTMLElement, settings: PromptSettings | undefined,
  cell: { left:number; top:number; bottom:number }) {
  const {xWindow=0,yWindow=0}=settings??{};
  const viewport=grid.getBoundingClientRect();
  const scale=viewport.width/grid.offsetWidth || 1;
  const x=xWindow || yWindow ? (xWindow-viewport.left)/scale : cell.left;
  const y=xWindow || yWindow ? (yWindow-viewport.top)/scale
    : cell.bottom+2+prompt.offsetHeight<=grid.clientHeight ? cell.bottom+2 : cell.top-prompt.offsetHeight-2;
  prompt.style.left=Math.max(0,Math.min(x,grid.clientWidth-prompt.offsetWidth))+'px';
  prompt.style.top=Math.max(0,Math.min(y,grid.clientHeight-prompt.offsetHeight))+'px';
}

type ValidationIssue = { cell?: string; anchor?: HTMLElement | null; title?: string; message?: string; severity?: string; related?: string[] };

export function requiresDataValidation(command: Fields, sheets: readonly Fields[]): boolean {
  if (command.kind === 'document.batch') return list(command.commands).some(item => requiresDataValidation(item, sheets));
  const kind = text(command.kind);
  const transfer = ['sheet.copyCell','sheet.copyRange','sheet.moveCell','sheet.moveRange'].includes(kind);
  if (transfer ? ['formats','validation'].includes(text(command.paste))
    : !['sheet.setCell','sheet.setRange','sheet.setTypedCell','sheet.autoSumSelection','sheet.appendRecord',
      'sheet.categorizedSubtotal','sheet.consolidateRanges','sheet.createPivotTable'].includes(kind)) return false;
  const id = transfer ? command.destinationSheetId : command.sheet ?? command.sheetId;
  return list(sheets.find(sheet => sheet.id === id)?.dataValidations).some(rule => rule.showErrorMessage === true);
}

function label(app: Workbench, zh: string, en: string) { return officeLabel(app, [zh, en]) }

function options(values: [string, string][], current: string, name: string) {
  const node = element('select');
  node.setAttribute('aria-label', name);
  for (const [value, caption] of values) {
    const option = element('option', '', caption);
    option.value = value;
    node.append(option);
  }
  node.value = current;
  return node;
}

type Localize=(zh:string,en:string)=>string;

// Keep one editable row. Moving rows never parses an item's text as an address.
function quickItems(t:Localize, initial:string[]){
  const panel=element('div','sheet-quick-options');
  const toolbar=element('div','sheet-quick-toolbar');
  const list=element('div','sheet-quick-rows');
  list.setAttribute('role','listbox');
  list.setAttribute('aria-label',t('下拉选项','Choices'));
  const choices=initial.slice();
  let selected=0;
  let active:HTMLInputElement|undefined;
  function finish(cancel=false){
    if(!active)return;
    const text=active.value.trim();
    active=undefined;
    if(!cancel&&text)choices[selected]=text;
    if(!choices[selected]){choices.splice(selected,1);selected=Math.max(0,selected-1)}
    paint();
  }
  function edit(){
    finish();
    const row=list.children[selected];
    if(!row)return;
    const entry=active=input(t('编辑选项','Edit item'),choices[selected]);
    entry.onblur=()=>{if(active===entry)finish()};
    entry.onkeydown=event=>{
      if(event.key!=='Enter'&&event.key!=='Escape')return;
      event.stopPropagation();event.preventDefault();
      finish(event.key==='Escape');
      list.focus();
    };
    row.replaceChildren(entry);
    entry.focus();entry.select();
  }
  function move(direction:number){
    finish();
    const to=selected+direction;
    if(to<0||to>=choices.length)return;
    choices.splice(to,0,itemAt(choices.splice(selected,1), 0));
    selected=to;paint();
  }
  const add=button(t('添加候选项','Add option'),()=>{
    finish();selected=choices.length;choices.push('');paint();edit();
  },'circle-plus');
  const remove=button(t('删除选项','Delete option'),()=>{
    finish();choices.splice(selected,1);selected=Math.max(0,Math.min(selected,choices.length-1));paint();
  },'trash-2');
  const down=button(t('下移','Move down'),()=>move(1),'chevron-down');
  const up=button(t('上移','Move up'),()=>move(-1),'chevron-up');
  const pencil=button(t('编辑选项','Edit option'),edit,'pencil');
  toolbar.append(add,remove,down,up,pencil);
  panel.append(toolbar,list);
  function highlight(){
    Array.from(list.children).forEach((row,i)=>row.setAttribute('aria-selected',String(selected===i)));
    list.children[selected]?.scrollIntoView({block:'nearest'});
    up.disabled=selected===0||!choices.length;
    down.disabled=selected>=choices.length-1;
    remove.disabled=pencil.disabled=!choices.length;
  }
  function paint(){
    list.replaceChildren(...choices.map((text,i)=>{
      const row=element('div','sheet-quick-option',text);
      row.setAttribute('role','option');
      row.onclick=()=>{selected=i;highlight()};
      row.ondblclick=()=>{selected=i;edit()};
      return row;
    }));
    highlight();
  }
  list.tabIndex=0;
  list.onkeydown=event=>{
    if(active)return;
    if(event.key==='ArrowDown' ||event.key==='ArrowUp'){
      selected=Math.max(0,Math.min(choices.length-1,selected+(event.key==='ArrowDown'?1:-1)));
      highlight();
    }else if(event.key==='Enter'||event.key==='F2')edit();
    else if(event.key==='Delete'||event.key==='Backspace')remove.click();
    else return;
    event.preventDefault();
  };
  paint();
  return {panel,toolbar,list,clear:()=>{active=undefined;choices.length=0;selected=0;paint()},values:()=>{finish();return choices.slice()}};
}

export function openSheetDataValidation(app: Workbench, anchor: HTMLElement, sheetId: string, range: string,
  rule: SheetValidationRule | undefined, apply: (command: SpreadsheetEdit) => Promise<void>,
  pick:RangePicker, quick=false, rules:SheetValidationRule[]=[], cell=range,
  inspect?:(fields:Fields)=>Promise<Fields>, dateSystem:'1900'|'1904'='1900'): void {
  const t:Localize=(zh,en)=>label(app,zh,en);
  const panel=element('div','menu form-popover sheet-validation-dialog');
  const title=quick?t('插入下拉列表','Insert drop-down list'):t('数据有效性','Data validation');
  panel.setAttribute('role','dialog');
  panel.setAttribute('aria-label',title);
  panel.dataset.quick=String(quick);
  const tabs=element('div','sheet-validation-tabs');
  tabs.setAttribute('role','tablist');
  const form=element('form');
  function textField(caption:string, value:string, max?:number, multiline=false) {
    const node=multiline?element('textarea'):input('','');
    node.setAttribute('aria-label',caption);
    node.value=value;
    if(max)node.maxLength=max;
    return {node,field:field(caption,node)};
  }
  function check(caption:string, value:boolean, radio=false) {
    const node=element('input');
    node.type=radio?'radio':'checkbox';
    if(radio)node.name='sourceType';
    node.checked=value;
    node.setAttribute('aria-label',caption);
    const box=element('label','sheet-validation-checkbox');
    box.append(node,element('span','',caption));
    return {node,field:box};
  }
  const status=element('div','sheet-validation-status');
  status.setAttribute('role','alert');
  const settings=element('div','sheet-validation-tab');
  const messages=element('div','sheet-validation-tab');
  const warnings=element('div','sheet-validation-tab');
  const conditions=element('div','sheet-valid-conditions');
  const type=options([
    ['none',t('任何值','Any value')],['whole',t('整数','Whole number')],['decimal',t('小数','Decimal')],
    ['list',t('序列','List')],['date',t('日期','Date')],['time',t('时间','Time')],
    ['textLength',t('文本长度','Text length')],['custom',t('自定义','Custom')],
  ],quick?'list':rule?.type??'none',t('允许','Allow'));
  const operator=options([
    ['between',t('介于','Between')],['notBetween',t('未介于','Not between')],
    ['equal',t('等于','Equal to')],['notEqual',t('不等于','Not equal to')],
    ['greaterThan',t('大于','Greater than')],['lessThan',t('小于','Less than')],
    ['greaterThanOrEqual',t('大于或等于','Greater than or equal to')],
    ['lessThanOrEqual',t('小于或等于','Less than or equal to')],
  ],rule?.operator??'between',t('数据','Data'));
  const header=element('div','sheet-valid-row');
  header.append(field(t('允许','Allow'),type),field(t('数据','Data'),operator));
  const original=rule?.listText??rule?.formula1??'';
  const quoted=rule?.type==='list'&&!!rule.listText?.includes('"');
  const isLiteral=rule?.type==='list'&&(!!rule.listText||original.startsWith('"')&&original.endsWith('"'));
  const isRef=rule?.type==='list'&&!isLiteral;
  const content=isLiteral&&!rule?.listText?original.slice(1,-1).replaceAll('""','"'):original;
  const inputList=textField(t('来源','Source'),rule?.type==='list'?(isRef?'=':'')+content:'');
  const custom=textField(t('公式','Formula'),rule?.type==='custom'?original:'');
  const first=textField(t('最小值','Minimum'),rule?.type!=='list'&&rule?.type!=='custom'?original:'');
  const second=textField(t('最大值','Maximum'),rule?.formula2??'');
  const reference=textField(t('下拉选项区域','Source range'),isRef?'='+original:'');
  function attachPicker(entry:ReturnType<typeof textField>,absolute=false){
    const select=gridPickButton(app,panel,entry.node,change=>pick(ref=>{
      const start=ref.lastIndexOf('!')+1;
      change('='+ref.slice(0,start)+(absolute?ref.slice(start).replace(/([A-Z]+)(\d+)/gu,'$$$1$$$2'):ref.slice(start)));
    }));
    entry.field.classList.add('sheet-valid-value');
    entry.field.append(select);
  }
  attachPicker(reference,true);attachPicker(inputList,true);
  for(const entry of [custom,first,second])attachPicker(entry);
  const dropdown=check(t('提供下拉箭头','In-cell drop-down'),!rule?.showDropDown);
  const blank=check(t('忽略空值','Ignore blank'),rule?.allowBlank??true);
  const flags=element('div','sheet-valid-row');
  flags.append(blank.field,dropdown.field);
  conditions.append(element('strong','',t('有效性条件','Validation criteria')),header,first.field,second.field,
    inputList.field,custom.field,flags);
  const same=rules.filter(item=>rule&&item.id!==rule.id&&item.type===rule.type&&item.operator===rule.operator&&
    item.formula1===rule.formula1&&item.formula2===rule.formula2&&item.listText===rule.listText&&item.source===rule.source&&
    item.allowBlank===rule.allowBlank&&item.showDropDown===rule.showDropDown);
  const all=check(t('对有同样设置的其他单元格应用更改','Apply changes to cells with the same settings'),false);
  const selected=range.split(':').every(v=>v===cell)?cell:range;
  const target=textField(t('应用范围','Applies to'),selected);
  const originalRanges=rule?.ranges.join(' ')??selected;
  const canSplit=!!rule&&!!inspect&&originalRanges!==selected;
  all.node.disabled=!canSplit&&!same.length;
  const scope=element('details','sheet-valid-range');
  const summary=element('summary');
  scope.append(summary,target.field);
  target.field.append(gridPickButton(app,panel,target.node,pick));
  function impact(){
    summary.textContent=t('应用范围 ','Applies to ')+target.node.value+(all.node.checked&&same.length?' + '+same.length:'');
  }
  all.node.onchange=()=>{
    target.node.value=all.node.checked?originalRanges:selected;
    target.field.hidden=all.node.checked;
    impact();
  };
  target.node.oninput=impact;
  impact();
  const manual=check(t('手动添加下拉选项','Add options manually'),!isRef,true);
  const fromRange=check(t('从单元格选择下拉选项','Select options from cells'),isRef,true);
  const entries=quickItems(t,isLiteral?(quoted?xlsxQuotedItems(content)??[]:content.split(',')):[]);
  const top=element('div','sheet-quick-header');
  top.append(manual.field,entries.toolbar);
  const quickPane=element('div','sheet-quick-pane');
  quickPane.append(top,entries.panel,fromRange.field,reference.field);
  const showPrompt=check(t('选定单元格时显示输入信息','Show input message when cell is selected'),rule?.showInputMessage??true);
  const promptTitle=textField(t('标题','Title'),rule?.promptTitle??'',32);
  const prompt=textField(t('输入信息','Input message'),rule?.prompt??'',255,true);
  const showError=check(t('输入无效数据时显示出错警告','Show error alert after invalid input'),rule?.showErrorMessage??true);
  const errorStyleLabel=t('样式','Style');
  const errorStyle=options([['stop',t('停止','Stop')],['warning',t('警告','Warning')],['information',t('信息','Information')]],
    rule?.errorStyle??'stop',errorStyleLabel);
  const errorTitle=textField(t('标题','Title'),rule?.errorTitle??'',32);
  const error=textField(t('错误信息','Error message'),rule?.error??'',225,true);
  const alertIcon=element('div','sheet-valid-icon');
  messages.append(showPrompt.field,promptTitle.field,prompt.field);
  const warningFields=element('div','sheet-valid-error-fields');
  warningFields.append(field(errorStyleLabel,errorStyle),errorTitle.field,alertIcon,error.field);
  warnings.append(showError.field,warningFields);
  settings.append(quick?quickPane:conditions,all.field);
  if(!quick)settings.append(scope);
  const panes=[settings,messages,warnings];
  function chooseTab(index:number){
    panes.forEach((pane,i)=>{pane.hidden=i!==index; tabs.children[i]?.setAttribute('aria-selected',String(index===i))});
  }
  [t('设置','Settings'),t('输入信息','Input message'),t('出错警告','Error alert')].forEach((caption,i)=>{
    const tab=button(caption,()=>chooseTab(i));tab.setAttribute('role','tab');tabs.append(tab);
  });
  const isPair=()=>['between','notBetween'].includes(operator.value);
  const measured=()=>!['none','custom','list'].includes(type.value);
  function refresh(){
    for(const node of [promptTitle.node,prompt.node])node.disabled=!showPrompt.node.checked;
    for(const node of [errorStyle,errorTitle.node,error.node])node.disabled=!showError.node.checked;
    alertIcon.hidden=!showError.node.checked;
    alertIcon.dataset.severity=errorStyle.value;
    alertIcon.replaceChildren(icon(errorStyle.value==='stop'?'octagon-x':errorStyle.value==='warning'?'triangle-alert':'info'));
    const list=type.value==='list';
    inputList.field.hidden=dropdown.field.hidden=!list;
    custom.field.hidden=type.value!=='custom';
    blank.node.disabled=type.value==='none';
    operator.disabled=!measured();
    first.field.hidden=!measured();
    second.field.hidden=!measured()||!isPair();
    let min=t('最小值','Minimum'),max=t('最大值','Maximum');
    if(type.value==='date'){min=t('开始日期','Start date');max=t('结束日期','End date')}
    if(type.value==='time'){min=t('开始时间','Start time');max=t('结束时间','End time')}
    if(!isPair())min=type.value==='date'?t('日期','Date'):type.value==='time'?t('时间','Time'):t('数值','Value');
    for(const [entry,name] of [[first,min],[second,max]] as const){
      if(entry.field.firstElementChild)entry.field.firstElementChild.textContent=name;entry.node.setAttribute('aria-label',name);
    }
    entries.toolbar.inert=entries.panel.inert=fromRange.node.checked;
    reference.node.disabled=!fromRange.node.checked;
    const picker=reference.field.querySelector('button');
      if(picker)picker.disabled=reference.node.disabled;
    status.textContent='';
  }
  for(const node of [manual.node,fromRange.node,showPrompt.node,showError.node,type,operator,errorStyle])node.addEventListener('change',refresh);
  let clearing=false;
  const clear=button(t('全部清除','Clear all'),()=>{
    clearing=true;type.value='none';operator.value='between';
    blank.node.checked=showPrompt.node.checked=showError.node.checked=dropdown.node.checked=true;
    first.node.value=second.node.value=inputList.node.value=custom.node.value=reference.node.value='';
    prompt.node.value=promptTitle.node.value=error.node.value=errorTitle.node.value='';
    errorStyle.value='stop';chooseTab(0);refresh();
    if(quick){entries.clear();manual.node.checked=true;refresh()}
    status.textContent=t('确定后只移除有效性设置，保留数据和格式。','Confirm to remove the validation rule and keep the data and formatting.');
  });
  const footer=element('div','sheet-validation-actions');
  const submit=element('button','primary-button',app.tr('confirm'));
  submit.type='submit';
  footer.append(clear,button(app.tr('cancel'),()=>app.popups.close(true)),submit);
  tabs.hidden=quick;
  form.append(tabs,...panes,status,footer);
  panel.append(element('strong','sheet-valid-title',title),form);
  form.addEventListener('input',event=>{
    if(event.target===all.node||event.target===target.node)return;
    clearing=false;
    if(quick)type.value='list';
    status.textContent='';
  });
  function fail(reason:string){status.textContent=reason;chooseTab(0)}
  function limit(field:ReturnType<typeof textField>){
    const value=field.node.value.trim();
    if(value.startsWith('='))return value.slice(1);
    if(type.value==='date'&&/^\d{4}[./-]/u.test(value)){
      const parsed=parseSheetDateEntry(value,'year-month-day',dateSystem);
      if(!parsed)throw new Error(t('请输入有效日期。','Enter a valid date.'));
      return String(parsed.value);
    }
    if(type.value==='time'&&value.includes(':')){
      const match=/^(\d\d?):(\d\d)(?::(\d\d))?$/u.exec(value);
      if(!match||Number(match[1])>=24||Number(match[2])>=60||Number(match[3]??0)>=60)
        throw new Error(t('请输入有效时间。','Enter a valid time.'));
      return String((Number(match[1])*3600+Number(match[2])*60+Number(match[3]??0))/86400);
    }
    return value;
  }
  form.addEventListener('submit',async event=>{
    event.preventDefault();
    if(submit.disabled)return;
    const ranges=target.node.value.trim().toUpperCase().split(/[\s,]+/u).filter(Boolean);
    if(!ranges.length){fail(t('请指定目标区域。','Choose a destination.'));return}
    const category=validationCategory(type.value);
    const removing=clearing||category==='none'&&![prompt.node,promptTitle.node].some(entry=>entry.value);
    if(removing&&!rule){app.popups.close(true);return}
    const isList=category==='list';
    let formula1:string|undefined,formula2:string|undefined,listText:string|undefined;
    const literal=quick?manual.node.checked:!inputList.node.value.trim().startsWith('=');
    try {
      if(isList&&literal){
        const raw=inputList.node.value.trim();
        const items=quick?entries.values():quoted?xlsxQuotedItems(raw):raw.split(',').map(v=>v.trim());
        if(!items?.length||items.includes(''))return fail(t('请删除空项或补充选项。','Fill in or remove empty items.'));
        if(quoted||items.some(value=>value.includes(','))){
          listText=formatXlsxQuotedItems(items);
        }else{
          formula1='"'+items.join(',').replaceAll('"','""')+'"';
          if(formula1.length>257)return fail(t('候选项超过 255 字符，请使用区域来源。','Use a range for lists longer than 255 characters.'));
        }
      }else if(isList){
        formula1=(quick?reference:inputList).node.value.trim().replace(/^=/u,'');
        if(!formula1)return fail(t('请选择来源。','Select a list source.'));
        if(quick&&/^[A-Z]+\d+(?::[A-Z]+\d+)?$/iu.test(formula1))
          formula1=formula1.toUpperCase().replace(/([A-Z]+)(\d+)/gu,'$$$1$$$2');
      }else if(category==='custom'){
        formula1=custom.node.value.trim().replace(/^=/u,'');
        if(!formula1)return fail(t('请输入公式。','Enter a formula.'));
      }else if(measured()){
        formula1=limit(first);
        if(isPair())formula2=limit(second);
        if(!formula1||isPair()&&!formula2)return fail(t('请填写完整的有效性条件。','Enter all required limits.'));
        if(isPair()&&Number(formula1)>Number(formula2))
          return fail(t('最大值必须大于或等于最小值。','The maximum must be greater than or equal to the minimum.'));
      }
      const command:SourceCommand<'sheet.setDataValidation'|'sheet.deleteDataValidation'>=removing&&rule?{kind:'sheet.deleteDataValidation',sheetId,validationId:rule.id}:{
        kind:'sheet.setDataValidation',sheetId,...(rule && {validationId:rule.id}),
        // Author edited quoted choices through the base alternate-content
        // form. Leave imported extension rules in place on range-only edits.
        source:listText!==undefined&&listText!==rule?.listText?'base':
          rule?.source==='x14'||isList&&!literal&&formula1?.includes('!')?'x14':'base',
        ranges,type:category,operator:measured()?validationOperator(operator.value):'between',...optionalField('imeMode',validationImeMode(rule?.imeMode)),...optionalField('referenceState',rule?.referenceState),
        allowBlank:quick?true:blank.node.checked,showDropDown:isList&&!quick&&!dropdown.node.checked,
        showInputMessage:quick?true:showPrompt.node.checked,promptTitle:promptTitle.node.value,prompt:prompt.node.value,
        showErrorMessage:quick?true:showError.node.checked,errorStyle:validationErrorStyle(errorStyle.value),
        errorTitle:errorTitle.node.value,error:error.node.value,...optionalField('formula1',formula1),...optionalField('formula2',formula2),...optionalField('listText',listText),
      };
      const related=all.node.checked?same.map(item=>({...command,validationId:item.id,...(removing?{}:
        {ranges:item.ranges,...optionalField('referenceState',item.referenceState),...optionalField('imeMode',validationImeMode(item.imeMode))})})):[];
      const pending:SingleEdit[]=[command,...related];
      submit.disabled=true;form.inert=true;
      if(inspect&&isList&&!literal&&formula1!==original){
        const info=await inspect({sourcePreview:formula1});
        if(info.issue)return fail((info.issue==='#NAME?'?t('找不到此名称。','Name not found.'):
          t('请检查区域或循环引用。','Check the range or circular references.'))+' '+info.issue);
      }
      if(inspect&&rule&&!all.node.checked&&ranges.join(' ')!==originalRanges){
        if(ranges.length!==1)return fail(t('请先选择一个连续区域。','Select a single continuous range.'));
        const plan=await inspect({splitValidationId:rule.id,splitRange:ranges[0]});
        if(plan.remaining){

          pending.length=0;pending.push(readValidation(plan.remaining));
          if(command.kind==='sheet.setDataValidation'){
            const anchor=readValidationAnchor(plan.anchor);
            const {validationId:_previousId,formula1:first,formula2:second,...rest}=command;
            pending.push({...rest,
              ...optionalField('formula1',rule.formula1!==undefined&&first===rule.formula1?anchor.formula1:first),
              ...optionalField('formula2',rule.formula2!==undefined&&second===rule.formula2?anchor.formula2:second)});
          }
        }
      }
      if(!panel.isConnected)return;
      await apply(pending.length>1?{kind:'document.batch',commands:pending}:itemAt(pending, 0));
      if(panel.isConnected)app.popups.close(true);
    }catch(reason){fail(reason instanceof Error?reason.message:String(reason))}
    finally{submit.disabled=false;form.inert=false}
  });
  chooseTab(0);refresh();
  const width=quick?366:383,height=quick?426:397;
  const origin=new DOMRect(Math.max(8,(innerWidth-width)/2),Math.max(8,(innerHeight-height)/2),0,0);
  app.popups.open(origin,panel,true,false);
  (quick?isRef?reference.node:entries.list:type).focus({preventScroll:true});
}

export function promptSheetValidation(app: Workbench, issue: ValidationIssue, keepCurrent = false): Promise<'accepted' | 'cancelled' | 'retry'> {
  const severity = issue.severity ?? 'stop';
  const title = issue.title || (severity === 'stop' ? label(app, '输入不符合验证规则', 'Value does not meet validation rules')
    : severity === 'warning' ? label(app, '数据验证警告', 'Data validation warning') : label(app, '数据验证提示', 'Data validation information'));
  // A modal tool makes the ordinary overlay host inert. Present validation
  // in the same top layer so the user can review the affected cells.
  const modal = document.querySelector('dialog:modal') ? element('dialog','sheet-settings sheet-validation-alert') : undefined;
  const alert = modal ?? element('div', 'menu sheet-validation-alert');
  alert.dataset.severity = severity;
  alert.setAttribute('aria-label', title);
  alert.setAttribute('role', 'alertdialog');
  alert.setAttribute('aria-modal', 'true');
  const heading = element('div', 'sheet-validation-severity');
  heading.append(icon(severity === 'stop' ? 'octagon-x' : severity === 'warning' ? 'triangle-alert' : 'info'),
    element('strong', '', title));
  alert.append(heading);
  alert.append(element('p', '', issue.message || label(app, '输入与该单元格的验证规则不符。', 'The value does not meet this cell’s validation rule.')));
  const cells = [issue.cell, ...(issue.related ?? [])].filter(Boolean);
  if (cells.length) alert.append(element('small', 'muted',
    cells.slice(0, 8).join(', ') + (cells.length > 8 ? ' · +' + (cells.length - 8) : '')));
  const actions = element('div', 'sheet-validation-actions');
  alert.append(actions);
  return new Promise((resolve,reject) => {
    let decision: 'accepted' | 'cancelled' | 'retry' = 'cancelled';
    const finish = (outcome: typeof decision) => {
      decision = outcome;
      if (!modal) { app.popups.close(true); return }
      modal.onclose = null;
      modal.close();
      modal.remove();
      if (decision === 'accepted') return resolve(decision);
      // Modal tools close on a fulfilled write. Keep the editor and its
      // preview intact when validation stops or the user cancels the edit.
      const message = decision === 'retry' ? label(app,'未写入，请调整后重试。','Revise the input and try again.')
        : label(app,'已取消写入。','Edit cancelled.');
      reject(Object.assign(new Error(message),{code:'XLSX_VALIDATION_CANCELLED',decision}));
    };
    const cancel = button(app.tr('cancel'), () => finish('cancelled'));
    const confirm = button(severity === 'stop' ? label(app, '重试', 'Retry')
      : severity === 'warning' ? label(app, '仍然输入', 'Continue anyway') : app.tr('confirm'),
    () => finish(severity === 'stop' ? 'retry' : 'accepted'), undefined, 'primary-button');
    actions.append(cancel);
    if (severity === 'warning') actions.append(button(label(app, '重试', 'Retry'), () => finish('retry')));
    actions.append(confirm);
    const duplicate = severity === 'warning' && ['拒绝重复输入','Reject duplicate entries'].includes(title);
    const anchor = issue.anchor?.getClientRects().length ? issue.anchor : undefined;
    if(anchor&&!duplicate)alert.dataset.inline='true';
    const enterAccepts=duplicate||!!anchor&&severity==='warning';
    if (duplicate)alert.classList.add('sheet-duplicate-warning');
    if (enterAccepts) {
      alert.insertBefore(element('p','',label(app,'再次按 Enter 确认输入。','Press Enter again to accept the entry.')),actions);
      confirm.addEventListener('keydown', event => {
        if (event.repeat && event.key === 'Enter') event.preventDefault();
      });
    }
    if (modal) {
      modal.oncancel = event => { event.preventDefault(); finish('cancelled') };
      modal.onclose = () => finish('cancelled');
      document.body.append(modal);
      modal.showModal();
    } else {
      app.popups.open(anchor ?? new DOMRect(innerWidth / 2 - 164, innerHeight / 2 - 72, 0, 0), alert,
        !keepCurrent, !anchor, 'bottom', () => resolve(decision));
    }
    (enterAccepts ? confirm : cancel).focus();
  });
}
