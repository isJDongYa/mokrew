import { formatXlsxQuotedItems, xlsxQuotedItems } from '@mokrew/document/xlsx/validation-list';
import type { RangePicker } from './sheet-page-setup.js';
import { gridPickButton } from './sheet-tool-controls.js';
import { button, element, field, icon, input } from './dom.js';
import { officeLabel } from './office-ribbon.js';
import type { Workbench } from './web.js';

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
type Fields = Record<string, unknown>;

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

export function openSheetDataValidation(app: Workbench, anchor: HTMLElement, sheetId: string, range: string,
  rule: SheetValidationRule | undefined, apply: (command: Fields) => Promise<void>,
  pick:RangePicker, quick=false, rules:SheetValidationRule[]=[], cell=range,
  inspect?:(fields:Fields)=>Promise<Fields>): void {
  const localized = (zh: string, en: string) => label(app, zh, en);
  const panel = element('div', 'menu form-popover sheet-validation-dialog');
  panel.setAttribute('role', 'dialog');
  panel.setAttribute('aria-label', localized('数据验证', 'Data validation'));
  const tabs = element('div', 'sheet-validation-tabs');
  tabs.setAttribute('role', 'tablist');
  const form = element('form');
  function textField(caption: string, value: string, max?: number, multiline = false) {
    const node = multiline ? element('textarea') : input('', '');
    node.setAttribute('aria-label', caption);
    node.value = value;
    if (max) node.maxLength = max;
    return { node, field: field(caption, node) };
  }
  function check(caption: string, value: boolean) {
    const node = element('input');
    node.type = 'checkbox';
    node.checked = value;
    node.setAttribute('aria-label',caption);
    const box = element('label', 'sheet-validation-checkbox');
    box.append(node, element('span', '', caption));
    return { node, field: box };
  }
  const target = textField(localized('应用范围', 'Applies to'), rule?.ranges.join(' ') ?? range);
  const typeLabel = localized('规则类型', 'Validation type');
  const type = options([
    ['none', localized('任意值', 'Any value')], ['list', localized('列表', 'List')],
    ['custom', localized('自定义公式', 'Custom formula')], ['whole', localized('整数', 'Whole number')],
    ['decimal', localized('小数', 'Decimal')], ['date', localized('日期', 'Date')],
    ['time', localized('时间', 'Time')], ['textLength', localized('文本长度', 'Text length')],
  ], rule?.type ?? 'list', typeLabel);
  const currentFormula = rule?.listText ?? rule?.formula1 ?? '';
  const quoted=rule?.type==='list'&&!!rule.listText?.includes('"');
  const inline = quoted || currentFormula.startsWith('"') && currentFormula.endsWith('"');
  const listModeLabel = localized('来源类型', 'List source type');
  const listMode = options([
    ['items', localized('输入候选项', 'Literal items')], ['reference', localized('区域或名称', 'Range or name')],
  ], inline || !currentFormula ? 'items' : 'reference', listModeLabel);
  const listModeField = field(listModeLabel, listMode);
  const listSource = textField(localized('列表来源', 'List source'), rule?.type === 'list'
    ? inline && !quoted ? currentFormula.slice(1, -1).replaceAll('""', '"') : currentFormula : '');
  const listHelp = element('p', 'muted sheet-validation-help');
  const dropdown = check(localized('显示单元格下拉列表', 'Show in-cell dropdown'), !rule?.showDropDown);
  const blank = check(localized('忽略空白', 'Ignore blank'), rule?.allowBlank ?? true);
  const formula = textField(localized('验证公式', 'Validation formula'), rule?.type === 'custom' ? currentFormula : '');
  const first = textField(localized('比较值或下限', 'Value or lower limit'), rule?.type !== 'list' && rule?.type !== 'custom' ? currentFormula : '');
  const second = textField(localized('上限', 'Upper limit'), rule?.formula2 ?? '');
  const operatorLabel = localized('比较方式', 'Comparison');
  const operator = options([
    ['between', localized('介于', 'Between')], ['notBetween', localized('不介于', 'Not between')],
    ['equal', localized('等于', 'Equal')], ['notEqual', localized('不等于', 'Not equal')],
    ['greaterThan', localized('大于', 'Greater than')], ['greaterThanOrEqual', localized('大于等于', 'Greater than or equal')],
    ['lessThan', localized('小于', 'Less than')], ['lessThanOrEqual', localized('小于等于', 'Less than or equal')],
  ], rule?.operator ?? 'between', operatorLabel);
  const operatorField = field(operatorLabel, operator);
  const showPrompt = check(localized('选择单元格时显示输入提示', 'Show input message when cell is selected'), rule?.showInputMessage ?? false);
  const promptTitle = textField(localized('提示标题', 'Input message title'), rule?.promptTitle ?? '', 32);
  const prompt = textField(localized('提示内容', 'Input message'), rule?.prompt ?? '', 255, true);
  const showError = check(localized('输入无效时显示错误警告', 'Show error alert after invalid input'), rule?.showErrorMessage ?? true);
  const errorStyleLabel = localized('警告级别', 'Alert style');
  const errorStyle = options([
    ['stop', localized('停止', 'Stop')], ['warning', localized('警告', 'Warning')], ['information', localized('信息', 'Information')],
  ], rule?.errorStyle ?? 'stop', errorStyleLabel);
  const errorTitle = textField(localized('警告标题', 'Error alert title'), rule?.errorTitle ?? '', 32);
  const error = textField(localized('警告内容', 'Error alert message'), rule?.error ?? '', 225, true);
  const settings = element('div', 'sheet-validation-tab');
  const items=element('div','sheet-validation-items');
  const redraw=()=>{
    const raw=listSource.node.value;
    const choices=raw?(quoted?xlsxQuotedItems(raw)??[]:raw.split(',')):[];
    const encode=()=>quoted?formatXlsxQuotedItems(choices):choices.join(',');
    const commit=()=>{listSource.node.value=encode();redraw()};
    const rows=choices.map((v,i)=>{
      const entry=element('div','sheet-validation-item');
      const node=input(localized('候选项 ','Choice ')+(i+1),v);
      node.oninput=()=>{choices[i]=node.value;listSource.node.value=encode()};
      const move=(to:number)=>{choices.splice(i,1);choices.splice(to,0,node.value);commit()};
      const up=button(localized('上移 ','Up ')+(i+1),()=>move(i-1),'arrow-up');
      const down=button(localized('下移 ','Down ')+(i+1),()=>move(i+1),'arrow-down');
      up.disabled=i===0;down.disabled=i===choices.length-1;
      entry.append(node,up,down,button(localized('删除 ','Remove ')+(i+1),()=>{choices.splice(i,1);commit()},'trash-2'));
      return entry;
    });
    const add=button(localized('添加候选项','Add choice'),()=>{
      choices.push('');
      if(choices.length===1)choices[0]=' ';
      commit();
      items.querySelectorAll('input')[choices.length-1]?.focus();
    });
    items.replaceChildren(...rows,add);
  };
  listSource.node.addEventListener('input',redraw);
  redraw();
  const prompts = element('div', 'sheet-validation-tab');
  const errors = element('div', 'sheet-validation-tab');
  settings.append(target.field, field(typeLabel, type), listModeField, listSource.field, listHelp, items, dropdown.field,
    operatorField, first.field, second.field, formula.field, blank.field);
  prompts.append(showPrompt.field, promptTitle.field, prompt.field);
  errors.append(showError.field, field(errorStyleLabel, errorStyle), errorTitle.field, error.field);
  const panes = [
    { caption: localized('规则', 'Settings'), body: settings },
    { caption: localized('输入提示', 'Input message'), body: prompts },
    { caption: localized('错误警告', 'Error alert'), body: errors },
  ];
  const tabButtons = panes.map(({ caption }, index) => button(caption, () => chooseTab(index)));
  function chooseTab(index: number) {
    for (const [i, pane] of panes.entries()) {
      pane.body.hidden = i !== index;
      tabButtons[i]!.setAttribute('aria-selected', String(i === index));
    }
  }
  tabs.append(...tabButtons);
  tabButtons.forEach(tab => tab.setAttribute('role', 'tab'));
  function refresh() {
    for (const node of [promptTitle.node,prompt.node]) node.disabled=!showPrompt.node.checked;
    for (const node of [errorStyle,errorTitle.node,error.node]) node.disabled=!showError.node.checked;
    const list = type.value === 'list';
    const custom = type.value === 'custom';
    const measure = !list && !custom && type.value !== 'none';
    listModeField.hidden = listSource.field.hidden = listHelp.hidden = dropdown.field.hidden = !list;
    formula.field.hidden = !custom;
    operatorField.hidden = first.field.hidden = !measure;
    second.field.hidden = !measure || !['between', 'notBetween'].includes(operator.value);
    items.hidden=!list||listMode.value!=='items';
    listHelp.textContent = listMode.value === 'items'
      ? localized('用逗号分隔候选项。', 'Separate choices with commas.')
      : localized('例如 $K$5:$K$7 或 InspectionMethods。', 'For example, $K$5:$K$7 or InspectionMethods.');
  }
  showPrompt.node.addEventListener('change', refresh);
  showError.node.addEventListener('change', refresh);
  type.addEventListener('change', refresh);
  listMode.addEventListener('change', refresh);
  operator.addEventListener('change', refresh);
  const status = element('div', 'sheet-validation-status');
  status.setAttribute('role', 'status');
  const footer = element('div', 'sheet-validation-actions');
  const submit = element('button', 'primary-button', app.tr('confirm'));
  submit.type = 'submit';
  const close = button(app.tr('cancel'), () => app.popups.close(true));
  if (rule) footer.append(button(localized('清除规则','Clear rule'),()=>{
    type.value='none';
    chooseTab(0);
    refresh();
    status.textContent=localized('确认后仅清除验证规则，保留数据和样式。','Confirm to remove the validation rule and keep the data and formatting.');
  }));
  const same=rules.filter(item=>rule && item.id!==rule.id && item.type===rule.type && item.operator===rule.operator &&
    item.formula1===rule.formula1 && item.formula2===rule.formula2 && item.listText===rule.listText && item.source===rule.source);
  const all=check(localized('同时应用到相同条件的区域','Apply to identical validation rules'),false);
  all.field.hidden=!same.length;
  const only=check(localized('仅当前单元格','Only current cell')+' '+cell,false);
  only.field.hidden=!rule || !inspect || rule.ranges.join(' ')===cell;
  const scope=element('small','sheet-validation-impact');
  const original=target.node.value;
  function impact(){
    const ranges=all.node.checked?same.flatMap(item=>item.ranges):[];
    scope.textContent=localized('将影响 ','Applies to ')+[target.node.value,...ranges].join(', ');
  }
  function chooseScope(){
    target.node.readOnly=only.node.checked;
    all.node.disabled=only.node.checked;
    if (only.node.checked) all.node.checked=false;
    target.node.value=only.node.checked?cell:original;
    selectTarget.disabled=only.node.checked;
    impact();
  }
  only.node.onchange=chooseScope;
  all.node.onchange=impact;
  target.node.addEventListener('input',impact);
  settings.append(only.field,all.field,scope);
  impact();
  const selectSource=gridPickButton(app,panel,listSource.node,onChange=>pick(ref=>{
    const start=ref.lastIndexOf('!')+1;
    onChange(ref.slice(0,start)+ref.slice(start).replace(/([A-Z]+)(\d+)/gu,'$$$1$$$2'));
  }));
  const selectTarget=gridPickButton(app,panel,target.node,pick);
  const sync=()=>{selectSource.hidden=type.value!=='list'||listMode.value!=='reference'};
  listSource.field.append(selectSource);
  target.field.append(selectTarget);
  listMode.addEventListener('change',sync);
  type.addEventListener('change',sync);
  sync();
  if(quick && (!rule||rule.type==='list')) {
    const toggle=button(localized('高级设置','Advanced'),()=>{
      tabs.hidden=!tabs.hidden;
      chooseTab(0);
      toggle.textContent=tabs.hidden?localized('高级设置','Advanced'):localized('简易列表','Simple list');
    });
    tabs.hidden=true;
    footer.append(toggle);
  }
  footer.append(close, submit);
  form.append(tabs, ...panes.map(pane => pane.body), status, footer);
  panel.append(form);
  form.addEventListener('submit', async event => {
    event.preventDefault();
    if (submit.disabled) return;
    const ranges = target.node.value.trim().toUpperCase().split(/[\s,]+/u).filter(Boolean);
    const category = type.value;
    const content = (node: HTMLInputElement | HTMLTextAreaElement) => node.value.trim().replace(/^=/u, '');
    const isList = category === 'list';
    const source = content(listSource.node);
    const keepQuoted=quoted&&isList&&listMode.value==='items';
    const preserveList=rule?.listText&&isList&&source===currentFormula;
    const formula1 = isList ? listMode.value === 'items'
      ? '"' + source.split(',').map(item => item.trim().replaceAll('"', '""')).join(',') + '"'
      : source : category === 'custom' ? content(formula.node) : category === 'none' ? undefined : content(first.node);
    const formula2 = !second.field.hidden ? content(second.node) : undefined;
    if (!ranges.length || (category !== 'none' && (isList ? !source : !formula1))) {
      status.textContent = localized('请填写范围和规则。', 'Enter a range and validation rule.');
      chooseTab(0);
      return;
    }
    if (isList && listMode.value==='items') {
      const items=keepQuoted?xlsxQuotedItems(source):source.split(',').map(value=>value.trim());
      if (!items){status.textContent=localized('请检查候选项的引号。','Check quotation marks in the choices.');chooseTab(0);return;}
      if (items.includes('')||new Set(items).size!==items.length) {
        status.textContent=localized('请删除空项或重复项。','Remove blank or duplicate items.');
        chooseTab(0);
        return;
      }
    }
    if (!keepQuoted && formula1 && isList && listMode.value === 'items' && formula1.length > 257) {
      status.textContent = localized('候选项超过 255 字符，请使用区域来源。', 'Use a range source for lists longer than 255 characters.');
      chooseTab(0);
      return;
    }
    submit.disabled = true;
    const command:Fields=category==='none'&&rule?{kind:'sheet.deleteDataValidation',sheetId,validationId:rule.id}:{
      kind: 'sheet.setDataValidation', sheetId, validationId: rule?.id,
      source: rule?.source === 'x14' || (isList && listMode.value === 'reference' && source.includes('!')) ? 'x14' : 'base',
      ranges, type: category, operator: operator.value, imeMode: rule?.imeMode, referenceState: rule?.referenceState,
      allowBlank: blank.node.checked, showDropDown: isList && !dropdown.node.checked,
      showInputMessage: showPrompt.node.checked, promptTitle: promptTitle.node.value,
      prompt: prompt.node.value, showErrorMessage: showError.node.checked, errorStyle: errorStyle.value,
      errorTitle: errorTitle.node.value, error: error.node.value,
      ...(keepQuoted||preserveList ? { listText: source } : { formula1 }), formula2,
    };
    const related=all.node.checked?same.map(item=>({...command,validationId:item.id,
      ...(category==='none'?{}:{ranges:item.ranges,referenceState:item.referenceState,imeMode:item.imeMode})})):[];
    try {
      const single=only.node.checked;
      const pending=[command,...related];
      if (inspect && (single || isList && listMode.value==='reference' && source!==currentFormula)) {
        form.inert=true;
        if(isList && listMode.value==='reference' && source!==currentFormula) {
          const info=await inspect({sourcePreview:source});
          if (info.issue) {
            chooseTab(0);
            throw new Error(info.issue==='#NAME?'?localized('找不到此名称，请检查名称和作用域。','Unknown name. Check its spelling and scope.'):
              localized('列表来源无效，请检查区域或循环引用。','Check the range or circular references.')+' '+info.issue);
          }
        }
        if (single && rule) {
          const plan=await inspect({splitValidationId:rule.id});
          if (plan.remaining) {
            pending.length=0;
            pending.push(plan.remaining as Fields);
            if (category!=='none') {
              const anchor=plan.anchor as Fields;
              for (const key of ['formula1','formula2'] as const) if(command[key]===rule[key])command[key]=anchor[key];
              delete command.validationId;
              pending.push(command);
            }
          }
        }
        if (!panel.isConnected) return;
      }
      await apply(pending.length>1?{kind:'document.batch',commands:pending}:pending[0]!);
      if (panel.isConnected) app.popups.close(true);
    } catch(reason) {
      if (panel.isConnected) {
        status.textContent = reason instanceof Error ? reason.message : String(reason);
        submit.disabled = false;
      }
    } finally { form.inert=false }
  });
  chooseTab(0);
  refresh();
  app.popups.open(anchor.getBoundingClientRect(), panel, true, false);
  target.node.focus();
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
    const anchor = duplicate && issue.anchor?.getClientRects().length ? issue.anchor : undefined;
    if (duplicate) {
      alert.classList.add('sheet-duplicate-warning');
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
    (duplicate ? confirm : cancel).focus();
  });
}
