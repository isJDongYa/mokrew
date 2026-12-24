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
import { readRuleType, readRuleOperator, readVisual } from './sheet-planned-edits.js';
import { optionalField } from '@mokrew/contracts/field-values';
import type { SpreadsheetEdit } from './sheet-workbench.js';
import {conditionalSample} from './sheet-conditional-gallery.js';
import { sheetColumn,sheetRange } from '@mokrew/document/sheet-layout';
import { button, element, field, input } from '@mokrew/workbench/ui/elements';
import type { Workbench } from '@mokrew/growth.web/ui/web';

export type SheetConditionalRule = {
  id: string; priority: number; ranges: string[]; type?: string; formulas: string[]; dxfId?: number;
  stopIfTrue: boolean; operator?: string; rank?: number; differentialStyle?: {
    fill?: { foreground?: { rgb?: string }; background?: { rgb?: string } };
    font?: { color?: { rgb?: string }; bold?: boolean; italic?: boolean; strike?: boolean; underline?: string };
  };
  visual?: Record<string, unknown>; previewScale?: {low:number;high:number};
};
type Fields = Record<string, unknown>;

export function openSheetConditionalFormatting(app: Workbench, anchor: HTMLElement, sheetId: string, range: string,
  allRules: readonly SheetConditionalRule[], apply: (command: SpreadsheetEdit) => Promise<void>,
  preview: (rule?: SheetConditionalRule) => void, readScale:()=>Promise<Fields>): void {
  const label = (zh: string, en: string) => app.language.startsWith('zh') ? zh : en;
  let rules=allRules;
  const active=sheetRange(range);
  function remainder(source:string) {
    const area=sheetRange(source);
    if(!active||!area)return [source];
    const {start:a,end:b}=area;
    const x=Math.max(active.start.column,a.column), y=Math.max(active.start.row,a.row);
    const right=Math.min(active.end.column,b.column),bottom=Math.min(active.end.row,b.row);
    if(x>right||y>bottom)return [source];
    const parts:string[]=[];
    const keep=(l:number,t:number,r:number,d:number)=>{
      if (r<l||d<t)return;
      const start=sheetColumn(l)+t,end=sheetColumn(r)+d;
      parts.push(start===end?start:start+':'+end);
    };
    keep(a.column,a.row,b.column,y-1);
    keep(a.column,bottom+1,b.column,b.row);
    keep(a.column,y,x-1,bottom);
    keep(right+1,y,b.column,bottom);
    return parts;
  }
  const panel = element('div', 'menu form-popover sheet-conditional-manager');
  panel.setAttribute('role', 'dialog');
  panel.setAttribute('aria-label', label('条件格式', 'Conditional formatting'));
  const heading = element('strong', '', label('条件格式规则', 'Conditional formatting rules'));
  const list = element('div', 'sheet-conditional-rules');
  list.setAttribute('role', 'listbox');
  list.setAttribute('aria-label', label('规则顺序', 'Rule order'));
  const controls = element('div', 'sheet-conditional-actions');
  const status = element('div', 'sheet-conditional-status muted');
  status.setAttribute('role', 'status');
  const editor = element('div', 'sheet-conditional-editor');
  const scope=element('select');
  scope.setAttribute('aria-label',label('显示规则','Show rules'));
  scope.add(new Option(label('当前工作表','This worksheet'),'sheet'));
  scope.add(new Option(label('当前选定区域','Current selection'),'selection'));
  scope.onchange=()=>{
    rules=scope.value==='selection'?allRules.filter(rule=>rule.ranges.some(ref=>remainder(ref)[0]!==ref)):allRules;
    selected=0;show=false;editor.replaceChildren();refresh();
  };
  const presets=element('div','sheet-rule-presets');
  const threshold=input(label('比较值','Threshold'),'0','number');
  threshold.step='any';
  presets.append(threshold);
  for (const [operator,title,paint] of [['greaterThan',label('大于','Greater than'),'#ffc7ce'],
    ['lessThan',label('小于','Less than'),'#c6efce'],['equal',label('等于','Equal to'),'#ffeb9c']] as const) {
    const sample=button(title,()=>{
      if(!Number.isFinite(threshold.valueAsNumber))return;
      run({kind:'sheet.setConditionalFormattingRule',sheetId,ranges:[range],priority:1,type:'cellIs',operator,
        formulas:[threshold.value],stopIfTrue:false,format:{fill:paint}});
    });
    sample.style.backgroundColor=paint;
    sample.onmouseenter=sample.onfocus=()=>{
      if(Number.isFinite(threshold.valueAsNumber)) preview({id:'preset',ranges:[range],type:'cellIs',priority:1,operator,
        formulas:[threshold.value],stopIfTrue:false,differentialStyle:{fill:{foreground:{rgb:paint}}}});
    };
    sample.onmouseleave=sample.onblur=()=>preview(show?rules[selected]:undefined);
    presets.append(sample);
  }
  const palette=element('div','sheet-rule-visuals');
  const limits=[{type:'min'},{type:'max'}];
  const rgb=(hex:string)=>({kind:'rgb',rgb:'FF'+hex});
  const visuals=[
    {title:label('数据条','Data bar'),visual:{kind:'dataBar',thresholds:limits,color:rgb('4472C4')}},
    {title:label('色阶','Color scale'),visual:{kind:'colorScale',thresholds:limits,colors:[rgb('FEE68C'),rgb('4BB389')]}},
    {title:label('图标集','Icon set'),visual:{kind:'iconSet',iconSet:'3TrafficLights1',
      thresholds:[0,33,67].map(percent=>({type:'percent',value:String(percent)}))}},
  ];
  let scale:Promise<Fields>|undefined,hovered:HTMLElement|undefined;
  for(const {title,visual} of visuals) {
    const type=readRuleType(visual.kind);
    const rule={ranges:[range],priority:1,type,...optionalField('visual',readVisual(visual)),formulas:[],stopIfTrue:false};
    const sample=button(title,()=>run({kind:'sheet.setConditionalFormattingRule',sheetId,...rule}));
    sample.dataset.visualRule=type;
    sample.prepend(element('span','',type==='iconSet'?'● ● ●':''));
    sample.onmouseenter=sample.onfocus=()=>{
      hovered=sample;
      scale??=readScale();
      void scale.then(({low,high})=>{
        if(!panel.isConnected||hovered!==sample)return;
        if(typeof low==='number'&&typeof high==='number')preview({...rule,id:'preset',previewScale:{low,high}});
        else status.textContent=label('选区中没有可预览的数值','No numbers in this selection');
      }).catch(()=>{scale=undefined});
    };
    sample.onmouseleave=sample.onblur=()=>{
      if(hovered!==sample)return;
      hovered=undefined;
      preview(show?rules[selected]:undefined);
    };
    palette.append(sample);
  }
  panel.append(heading,presets,palette,scope,list,controls,editor,status);
  let selected = 0;
  let show = false;
  let pending = false;
  function editableRule(rule:SheetConditionalRule) {
    const {type,operator,visual,...rest}=rule;
    return {...rest,type:readRuleType(type),...optionalField('operator',readRuleOperator(operator)),...optionalField('visual',readVisual(visual))};
  }
  const describe = (rule: SheetConditionalRule) => {
    if (rule.type === 'expression') return '=' + rule.formulas[0];
    if (rule.type === 'cellIs') return [comparisons[rule.operator ?? '']?.[1] ?? rule.operator, ...rule.formulas].join(' ');
    const native: Record<string, string> = {
      duplicateValues: label('重复值', 'Duplicate values'), uniqueValues: label('唯一值', 'Unique values'),
      dataBar: label('数据条', 'Data bar'), colorScale: label('色阶', 'Color scale'),
      iconSet: label('图标集', 'Icon set'), top10: label('排名前列', 'Top ranked') + ' ' + (rule.rank ?? ''),
    };
    return native[rule.type ?? ''] ?? rule.type ?? label('其他规则', 'Other rule');
  };
  const comparisons: Record<string, [string,string]> = {
    greaterThan: ['>', '>'], greaterThanOrEqual: ['≥', '≥'], lessThan: ['<', '<'], lessThanOrEqual: ['≤', '≤'],
    equal: ['=', '='], notEqual: ['≠', '≠'],
    between: [label('介于', 'Between'), label('介于', 'Between')],
    notBetween: [label('不介于', 'Not between'), label('不介于', 'Not between')],
  };
  const edit = button(label('编辑规则', 'Edit rule'), () => editRule(rules[selected]), 'pencil');
  const create = button(label('新建规则', 'New rule'), () => editRule(), 'plus');
  const deleteRule = button(label('删除规则', 'Delete rule'), () => {
    const rule = rules[selected];
    if(!rule)return;
    if(scope.value==='selection') {
      const left=rule.ranges.flatMap(remainder);
      status.textContent=left.length?label('移除后保留 ','Remaining ranges ')+left.join(' '):label('将移除整条规则。','The entire rule will be removed.');
      editor.replaceChildren(button(label('确认移除','Confirm removal'),()=>run(left.length?
        {...editableRule(rule),kind:'sheet.setConditionalFormattingRule',sheetId,ruleId:rule.id,ranges:left}:
        {kind:'sheet.deleteConditionalFormattingRule',sheetId,ruleId:rule.id})));
    } else run({ kind: 'sheet.deleteConditionalFormattingRule', sheetId, ruleId: rule.id });
  }, 'trash-2');
  const up = button(label('提高优先级', 'Move rule up'), () => move(-1), 'arrow-up');
  const down = button(label('降低优先级', 'Move rule down'), () => move(1), 'arrow-down');
  const rangePreview = button(label('预览规则范围', 'Preview rule range'), () => {
    show = !show;
    refresh();
  }, 'scan');
  const close = button(app.tr('close'), () => app.popups.close(true), 'x');
  controls.append(create, edit, deleteRule, up, down, rangePreview, close);
  list.addEventListener('keydown',event=>{
    if (!rules.length || !['ArrowDown','ArrowUp','Home','End'].includes(event.key)) return;
    event.preventDefault();
    const target = event.key==='Home' ? 0 : event.key==='End' ? rules.length-1 : selected+(event.key==='ArrowDown' ? 1 : -1);
    selected = Math.max(0,Math.min(rules.length-1,target));
    editor.replaceChildren();
    refresh();
    list.querySelector<HTMLElement>('[aria-selected="true"]')?.scrollIntoView({block:'nearest'});
  });
  function refresh() {
    const keepFocus = list.contains(document.activeElement);
    list.replaceChildren(...rules.map((rule, index) => {
      const description = describe(rule);
      const item = button(description, () => { selected = index; editor.replaceChildren(); refresh() });
      item.className = 'sheet-conditional-rule';
      item.setAttribute('role', 'option');
      item.setAttribute('aria-selected', String(index === selected));
      item.setAttribute('aria-label',[description,label('优先级 ','Priority ')+rule.priority,rule.ranges.join(' '),
        ...(rule.stopIfTrue ? [label('为真则停止','Stop if true')] : [])].join(' · '));
      item.tabIndex = index===selected ? 0 : -1;
      item.dataset.rulePriority = String(rule.priority);
      const paint = rule.differentialStyle?.fill?.foreground?.rgb ?? rule.differentialStyle?.fill?.background?.rgb;
      const swatch = element('span', 'sheet-conditional-swatch');
      if (paint) swatch.style.backgroundColor = '#' + paint.slice(-6);
      const font = rule.differentialStyle?.font;
      if (font?.color?.rgb) swatch.style.color='#'+font.color.rgb.slice(-6);
      if (font?.bold) swatch.style.fontWeight='bold';
      if (font?.italic) swatch.style.fontStyle='italic';
      if (font?.underline&&font.underline!=='none') swatch.style.textDecoration='underline';
      if (font?.strike) swatch.style.textDecoration='line-through';
      if (rule.visual) swatch.append(conditionalSample(rule.visual));
      else swatch.textContent='AaBb 123';
      const absolute=rule.ranges.map(ref=>ref.replace(/\$?([A-Za-z]+)\$?(\d+)/gu,(_,col: string,row: string)=>'$'+col+'$'+row));
      item.replaceChildren(element('span', '', String(rule.priority)), swatch, element('span', '', description),
        element('small', 'muted', '='+absolute.join(' ')));
      item.toggleAttribute('data-stop', rule.stopIfTrue);
      return item;
    }));
    if (keepFocus) list.querySelector<HTMLElement>('[aria-selected="true"]')?.focus({preventScroll:true});
    const rule = rules[selected];
    edit.disabled = deleteRule.disabled = rangePreview.disabled = !rule || pending;
    create.disabled = pending;
    up.disabled = pending || selected === 0 || !rule;
    down.disabled = pending || selected >= rules.length - 1 || !rule;
    rangePreview.setAttribute('aria-pressed', String(show));
    if (pending) status.textContent = label('正在保存…', 'Applying…');
    else if (show && rule) {
      status.textContent = label('边框表示作用范围，实色边框表示已生效。', 'Outlined cells are covered. Solid outlines show applied formatting.');
    } else status.textContent = rules.length ? '' : label('当前工作表暂无规则。', 'This sheet has no conditional formatting rules.');
    preview(show ? rule : undefined);
  }
  function move(direction: number) {
    const rule = rules[selected];
    const neighbor = rules[selected + direction];
    if (rule && neighbor) run({ ...editableRule(rule), kind: 'sheet.setConditionalFormattingRule', sheetId, ruleId: rule.id, priority: neighbor.priority });
  }
  function run(command: SpreadsheetEdit) {
    if (pending) return;
    pending = true;
    refresh();
    void apply(command).then(() => { if (panel.isConnected) app.popups.close(true) }).catch((error: unknown) => {
      if (!panel.isConnected) return;
      pending = false;
      refresh();
      status.textContent = error instanceof Error ? error.message : String(error);
    });
  }
  function editRule(rule?: SheetConditionalRule) {
    const form = element('form');
    const ranges = input(label('应用范围', 'Applies to'), rule?.ranges.join(' ') ?? range);
    const type = element('select');
    type.setAttribute('aria-label', label('规则类型', 'Rule type'));
    const newTypes = [
      ['expression', label('公式', 'Formula')], ['cellIs', label('单元格值', 'Cell value')],
      ['duplicateValues', label('重复值', 'Duplicate values')], ['uniqueValues', label('唯一值', 'Unique values')],
    ];
    if (rule?.type && !newTypes.some(role => role[0] === rule.type)) newTypes.push([rule.type, describe(rule)]);
    type.append(...newTypes.map(([id,text]) => new Option(text,id)));
    type.value = rule?.type ?? 'expression';
    if (rule && !rule.type) type.disabled = true;
    const operator = element('select');
    operator.setAttribute('aria-label', label('比较方式', 'Comparison'));
    operator.append(...Object.entries(comparisons).map(([id,[text]]) => new Option(text,id)));
    operator.value = rule?.operator ?? 'greaterThanOrEqual';
    const expression = input(label('公式或比较值', 'Formula or comparison value'), rule?.formulas[0] ?? '');
    const second = input(label('第二个比较值', 'Second comparison value'), rule?.formulas[1] ?? '');
    const stop = element('input');
    stop.type = 'checkbox';
    stop.checked = rule?.stopIfTrue ?? false;
    const oldFill = rule?.differentialStyle?.fill?.foreground?.rgb ?? rule?.differentialStyle?.fill?.background?.rgb;
    const fill = input(label('填充颜色', 'Fill color'), oldFill ? '#' + oldFill.slice(-6) : '#d2e7fa', 'color');
    const changeFill = element('input');
    changeFill.type = 'checkbox';
    changeFill.checked = !rule;
    fill.addEventListener('input', () => { changeFill.checked = true });
    const originalFont = rule?.differentialStyle?.font;
    const textColor = input(label('文字颜色', 'Text color'), originalFont?.color?.rgb ? '#' + originalFont.color.rgb.slice(-6) : '#242424', 'color');
    const changeColor = element('input');
    changeColor.type = 'checkbox';
    textColor.addEventListener('input', () => { changeColor.checked = true });
    const toggleOptions = [
      ['bold', label('粗体', 'Bold')], ['italic', label('斜体', 'Italic')], ['strike', label('删除线', 'Strikethrough')],
    ] as const;
    const toggles = toggleOptions.map(([key, caption]) => {
      const control = element('select');
      control.setAttribute('aria-label', caption);
      const original = originalFont?.[key];
      control.append(new Option(label('保持', 'Keep'), ''), new Option(label('开启', 'On'), 'on'), new Option(label('关闭', 'Off'), 'off'));
      control.value = original === undefined ? '' : original ? 'on' : 'off';
      return { key, control, caption };
    });
    const underlineLabel = label('下划线', 'Underline');
    const underline = element('select');
    underline.setAttribute('aria-label', underlineLabel);
    underline.append(new Option(label('保持', 'Keep'), ''), new Option(label('无', 'None'), 'none'),
      new Option(label('单线', 'Single'), 'single'), new Option(label('双线', 'Double'), 'double'));
    underline.value = ['none','single','double'].includes(originalFont?.underline ?? '') ? originalFont?.underline??'' : '';
    function checkbox(value: HTMLInputElement, display: string) {
      const line = element('label', 'sheet-conditional-checkbox');
      line.append(value, element('span', '', display));
      return line;
    }
    const opField = field(label('比较方式', 'Comparison'), operator);
    const expressionField = field(label('公式或比较值', 'Formula or comparison value'), expression);
    const secondField = field(label('第二个比较值', 'Second comparison value'), second);
    const options = element('div', 'sheet-conditional-edit-options');
    options.append(checkbox(changeFill, label('应用填充', 'Apply fill')), fill,
      checkbox(changeColor, label('应用文字颜色', 'Apply text color')), textColor,
      checkbox(stop, label('为真则停止', 'Stop if true')));
    const fontOptions = element('div', 'sheet-conditional-font-options');
    fontOptions.append(...toggles.map(({ caption, control }) => field(caption, control)), field(underlineLabel, underline));
    function updateForm() {
      opField.hidden = type.value !== 'cellIs';
      expressionField.hidden = !['expression','cellIs'].includes(type.value);
      secondField.hidden = type.value !== 'cellIs' || !['between','notBetween'].includes(operator.value);
      options.hidden = ['dataBar', 'colorScale', 'iconSet'].includes(type.value);
      fontOptions.hidden = options.hidden;
    }
    type.addEventListener('change', updateForm);
    operator.addEventListener('change', updateForm);
    const submit = element('button', 'primary-button', app.tr('confirm'));
    submit.type = 'submit';
    const footer = element('div', 'sheet-conditional-actions');
    footer.append(button(app.tr('cancel'), () => editor.replaceChildren()), submit);
    form.append(field(label('应用范围', 'Applies to'), ranges), field(label('规则类型', 'Rule type'), type),
      opField, expressionField, secondField, options, fontOptions, footer);
    editor.replaceChildren(form);
    form.addEventListener('submit', event => {
      event.preventDefault();
      const addresses = ranges.value.trim().toUpperCase().split(/[\s,]+/u).filter(Boolean);
      const formulas = [expression, second].filter(control => !control.closest('label')?.hidden)
        .map(control => control.value.trim().replace(/^=/u, ''));
      if (!addresses.length || formulas.some(value => !value)) {
        status.textContent = label('请填写范围和公式。', 'Enter the range and formula.');
        return;
      }
      const editableType = newTypes.slice(0,4).some(role => role[0] === type.value);
      const format: Fields = {};
      if (!options.hidden) {
        if (changeFill.checked) format.fill = fill.value;
        if (changeColor.checked) format.color = textColor.value;
        for (const { key, control } of toggles) {
          if (control.value && (control.value === 'on') !== originalFont?.[key]) format[key] = control.value === 'on';
        }
        if (underline.value && underline.value !== originalFont?.underline) format.underline = underline.value;
      }
      run({ ...(rule&&editableRule(rule)), kind: 'sheet.setConditionalFormattingRule', sheetId, ...(rule && {ruleId: rule.id}),
        ranges: addresses, type: readRuleType(type.value), priority: rule?.priority ?? 1,
        ...optionalField('stopIfTrue',options.hidden ? rule?.stopIfTrue : stop.checked),
        ...(editableType ? { ...optionalField('operator',type.value === 'cellIs' ? readRuleOperator(operator.value) : undefined), formulas } : {}),
        ...(Object.keys(format).length ? { format } : {}),
      });
    });
    updateForm();
    ranges.focus();
    ranges.select();
  }
  refresh();
  const position = anchor.getBoundingClientRect();
  app.popups.open(new DOMRect(Math.max(8, innerWidth - 510), position.bottom, 0, 0), panel, true, false, 'bottom', () => preview(undefined));
  (rules.length ? edit : create).focus();
}
