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
import { isObject, list, reader } from '@mokrew/contracts/response-checks';
import { optionalField, itemAt } from '@mokrew/contracts/field-values';
import type { SheetSelection } from './sheet-workbench.js';
import { button, element, input } from '@mokrew/workbench/ui/elements';
import { sheetFindConditions } from './sheet-find-conditions.js';
import { officeLabel } from '@mokrew/workbench/ui/values';
import type { Caption } from '@mokrew/workbench/ui/values';
import type { Fields } from '@mokrew/contracts/field-values';
import type { Workbench } from '@mokrew/growth.web/ui/web';

const readReplacementBatch = reader(list(isObject), 'replacement commands');

export type SheetFindHit = { sheet: string; name: string; ref: string; text: string; formula: boolean;
  replacement?: string; issue?: 'protected' | 'formula-syntax' | 'unsupported' | 'unchanged' | 'validation';
  detail?: string; command?: Fields };
type SheetSearch = {
  initial?: string;
  special:(mode:string,types:string[])=>void;
  switchMode:(replace:boolean,snapshot:SheetFindSnapshot)=>void;
  selection?: SheetSelection;
  search: (criteria: Fields) => Promise<{ revision: number; matches: SheetFindHit[]; truncated: boolean;wrapped?:boolean }>;
  locate: (sheet: string, cell: string) => void;
  write: (revision: number, commands: Fields[]) => Promise<boolean>;
};
export type SheetFindSnapshot = {
  replace:boolean; selection?:SheetSelection; query:string; replacement:string; mode:string; scope:string;
  order?:string; matchWidth?:boolean; replacementFormat?:string; matchCase:boolean; whole:boolean; format:boolean; sample:string; revision:number; matches:SheetFindHit[];
  truncated:boolean; selected?:SheetFindHit;
};
const issues: Record<NonNullable<SheetFindHit['issue']>, Caption> = {
  'protected': ['单元格受保护', 'Protected cell'],
  'formula-syntax': ['公式语法无效', 'Invalid formula syntax'],
  'unsupported': ['当前存储类型不可直接替换', 'This cell type cannot be replaced directly'],
  'unchanged': ['内容相同', 'Unchanged'],
  'validation': ['不符合数据验证规则', 'Value does not meet validation rules'],
};

export function openSheetFindReplace(app: Workbench, host: HTMLElement, replace: boolean, source: SheetSearch,
  restored?:SheetFindSnapshot) {
  const label = (caption: Caption) => officeLabel(app, caption);
  const title = label(replace ? ['查找和替换', 'Find and replace'] : ['工作表查找', 'Find in worksheet']);
  const dialog = element('dialog', 'sheet-find-dialog');
  dialog.setAttribute('aria-label',title);
  const header = element('header','sheet-find-title');
  header.append(element('strong','',title),button(label(['关闭','Close']),()=>dialog.close(),'x'));
  const form = element('form','sheet-find-form');
  const field = (caption: Caption, control: HTMLInputElement | HTMLSelectElement) => {
    const row = element('label','sheet-find-field');
    row.append(element('span','',label(caption)),control);
    return row;
  };
  const query = input(label(['查找内容','Find what']),source.initial ?? '', 'search');
  const replacement = input(label(['替换为','Replace with']));
  const pick = (title: Caption, pairs: readonly (readonly [string, Caption])[]) => {
    const select = element('select');
    select.setAttribute('aria-label', label(title));
    select.append(...pairs.map(([value,caption])=>new Option(label(caption),value)));
    return select;
  };
  const modes: readonly (readonly [string, Caption])[] = [
    ['value',['值','Values']], ['formula',['公式','Formulas']],
    ...(!replace ? [['annotation',['备注和批注','Notes and comments']] as const] : []),
  ];
  const mode = pick(['查找对象','Look in'],modes);
  const scope = pick(['范围','Within'],[
    ['workbook',['整个工作簿','Workbook']], ['sheet',['当前工作表','Current worksheet']], ['selection',['当前选区','Selection']],
  ]);
  if (!source.selection) {
    itemAt(scope.options, 1).disabled = true;
    itemAt(scope.options, 2).disabled = true;
  } else scope.value = 'sheet';
  const flags = element('div','sheet-find-flags');
  const flag = (caption: Caption) => {
    const control = input(label(caption),'','checkbox');
    flags.append(field(caption,control));
    return control;
  };
  const matchCase = flag(['区分大小写','Match case']);
  const whole = flag(['匹配整个单元格','Match entire cell']);
  const width=flag(['区分全角半角','Match width']);
  const order=pick(['搜索顺序','Search order'],[['rows',['按行','By rows']],['columns',['按列','By columns']]]);
  const format = flag(['匹配示例格式','Match cell format']);
  format.disabled = !source.selection;
  const sample = input(label(['示例单元格','Format sample cell']),source.selection?.cell ?? '');
  const sampleRow = field(['示例单元格','Sample cell'],sample);
  const sampleInfo=element('small','muted');
  const describe=()=>{sampleInfo.textContent=format.checked?label(['直接格式','Direct format'])+' · '+sample.value:label(['未设查找格式','No search format'])};
  sample.addEventListener('input',describe);
  const replacementFormat=pick(['替换格式','Replace format'],[
    ['', ['保留原格式','Keep formatting']],['bold',['加粗','Bold']],['italic',['倾斜','Italic']],
    ['underline',['单下划线','Single underline']],['0.00',['两位小数','Two decimals']],['0%',['百分比','Percent']],
  ]);
  sampleRow.hidden = true;
  sample.spellcheck = false;
  if (restored) {
    query.value=restored.query;
    replacement.value=restored.replacement;
    mode.value=restored.mode;
    scope.value=restored.scope;
    width.checked=Boolean(restored.matchWidth);
    order.value=restored.order??'rows';
    replacementFormat.value=restored.replacementFormat??'';
    matchCase.checked=restored.matchCase;
    whole.checked=restored.whole;
    format.checked=restored.format;
    sample.value=restored.sample;
    sampleRow.hidden=!format.checked;
  }
  describe();
  const status = element('output','sheet-find-status');
  status.setAttribute('aria-live','polite');
  const results = element('div','sheet-find-results');
  results.setAttribute('role','listbox');
  results.setAttribute('aria-label',label(['查找结果','Find results']));
  const footer = element('div','sheet-find-actions');
  const preview = button(label(replace ? ['预览替换','Preview replacements'] : ['查找全部','Find all']),
    () => app.act(refresh));
  const one = button(label(['替换所选','Replace selected']),()=>app.act(()=>write(false)));
  const all = button(label(['全部替换','Replace all']),()=>app.act(()=>write(true)));
  if (replace) footer.append(all,one);
  form.append(field(['查找','Find'],query));
  if (replace) form.append(field(['替换为','Replace with'],replacement));
  const tabs=element('div','sheet-find-actions');
  const settings=element('div','sheet-find-options');
  const {pane:go,focus}=sheetFindConditions(label,source.selection?.cell,source.special,()=>dialog.close());
  tabs.setAttribute('role','tablist');
  const selectPage=(special=false)=>{
    form.hidden=special;
    go.hidden=!special;
    for (const [index,tab] of Array.from(tabs.children).entries()) {
      tab.setAttribute('aria-selected',String(index===(special?2:replace?1:0)));
    }
  };
  const changeMode=(next:boolean)=>{
    if (next===replace) { selectPage();query.focus();return }
    const { selected: _selected, ...previous } = snapshot();
    source.switchMode(next,{...previous,replace:next,mode:mode.value==='annotation'?'value':mode.value,matches:[]});
  };
  function goToSpecial(){ selectPage(true);focus() }
  const condition=button(label(['定位条件','Go to special']),goToSpecial);
  condition.textContent=label(['定位','Go to']);
  tabs.append(button(label(['查找','Find']),()=>changeMode(false)),button(label(['替换','Replace']),()=>changeMode(true)),condition);
  for(const tab of tabs.children)tab.setAttribute('role','tab');
  tabs.addEventListener('keydown',event=>{
    if(!['ArrowLeft','ArrowRight'].includes(event.key))return;
    const index=Array.from(tabs.children).findIndex(tab=>tab===event.target);
    if(index<0)return;
    event.preventDefault();
    const next=tabs.children[(index+(event.key==='ArrowRight'?1:2))%3];
    if(next instanceof HTMLElement)next.focus();
  });
  selectPage();
  const expand=button(label(['选项','Options']),()=>{
    settings.hidden=!settings.hidden;
    expand.setAttribute('aria-expanded',String(!settings.hidden));
  });
  settings.hidden=!replace&&!restored;
  expand.setAttribute('aria-expanded',String(!settings.hidden));
  settings.append(field(['查找对象','Look in'],mode),field(['范围','Within'],scope),field(['搜索顺序','Search order'],order),flags,sampleInfo,sampleRow);
  if (replace) settings.append(field(['替换格式','Replace format'],replacementFormat));
  const previous=button(label(['上一个','Previous']),()=>app.act(()=>step(-1)));
  const next=button(label(['查找下一个','Find next']),()=>app.act(()=>step(1)),undefined,'primary-button');
  footer.append(preview,previous,next,button(label(['关闭','Close']),()=>dialog.close()));
  const actions=element('div','sheet-find-actions');
  actions.append(expand);
  form.append(actions,settings,footer,status,results);
  dialog.append(header,tabs,form,go);
  host.append(dialog);

  let pending = false;
  let generation = 0;
  let revision = restored?.revision ?? -1;
  let truncated = restored?.truncated ?? false;
  let current: SheetFindHit[] = restored?.matches ?? [];
  let selected = restored?.selected;
  function sync(): void {
    preview.disabled = pending || (!query.value && !format.checked);
    previous.disabled=next.disabled=preview.disabled;
    one.disabled = pending || !selected?.command;
    all.disabled = pending || truncated || !current.some(hit => hit.command)
      || current.some(hit => !hit.command && hit.issue !== 'unchanged');
  }
  function clear(): void {
    generation++;
    current = [];
    selected = undefined;
    truncated = false;
    status.textContent = '';
    delete status.dataset.sheetFindCount;
    delete status.dataset.sheetReplaceableCount;
    results.replaceChildren();
    sync();
  }
  function render(): void {
    results.replaceChildren(...current.map(hit => {
      const address = hit.name + '!' + hit.ref;
      const row = button(address,() => {
        selected = hit;
        source.locate(hit.sheet,hit.ref);
        for (const option of results.querySelectorAll('[aria-selected=true]')) option.setAttribute('aria-selected','false');
        row.setAttribute('aria-selected','true');
        sync();
      },undefined,'sheet-find-hit');
      row.dataset.sheetFindCell = hit.ref;
      row.dataset.sheetFindSheet = hit.sheet;
      row.setAttribute('role','option');
      row.setAttribute('aria-selected',String(selected===hit));
      const before = element('span','sheet-find-before',hit.text);
      before.title = hit.text;
      row.replaceChildren(element('strong','sheet-find-address',address),before);
      if (hit.replacement !== undefined) {
        const after = element('span','sheet-find-after',hit.replacement);
        after.title = hit.replacement;
        if (hit.command && replacementFormat.value) {
          after.title+=' · '+itemAt(replacementFormat.selectedOptions, 0).textContent;
          after.dataset.replacementFormat=replacementFormat.value;
          if (replacementFormat.value==='bold') after.style.fontWeight='700';
          if (replacementFormat.value==='italic') after.style.fontStyle='italic';
          if (replacementFormat.value==='underline') after.style.textDecoration='underline';
        }
        row.append(after);
      }
      if (hit.issue) row.append(element('small','sheet-find-issue',[label(issues[hit.issue]),hit.detail].filter(Boolean).join(' · ')));
      return row;
    }));
    const writable = current.filter(hit=>hit.command).length;
    status.textContent = current.length + ' ' + label(['项匹配','matches'])
      + (truncated ? ' · ' + label(['结果已截断，请缩小范围','Narrow the scope to see all matches']) : '')
      + (replace ? ' · ' + writable + ' ' + label(['项可替换','replaceable']) : '');
    status.dataset.sheetFindCount = String(current.length);
    status.dataset.sheetReplaceableCount = String(writable);
  }
  async function step(direction:number) {
    const cursor=selected?{sheet:selected.sheet,ref:selected.ref}:source.selection?
      {sheet:source.selection.sheet,ref:source.selection.cell}:undefined;
    await refresh({direction,...cursor});
  }
  async function refresh(seek?:Fields): Promise<void> {
    if (!dialog.open || pending || preview.disabled) return;
    clear();
    const tick = generation;
    const selection = source.selection;
    const criteria = {
      seek,
      query: query.value, queryMode: mode.value, order:order.value, matchWidth:width.checked, matchCase: matchCase.checked, wholeCell: whole.checked,
      ...(replace ? { replacement: replacement.value,replacementFormat:replacementFormat.value } : {}),
      ...(scope.value !== 'workbook' && selection ? { sheet: selection.sheet } : {}),
      ...(scope.value === 'selection' && selection ? { ranges: selection.ranges ?? [selection.range] } : {}),
      ...(format.checked && selection ? { formatSample: { sheet: selection.sheet, cell: sample.value } } : {}),
    };
    pending = true;
    sync();
    try {
      const found = await source.search(criteria);
      if (tick !== generation || !dialog.open) return;
      revision = found.revision;
      current = found.matches;
      truncated = found.truncated||Boolean(seek&&replace);
      render();
      if(seek&&current[0]){
        const first = results.children[0];
        if (first instanceof HTMLButtonElement) first.click();
        status.textContent=current[0].name+'!'+current[0].ref+(found.wrapped?' · '+label(['已循环','Wrapped']):'');
      }
    } finally { pending = false; sync() }
  }
  async function write(multiple: boolean): Promise<void> {
    if (pending || (multiple ? all.disabled : one.disabled)) return;
    const commands = (multiple ? current : selected ? [selected] : []).flatMap(hit=>
      hit.command?.kind==='document.batch'?readReplacementBatch(hit.command.commands):hit.command?[hit.command]:[]);
    if (!commands.length) return;
    pending = true;
    sync();
    let applied = false;
    try {
      applied = await source.write(revision,commands);
      if (applied) clear();
    } finally { pending = false; sync() }
    if (applied) await refresh();
  }
  form.addEventListener('input',() => {
    format.disabled = !source.selection || mode.value === 'annotation';
    if (format.disabled) format.checked = false;
    sampleRow.hidden = !format.checked;
    describe();
    clear();
  });
  form.addEventListener('submit',event=>{event.preventDefault();app.act(refresh)});
  dialog.addEventListener('keydown',event=>{
    if (event.key === 'Escape' && !event.isComposing) {
      event.preventDefault();
      event.stopPropagation();
      dialog.close();
    }
  });
  dialog.addEventListener('close',()=>dialog.remove(),{once:true});
  if (current.length) render();
  sync();
  dialog.show();
  query.focus();
  function snapshot():SheetFindSnapshot {
      return {replace,...optionalField('selection', source.selection),query:query.value,replacement:replacement.value,mode:mode.value,scope:scope.value,
        matchWidth:width.checked,order:order.value,replacementFormat:replacementFormat.value,matchCase:matchCase.checked,whole:whole.checked,format:format.checked,sample:sample.value,revision,matches:current,truncated,...optionalField('selected', selected)};
  }
  return {dialog,close:()=>dialog.close(),snapshot,goToSpecial};
}
