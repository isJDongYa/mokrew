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
import type { EditOf, SpreadsheetEdit } from './sheet-workbench.js';
import { optionalField, itemAt } from '@mokrew/contracts/field-values';
import { sheetColumn } from '@mokrew/document/sheet-layout';
import { button, element, icon, input, textButton } from '@mokrew/workbench/ui/elements';
import { filterConditions } from './sheet-filter-conditions.js';
import type { Workbench } from '@mokrew/growth.web/ui/web';

export type WorksheetFilterValue = { date?:{year:number;month:number;day:number}; key: string; label: string; count: number; selected: boolean };
type WorksheetFilterMonth = { key:string; year:number; month:number; count:number; selected:boolean };
export type WorksheetFilterChoices = { header?:string; dateSystem?:'1900'|'1904'|'strict1900'; colors?:{fill:string[];font:string[]};columnType?:'text'|'number'|'date'; choices:readonly WorksheetFilterValue[]; months?: readonly WorksheetFilterMonth[] };
type FilterEditing = {
  values(signal: AbortSignal): Promise<WorksheetFilterChoices>;
  dispatch(command: SpreadsheetEdit): Promise<void>;
  sortAllowed: boolean;
  filterAllowed: boolean;
  tableId?: string;
};

export type FilterCriteria = {
  kind: string; and?: boolean; values?: string[]; blank?: boolean; conditions?: { operator: string; value?: string }[];
  dateGroups?: ({ year: number; grouping: string } & Partial<Record<'month' | 'day' | 'hour' | 'minute' | 'second',number>>)[];
  type?: string; value?: number; maximumValue?: number; valueIso?: string; maximumValueIso?: string; top?: boolean; percent?: boolean; filterValue?: number;
  iconSet?: string; iconId?: number; displayColor?: string; differentialFormatId?: number; cellColor?: boolean;
};
export type WorksheetAutoFilter = { reference?: string; columns: {
  columnId: number; hiddenButton?: boolean; showButton?: boolean; criteria?: FilterCriteria;
}[]; sortState?: WorksheetSortState };
export type WorksheetSortState = { reference:string;columnSort?:boolean;conditions:{reference:string;descending?:boolean}[] };

export function numericFilterCriteria(lower: string | undefined, upper: string | undefined): {kind:'custom';and:true;conditions:{operator:'greaterThanOrEqual'|'lessThanOrEqual';value:string}[]} {
  const min = lower?.trim() || undefined;
  const max = upper?.trim() || undefined;
  if ((!min && !max) || min !== undefined && !Number.isFinite(Number(min))
      || max !== undefined && !Number.isFinite(Number(max)) || min && max && Number(min) > Number(max)) {
    throw new RangeError('请输入有效的数值区间 / Enter a valid numeric range');
  }
  const conditions: ReturnType<typeof numericFilterCriteria>['conditions'] = [];
  if (min) conditions.push({ operator: 'greaterThanOrEqual', value: min });
  if (max) conditions.push({ operator: 'lessThanOrEqual', value: max });
  return { kind: 'custom', and: true, conditions };
}

export function worksheetFilterControl(app: Workbench, sheetId: string, filter: WorksheetAutoFilter, column: number,
  columnId: number, edit?: FilterEditing, order?: 'ascending'|'descending'): HTMLElement | undefined {
  const current = filter.columns.find(item => item.columnId === columnId);
  if (current?.hiddenButton || current?.showButton === false || !filter.reference) return;
  const criteria = current?.criteria;
  const label = (zh: string, en: string) => app.language.startsWith('zh') ? zh : en;
  const letter = sheetColumn(column);
  const caption = label(`筛选 ${letter} 列`, `Filter column ${letter}`);
  const glyph = order ? order==='ascending' ? 'arrow-up' : 'arrow-down' : criteria ? 'filter' : 'chevron-down';
  const description = filterDescription(criteria,label);
  const sorting = order && (order==='ascending' ? label('升序','Ascending') : label('降序','Descending'));
  if (!edit && !description) {
    const indicator = icon(glyph);
    indicator.classList.add('worksheet-filter-indicator');
    indicator.title = [caption,sorting].filter(Boolean).join(' · ');
    return indicator;
  }
  const commit = async (next: EditOf<'sheet.setAutoFilterColumn'>['criteria'], color?: string) => edit?.dispatch({
    kind: 'sheet.setAutoFilterColumn', sheetId, ...optionalField('reference', filter.reference), columnId, criteria: next,
    ...(edit.tableId ? {tableId:edit.tableId} : {}),
    ...(color ? { color } : {}),
    ...(next===null ? {clearFilteredRows:true} : {}),
  });
  function inspect() {
    if (!description) return;
    const panel = element('div','menu worksheet-filter-details');
    panel.setAttribute('role','dialog');
    panel.setAttribute('aria-label',caption);
    panel.dataset.criteria = description[0];
    panel.append(element('strong','',caption),element('span','',description[1]));
    app.popups.open(control,panel,true,false,'bottom',()=>control.setAttribute('aria-expanded','false'));
    control.setAttribute('aria-expanded','true');
  }
  const control = button(caption, () => {
    if (!edit) { inspect(); return }
    const anchor = control.getBoundingClientRect();
    let model:WorksheetFilterChoices={choices:[]};
    let months:readonly WorksheetFilterMonth[] = [];
    const byMonth = {
      icon:'calendar',label:label('按月份分组筛选','Filter by month'),disabled:true,
      run:()=>openMonths(app,control,label,months,choices.find(choice=>choice.key===''),commit),
    };
    const additional = [{
      icon: 'sliders-horizontal', label: label('按数值区间筛选','Filter numeric range'),
      run: () => app.form(anchor,[{
        id:'minimum',label:label('最小值（含）','Minimum, inclusive'),type:'number',step:'any',
        ...optionalField('value', criteria?.conditions?.find(({operator}) => operator === 'greaterThanOrEqual')?.value),
      },{
        id:'maximum',label:label('最大值（含）','Maximum, inclusive'),type:'number',step:'any',
        ...optionalField('value', criteria?.conditions?.find(({operator}) => operator === 'lessThanOrEqual')?.value),
      }],values => commit(numericFilterCriteria(values.minimum,values.maximum))),
    },{
      icon:'paint-bucket',label:label('按颜色筛选','Filter by color'),
      run:() => app.form(anchor,[{
        id:'color',label:label('颜色','Color'),type:'color',value:criteria?.displayColor ?? '#ffff00',
      },{
        id:'source',label:label('颜色类型','Color type'),value:criteria?.cellColor === false ? 'font' : 'fill',
        options:[{value:'fill',label:label('填充色','Cell fill')},{value:'font',label:label('字体色','Font color')}],
      }],values => commit({kind:'color',cellColor:values.source==='fill'},values.color)),
    },byMonth];
    const panel = element('div','menu worksheet-filter-picker worksheet-filter-values');
    panel.setAttribute('role','dialog');
    panel.setAttribute('aria-label',caption);
    panel.dataset.filterRange = filter.reference;
    const actions = element('div','worksheet-filter-actions');
    const sort = (order: 'ascending'|'descending',paint?:{sortBy:'cellColor'|'fontColor';color:string}) => app.act(async () => {
      app.popups.close();
      if(!filter.reference)return;
      await edit.dispatch({ kind:'sheet.sortRange',sheetId,range:filter.reference,hasHeader:true,keys:[{ column:columnId+1,order,...paint }],
        ...(edit.tableId ? {tableId:edit.tableId} : {}) });
    });
    const ascending = textButton(label('升序','Ascending'),() => sort('ascending'),'arrow-up');
    const descending = textButton(label('降序','Descending'),() => sort('descending'),'arrow-down');
    const colorOrder=textButton(label('颜色排序','Sort by color'),()=>switchPalette('sort'),'paint-bucket');
    colorOrder.disabled=true;
    ascending.disabled = descending.disabled = !edit.sortAllowed;
    const more = button(label('筛选条件','Filter conditions'),() => app.popups.menu(more,additional,{nested:true}),'sliders-horizontal');
    const clear = textButton(label('清除筛选','Clear filter'),() => app.act(async () => {
      app.popups.close();
      await commit(null);
    }),'filter-x');
    clear.disabled = !criteria || !edit.filterAllowed;
    more.disabled = !edit.filterAllowed;
    actions.append(ascending,descending,colorOrder);
    panel.append(actions);
    if(description)clear.title=description[1];

    const search = input(label('搜索筛选值','Search filter values'),'','search');
    search.placeholder = label('搜索包含任一关键词，空格分隔','Search for any word');
    const all = element('input');
    all.type = 'checkbox';
    const allRow = element('label','worksheet-filter-choice worksheet-filter-all');
    const allCaption = element('span','',label('全选','Select all'));
    allRow.append(all,allCaption);
    const list = element('div','worksheet-filter-choices');
    list.setAttribute('role','group');
    list.setAttribute('aria-label',label('按值筛选','Filter values'));
    const addRow=element('label','worksheet-filter-choice worksheet-filter-add');
    const add=element('input');
    add.type='checkbox';
    addRow.append(add,label('将当前所选内容添加到筛选器','Add current selection to filter'));
    addRow.hidden=true;
    const status = element('div','worksheet-filter-status',label('正在读取列值…','Loading column values…'));
    status.setAttribute('role','status');
    let pendingColor=criteria?.kind==='color'&&criteria.displayColor?
      {fill:criteria.cellColor!==false,rgb:criteria.displayColor}:undefined;
    const apply = button(label('确定','Apply'),() => app.act(async () => {
      if(values.hidden){
        if(!pendingColor||!edit.filterAllowed)return;
        app.popups.close();
        await commit({kind:'color',cellColor:pendingColor.fill},pendingColor.rgb);
        return;
      }
      const state = selectedValues();
      if (panel.isConnected) app.popups.close();
      if (!changed&&!search.value.trim()) return;
      await commit(state.length === choices.length ? null : {
        kind:'values',dateGroups:[],values:state.filter(Boolean),blank:state.includes(''),
      });
    }),undefined,'primary-button');
    const footer = element('div','actions');
    const download=textButton(label('导出','Export'),()=>app.popups.menu(download,[
      {label:label('导出已选值和计数','Export selected values and counts'),run:()=>exportChoices(
        choices.filter(choice=>selected.has(choice.key)),display,label),disabled:!selected.size},
      {label:label('导出全部值和计数','Export all values and counts'),run:()=>exportChoices(choices,display,label)},
    ],{nested:true}),'file-output');
    download.append(icon('chevron-down'));
    download.disabled=true;
    footer.append(download,button(label('取消','Cancel'),() => app.popups.close(true),undefined,'flat-button'),apply);
    const operations=element('div','worksheet-filter-tools');
    const order=element('select');
    order.setAttribute('aria-label',label('候选排序','Sort choices'));
    order.append(new Option(label('名称 ↑','Name ↑'),'name'),new Option(label('名称 ↓','Name ↓'),'reverse'),
      new Option(label('计数 ↓','Count ↓'),'count'),new Option(label('计数 ↑','Count ↑'),'least'));
    const byCount=button(label('计数 ↓','Count ↓'),()=>{
      order.value=order.value==='count'?'least':'count';
      order.dispatchEvent(new Event('change'));
    });
    const method=element('select');
    method.setAttribute('aria-label',label('多词查找','Multi-word search'));
    method.append(new Option(label('包含整句','Phrase'),'phrase'),new Option(label('包含任一词','Any word'),'any'),new Option(label('包含所有词','Every word'),'every'));
    const setMatches=(fn:(choice:WorksheetFilterValue)=>boolean)=>{
      changed=true;
      for (const choice of matching) {
        if (fn(choice)) selected.add(choice.key);
        else selected.delete(choice.key);
      }
      render();
    };
    method.value='any';
    const lookup=element('div','worksheet-filter-search');
    const selector=element('label','worksheet-filter-method');
    selector.append(icon('search'),icon('chevron-down'),method);
    lookup.append(selector,search,order,byCount,more);
    const bulk=element('div','worksheet-filter-bulk');
    bulk.append(allRow,operations);
    for (const [caption,fn] of [
      [label('反选','Invert'),(item:WorksheetFilterValue)=>!selected.has(item.key)],
      [label('重复项','Duplicates'),(item:WorksheetFilterValue)=>item.count>1],
      [label('唯一项','Unique'),(item:WorksheetFilterValue)=>item.count===1],
    ] as const) {
      const option=button(caption,()=>setMatches(fn));
      option.disabled=!edit.filterAllowed;
      operations.append(option);
    }
    const tabs=element('div','worksheet-filter-tabs');
    const values=element('div','worksheet-filter-values-body');
    const palette=element('div','worksheet-filter-palette');
    const content=button(label('按内容','Values'),()=>switchPalette('values'));
    const color=button(label('按颜色','Colors'),()=>switchPalette('color'));
    const advanced=textButton(label('条件','Condition'),()=>{
      app.popups.menu(advanced,filterConditions({
        app,anchor:control,label,model,...optionalField('criteria', criteria),column:model.header||letter,commit,
      }),{nested:true,restoreFocus:advanced});
    },'filter');
    advanced.setAttribute('aria-haspopup','menu');
    more.setAttribute('aria-haspopup','menu');
    color.disabled=advanced.disabled=true;
    function switchPalette(mode:'values'|'color'|'sort'){
      const sorting=mode==='sort';
      apply.hidden=sorting;
      apply.disabled=!edit?.filterAllowed || (mode==='values'?!selected.size:!pendingColor);
      values.hidden=mode!=='values';
      palette.hidden=!values.hidden;
      for(const [tab,key] of [[content,'values'],[color,'color'],[colorOrder,'sort']] as const)
        tab.setAttribute('aria-pressed',String(key===mode));
      if(mode==='values')return;
      palette.replaceChildren();
      const direction=element('select');
      if(sorting){
        direction.setAttribute('aria-label',label('颜色位置','Color position'));
        direction.append(new Option(label('将所选颜色置于顶端','On top'),'ascending'),
          new Option(label('将所选颜色置于底端','On bottom'),'descending'));
        palette.append(direction);
      }
      for(const source of ['fill','font'] as const){
        const fill=source==='fill';
        const title=sorting?fill?label('按单元格背景颜色排序','Sort by cell color'):label('按文字颜色排序','Sort by font color'):
          fill?label('按单元格背景颜色筛选','Filter by cell color'):label('按文字颜色筛选','Filter by font color');
        const colors=model.colors?.[source]??[];
        const row=element('div','worksheet-filter-swatches');
        palette.append(element('strong','',title),row);
        for(const rgb of colors){
          const caption=(fill?label('填充色','Cell fill'):label('字体色','Text color'))+' '+rgb;
          const swatch=button(caption,()=>{
            if(sorting)sort(direction.value==='descending'?'descending':'ascending',{sortBy:fill?'cellColor':'fontColor',color:rgb});
            else {
              pendingColor={fill,rgb};
              apply.disabled=false;
              for(const node of palette.querySelectorAll('button'))node.setAttribute('aria-pressed',String(node===swatch));
            }
          });
          swatch.disabled=sorting?!edit?.sortAllowed:!edit?.filterAllowed;
          swatch.title=caption;
          swatch.textContent=fill?'':'A';
          swatch.dataset.source=source;
          swatch.setAttribute('aria-pressed',String(!sorting&&pendingColor?.fill===fill&&pendingColor.rgb===rgb));
          if(fill)swatch.style.backgroundColor=rgb;
          else swatch.style.color=rgb;
          row.append(swatch);
        }
        if(!colors.length)row.append(element('small','muted',label('本列无可用颜色','No colors in this column')));
      }
    }
    tabs.append(content,color,advanced,clear);
    values.append(lookup,bulk,addRow,list,status);
    panel.append(tabs,values,palette,footer);
    const lifetime = new AbortController();
    let choices: readonly WorksheetFilterValue[] = [];
    let matching: readonly WorksheetFilterValue[] = [];
    const selected = new Set<string>();
    const expanded = new Set<string>();
    function selectedValues(){
      if(!search.value.trim())return [...selected];
      const keys=new Set(matching.filter(c=>selected.has(c.key)).map(c=>c.key));
      if(add.checked&&criteria)for(const c of choices)if(c.selected)keys.add(c.key);
      return [...keys];
    }
    let changed = false;
    let shown = 100;
    switchPalette('values');
    apply.disabled = all.disabled = search.disabled = true;
    const moreChoices = button(label('显示更多值','Show more values'),() => { shown += 100; render() },undefined,'flat-button');
    const display = (choice: WorksheetFilterValue) => choice.label || label('空白','Blanks');
    function updateAll(): void {
      const checked = matching.reduce((count,choice) => count+Number(selected.has(choice.key)),0);
      apply.disabled=!checked || !edit?.filterAllowed;
      all.disabled = !matching.length || !edit?.filterAllowed;
      all.checked = matching.length > 0 && checked === matching.length;
      all.indeterminate = checked > 0 && checked !== matching.length;
    }
    function render(): void {
      updateAll();
      const total=choices.reduce((count,choice)=>count+choice.count,0);
      const searching=Boolean(search.value.trim());
      allCaption.textContent=(searching?label('全选匹配项','All matches'):label('全选','Select all'))+' ('+total+')';
      const grouped=months.length&&!searching;
      const rows=grouped?dateRows(matching,expanded,label,order.value):
        matching.slice(0,shown+1).map((item):FilterRow=>({items:[item]}));
      list.replaceChildren(...rows.slice(0,shown).map(({items,group,caption:heading}) => {
        const first=itemAt(items, 0);
        const count=items.reduce((n,item)=>n+item.count,0);
        const checked=items.reduce((n,item)=>n+Number(selected.has(item.key)),0);
        const box=element('input');
        box.type='checkbox';
        box.checked=checked===items.length;
        box.indeterminate=checked>0&&checked<items.length;
        box.disabled=!edit?.filterAllowed;
        const row=element('label','worksheet-filter-choice');
        const caption=heading??display(first);
        const ratio=(100*count/Math.max(1,total)).toFixed(1)+'%';
        const key=group?group.key:caption;
        row.title=key;
        if(group){
          row.dataset.group=key;
          row.style.paddingInlineStart=5+group.depth*16+'px';
          if(group.depth<2){
            const opened=expanded.has(key);
            const toggle=button(label(opened?'收起 ':'展开 ',opened?'Collapse ':'Expand ')+key,()=>{
              if(opened)expanded.delete(key);else expanded.add(key);
              render();
              list.querySelector<HTMLButtonElement>('[data-group="'+key+'"] button')?.focus({preventScroll:true});
            },opened?'chevron-down':'chevron-right','worksheet-filter-expand');
            toggle.setAttribute('aria-expanded',String(opened));
            row.append(toggle);
          }else row.style.paddingInlineStart='55px';
        }
        row.append(box,element('span','',caption),element('span','worksheet-filter-count',String(count)));
        const only=button(label('仅选','Only')+' '+key,()=>{
          changed=true;
          selected.clear();
          for(const item of items)selected.add(item.key);
          render();
        },undefined,'worksheet-filter-only');
        only.textContent=label('仅选','Only');
        const quick=button(label('仅筛选此项','Filter only')+' '+key,()=>app.act(async()=>{
          app.popups.close();
          const dateGroups=group?[group.criterion]:undefined;
          await commit({kind:'values',blank:!group&&!first.key,values:group||!first.key?[]:[first.key],
            dateGroups:dateGroups??[],...(dateGroups?{calendarType:'gregorian'}:{})});
        }),undefined,'worksheet-filter-only');
        quick.textContent=label('仅筛选此项','Filter only');
        quick.disabled=only.disabled=!edit?.filterAllowed;
        row.append(element('small','muted',ratio),only,quick);
        box.addEventListener('change',() => {
          changed=true;
          for(const item of items) {
            if(box.checked)selected.add(item.key);
            else selected.delete(item.key);
          }
          if(group)render();else updateAll();
        });
        return row;
      }));
      if(rows.length>shown)list.append(moreChoices);
      status.textContent = matching.length ? '' : label('没有匹配值','No matching values');
    }
    all.addEventListener('change', () => {
      changed = true;
      for (const choice of matching) {
        if (all.checked) selected.add(choice.key);
        else selected.delete(choice.key);
      }
      render();
    });
    order.onchange=method.onchange=()=>search.dispatchEvent(new Event('input'));
    search.addEventListener('input', () => {
      const query = search.value.trim().toLocaleLowerCase('und');
      const words=method.value==='phrase'?[query]:query.split(/\s+/u);
      const filtered=choices.filter(choice=>{
        const text=(display(choice)+' '+choice.key).toLocaleLowerCase('und');
        return method.value==='any'?words.some(word=>text.includes(word)):words.every(word=>text.includes(word));
      });
      const collator=new Intl.Collator(app.language,{numeric:true,sensitivity:'base'});
      filtered.sort((a,b)=>{
        if(order.value==='count'||order.value==='least')return order.value==='count'?b.count-a.count:a.count-b.count;
        if(!a.key||!b.key)return Number(!a.key)-Number(!b.key);
        const diff=model.columnType==='number'&&Number.isFinite(Number(a.key))&&Number.isFinite(Number(b.key))?
          Number(a.key)-Number(b.key):collator.compare(display(a),display(b));
        return order.value==='reverse'?-diff:diff;
      });
      matching=filtered;
      addRow.hidden=!query;
      add.disabled=!edit.filterAllowed;
      if(!query)add.checked=false;
      if(!changed){
        selected.clear();
        for(const choice of choices)if(choice.selected)selected.add(choice.key);
        if(query)for(const choice of filtered)selected.add(choice.key);
      }
      byCount.setAttribute('aria-pressed',String(order.value==='count'||order.value==='least'));
      byCount.textContent=order.value==='least'?label('计数 ↑','Count ↑'):label('计数 ↓','Count ↓');
      selector.title=method.selectedOptions[0]?.textContent??'';
      search.placeholder=method.value==='any'?label('搜任一关键词，空格分隔','Any word'):
        method.value==='every'?label('搜包含所有关键词，空格分隔','All words'):label('搜包含完整短语','Search for a phrase');
      shown = 100;
      list.scrollTop = 0;
      render();
    });
    search.addEventListener('keydown',event=>{
      if(event.key!=='Enter'||event.isComposing||!edit.filterAllowed||!matching.length)return;
      event.preventDefault();
      event.stopPropagation();
      apply.click();
    });
    app.popups.open(control,panel,true,false,'bottom',() => {
      lifetime.abort();
      control.setAttribute('aria-expanded','false');
    });
    control.setAttribute('aria-expanded','true');
    void edit.values(lifetime.signal).then(result => {
      if (lifetime.signal.aborted) return;
      model=result;
      choices=result.choices;
      months=result.months??[];
      byMonth.disabled=!months.length||!edit.filterAllowed;
      advanced.disabled=!edit.filterAllowed;
      color.disabled=false;
      colorOrder.disabled=!edit.sortAllowed;
      download.disabled=!choices.length;
      advanced.dataset.type=result.columnType;
      const name=result.columnType==='date'?label('日期筛选','Date filter'):result.columnType==='number'?
        label('数字筛选','Number filter'):label('文本筛选','Text filter');
      advanced.replaceChildren(icon('filter'),name);
      advanced.setAttribute('aria-label',name);
      if(result.columnType==='number'){
        const integer=button(label('筛选整数','Integers'),()=>setMatches(item=>Boolean(item.key)&&Number.isInteger(Number(item.key))));
        integer.disabled=!edit.filterAllowed;
        operations.append(integer);
      }
      for (const choice of choices) if (choice.selected) selected.add(choice.key);
      search.disabled = false;
      search.dispatchEvent(new Event('input'));
      if (panel.contains(document.activeElement)) search.focus({preventScroll:true});
    }).catch((error: unknown) => {
      if (!lifetime.signal.aborted) status.textContent = error instanceof Error ? error.message : String(error);
    });
  }, glyph, 'worksheet-filter-button');
  control.disabled=!!edit&&!edit.filterAllowed;
  control.setAttribute('aria-haspopup', 'dialog');
  control.setAttribute('aria-expanded','false');
  control.dataset.filtered = String(Boolean(criteria));
  if (order) control.dataset.sorted = order;
  if (sorting || description) control.setAttribute('aria-description',[sorting,description?.[1]].filter(Boolean).join(' · '));
  control.addEventListener('pointerdown', event => event.stopPropagation());
  control.addEventListener('click', event => event.stopPropagation());
  return control;
}

function openMonths(app:Workbench,anchor:HTMLElement,local:(zh:string,en:string)=>string,months:readonly WorksheetFilterMonth[],
  blank:WorksheetFilterValue|undefined,commit:(criteria:EditOf<'sheet.setAutoFilterColumn'>['criteria'])=>Promise<void>): void {
  if (!months.length) return;
  const panel = element('div','menu worksheet-filter-picker worksheet-filter-months');
  const title = local('按月份分组筛选','Filter by month');
  panel.setAttribute('role','dialog');
  panel.setAttribute('aria-label',title);
  const list = element('div','worksheet-filter-choices');
  list.setAttribute('role','group');
  list.setAttribute('aria-label',local('月份','Months'));
  const choice = (key:string,value:string,count:number,checked:boolean) => {
    const box = element('input');
    box.type = 'checkbox';
    box.checked = checked;
    const row = element('label','worksheet-filter-choice');
    row.dataset.dateGroup = key;
    row.append(box,element('span','',value),element('span','worksheet-filter-count',String(count)));
    list.append(row);
    box.addEventListener('change',()=>{ apply.disabled = false });
    return box;
  };
  const apply = button(local('确定','Apply'),()=>app.act(async()=>{
    const dateGroups = months.flatMap(({year,month},index)=>itemAt(checked, index).checked ? [{year,month,grouping:'month' as const}] : []);
    app.popups.close();
    await commit({kind:'values',values:[],dateGroups,blank:blankChoice?.checked===true,calendarType:'gregorian'});
  }),undefined,'primary-button');
  apply.disabled = true;
  const checked = months.map(month=>choice(month.key,month.key,month.count,month.selected));
  const blankChoice = blank && choice('',local('空白','Blanks'),blank.count,blank.selected);
  const actions = element('div','actions');
  actions.append(button(local('取消','Cancel'),()=>app.popups.close(true),undefined,'flat-button'),apply);
  panel.append(list,actions);
  app.popups.open(anchor,panel);
}

function filterDescription(criteria: FilterCriteria | undefined, local: (zh:string,en:string)=>string): [string,string] | undefined {
  if (!criteria) return;
  if (criteria.kind === 'values' && criteria.dateGroups?.length) {
    const groups = criteria.dateGroups.map(date => {
      const part = (value:number | undefined) => String(value).padStart(2,'0');
      const ymd = [date.year, ...[date.month,date.day].filter(item => item !== undefined).map(part)].join('-');
      const time = [date.hour,date.minute,date.second].filter(item => item !== undefined).map(part).join(':');
      return [ymd,time].filter(Boolean).join(' ');
    });
    return ['date',local('日期分组 ','Date group ') + groups.join(' / ')];
  }
  if (criteria.kind === 'color') return ['color',(criteria.cellColor === false ? local('字体色 ','Font color ') : local('填充色 ','Cell fill '))
    + (criteria.displayColor ?? (criteria.differentialFormatId === undefined ? local('无颜色','No color') : 'DXF ' + criteria.differentialFormatId))];
  if (criteria.kind === 'icon') return ['icon',local('图标集 ','Icon set ') + criteria.iconSet
    + (criteria.iconId === undefined ? '' : ' · ' + local('第 ','Index ') + (criteria.iconId+1))];
  if (criteria.kind === 'top10') return ['rank',(criteria.top ? local('前 ','Top ') : local('后 ','Bottom ')) + criteria.value
    + (criteria.percent ? '%' : local(' 项',' items')) + (criteria.filterValue === undefined ? '' : ' · '+ local('界值 ','Cutoff ')+criteria.filterValue)];
  if (criteria.kind === 'dynamic') return ['dynamic',local('动态时段 ','Dynamic period ') + criteria.type
    + ([criteria.valueIso ?? criteria.value,criteria.maximumValueIso ?? criteria.maximumValue].filter(value => value !== undefined).map(value => ' · ' + value).join(''))];
  return undefined;
}

// Export only the locally projected labels and counts. Never promote a cell
// label to a formula when the CSV is opened in a spreadsheet application.
function exportChoices(choices:readonly WorksheetFilterValue[],display:(item:WorksheetFilterValue)=>string,
  t:(zh:string,en:string)=>string){
  const quote=(value:string)=>{
    const safe=/^[\s\uFEFF]*[=+\-@]|^[\t\r\n]/u.test(value)?"'"+value:value;
    return '"'+safe.replaceAll('"','""')+'"';
  };
  const csv=[t('名称,计数','Value,Count'),...choices.map(choice=>quote(display(choice))+','+choice.count)];
  const url=URL.createObjectURL(new Blob(['\uFEFF'+csv.join('\r\n')+'\r\n'],{type:'text/csv;charset=utf-8'}));
  const link=element('a');
  link.href=url;
  link.download=t('筛选值与计数.csv','filter-values.csv');
  link.click();
  setTimeout(()=>URL.revokeObjectURL(url),30000);
}

type FilterRow={items:WorksheetFilterValue[];caption?:string;group?:{
  key:string;depth:number;criterion:{year:number;month?:number;day?:number;grouping:'year'|'month'|'day'}
}};

// A row can store a serial date or an ISO date. The AST supplies the
// calendar parts, including the workbook's date system and 1900 leap day.
function dateRows(items:readonly WorksheetFilterValue[],expanded:Set<string>,t:(zh:string,en:string)=>string,
  order:string):FilterRow[] {
  const rows:FilterRow[]=[];
  const dated:WorksheetFilterValue[]=[],other:WorksheetFilterValue[]=[];
  for(const item of items){
    if(item.date)dated.push(item);
    else if(!item.key)rows.push({items:[item]});
    else other.push(item);
  }
  function collect(items:WorksheetFilterValue[],depth:number,prefix:string){
    const grouping=itemAt((['year','month','day'] as const), depth);
    const groups=new Map<number,{values:WorksheetFilterValue[];count:number}>();
    for(const item of items){
      if(!item.date)continue;
      const key=item.date[grouping];
      const part=groups.get(key)??{values:[],count:0};
      part.values.push(item);
      part.count+=item.count;
      groups.set(key,part);
    }
    const sorted=[...groups.entries()].sort(([a,x],[b,y])=>order==='count'?y.count-x.count:
      order==='least'?x.count-y.count:((order==='reverse')!==(depth===0)?-1:1)*(a-b));
    for(const [part,{values}] of sorted){
      const date=itemAt(values,0).date;
        if(!date)continue;
        const {year,month,day}=date;
      const key=prefix+String(part).padStart(depth?2:4,'0');
      const caption=String(part)+t(itemAt(['年','月','日'], depth),'');
      const criterion={grouping,year,...(depth?{month}:{}),...(depth===2?{day}:{})};
      rows.push({items:values,caption,group:{key,depth,criterion}});
      if(depth<2&&expanded.has(key))collect(values,depth+1,key+'-');
    }
  }
  collect(dated,0,'');
  for(const item of other)rows.push({items:[item]});
  return rows;
}
