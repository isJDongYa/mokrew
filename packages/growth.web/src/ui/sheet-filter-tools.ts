import { sheetColumn } from '@mokrew/document/sheet-layout';
import { button, element, icon, input } from './dom.js';
import type { Workbench } from './web.js';
import type { Fields } from './office-ribbon.js';

export type WorksheetFilterValue = { key: string; label: string; count: number; selected: boolean };
type WorksheetFilterMonth = { key:string; year:number; month:number; count:number; selected:boolean };
export type WorksheetFilterChoices = { colors?:{fill:string[];font:string[]};columnType?:'text'|'number'|'date'; choices:readonly WorksheetFilterValue[]; months?: readonly WorksheetFilterMonth[] };
type FilterEditing = {
  values(signal: AbortSignal): Promise<WorksheetFilterChoices>;
  dispatch(command: Fields): Promise<void>;
  sortAllowed: boolean;
  filterAllowed: boolean;
  tableId?: string;
};

type FilterCriteria = {
  kind: string; values?: string[]; blank?: boolean; conditions?: { operator: string; value?: string }[];
  dateGroups?: ({ year: number; grouping: string } & Partial<Record<'month' | 'day' | 'hour' | 'minute' | 'second',number>>)[];
  type?: string; value?: number; maximumValue?: number; valueIso?: string; maximumValueIso?: string; top?: boolean; percent?: boolean; filterValue?: number;
  iconSet?: string; iconId?: number; displayColor?: string; differentialFormatId?: number; cellColor?: boolean;
};
export type WorksheetAutoFilter = { reference?: string; columns: {
  columnId: number; hiddenButton?: boolean; showButton?: boolean; criteria?: FilterCriteria;
}[]; sortState?: WorksheetSortState };
export type WorksheetSortState = { reference:string;columnSort?:boolean;conditions:{reference:string;descending?:boolean}[] };

export function numericFilterCriteria(lower: string | undefined, upper: string | undefined): Fields {
  const min = lower?.trim() || undefined;
  const max = upper?.trim() || undefined;
  if ((!min && !max) || min !== undefined && !Number.isFinite(Number(min))
      || max !== undefined && !Number.isFinite(Number(max)) || min && max && Number(min) > Number(max)) {
    throw new RangeError('请输入有效的数值区间 / Enter a valid numeric range');
  }
  const conditions = [];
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
  const commit = async (next: Fields | null, color?: string) => edit?.dispatch({
    kind: 'sheet.setAutoFilterColumn', sheetId, reference: filter.reference, columnId, criteria: next,
    ...(edit.tableId ? {tableId:edit.tableId} : {}),
    ...(color ? { color } : {}),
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
    let months:readonly WorksheetFilterMonth[] = [];
    const byMonth = {
      icon:'calendar',label:label('按月份分组筛选','Filter by month'),disabled:true,
      run:()=>openMonths(app,control,label,months,choices.find(choice=>choice.key===''),commit),
    };
    const additional = [{
      icon: 'sliders-horizontal', label: label('按数值区间筛选','Filter numeric range'),
      run: () => app.form(anchor,[{
        id:'minimum',label:label('最小值（含）','Minimum, inclusive'),type:'number',step:'any',
        value:criteria?.conditions?.find(({operator}) => operator === 'greaterThanOrEqual')?.value,
      },{
        id:'maximum',label:label('最大值（含）','Maximum, inclusive'),type:'number',step:'any',
        value:criteria?.conditions?.find(({operator}) => operator === 'lessThanOrEqual')?.value,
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
    const panel = element('div','menu worksheet-filter-picker');
    panel.setAttribute('role','dialog');
    panel.setAttribute('aria-label',caption);
    panel.dataset.filterRange = filter.reference;
    const actions = element('div','worksheet-filter-actions');
    const sort = (order: 'ascending'|'descending') => app.act(async () => {
      app.popups.close();
      await edit.dispatch({ kind:'sheet.sortRange',sheetId,range:filter.reference,hasHeader:true,keys:[{ column:columnId+1,order }],
        ...(edit.tableId ? {tableId:edit.tableId} : {}) });
    });
    const ascending = button(label('升序','Ascending'),() => sort('ascending'),'arrow-up');
    const descending = button(label('降序','Descending'),() => sort('descending'),'arrow-down');
    ascending.disabled = descending.disabled = !edit.sortAllowed;
    const more = button(label('筛选条件','Filter conditions'),() => app.popups.menu(more,additional,{nested:true}),'sliders-horizontal');
    const clear = button(label('清除本列筛选','Clear this column filter'),() => app.act(async () => {
      app.popups.close();
      await commit(null);
    }),'filter-x');
    clear.disabled = !criteria || !edit.filterAllowed;
    more.disabled = !edit.filterAllowed;
    actions.append(ascending,descending,more,clear);
    if (description) {
      const current = element('p','worksheet-filter-current',description[1]);
      current.dataset.criteria = description[0];
      panel.append(actions,current);
    } else panel.append(actions);

    const search = input(label('搜索筛选值','Search filter values'),'','search');
    search.placeholder = label('搜索筛选值','Search filter values');
    const all = element('input');
    all.type = 'checkbox';
    const allRow = element('label','worksheet-filter-choice worksheet-filter-all');
    const allCaption = element('span','',label('全选','Select all'));
    allRow.append(all,allCaption);
    const list = element('div','worksheet-filter-choices');
    list.setAttribute('role','group');
    list.setAttribute('aria-label',label('按值筛选','Filter values'));
    const status = element('div','worksheet-filter-status',label('正在读取列值…','Loading column values…'));
    status.setAttribute('role','status');
    const apply = button(label('确定','Apply'),() => app.act(async () => {
      const state = [...selected];
      if (panel.isConnected) app.popups.close();
      if (!changed) return;
      await commit(state.length === choices.length ? null : {
        kind:'values',values:state.filter(Boolean),blank:selected.has(''),
      });
    }),undefined,'primary-button');
    const footer = element('div','actions');
    footer.append(button(label('取消','Cancel'),() => app.popups.close(),undefined,'flat-button'),apply);
    const operations=element('div','worksheet-filter-tools');
    const order=element('select');
    order.setAttribute('aria-label',label('候选排序','Sort choices'));
    order.append(new Option(label('原顺序','Source order'),''),new Option(label('名称升序','Name A to Z'),'name'),
      new Option(label('计数降序','Largest count first'),'count'),new Option(label('计数升序','Smallest count first'),'least'));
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
    operations.append(order,method);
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
    const palette=element('div','worksheet-filter-palette');
    const content=button(label('内容','Values'),()=>switchPalette(false));
    const color=button(label('颜色','Colors'),()=>switchPalette(true));
    const advanced=button(label('条件','Condition'),()=>{
      if(months.length)byMonth.run();
      else if(advanced.dataset.type==='number')additional[0]!.run();
      else app.form(anchor,[{
        id:'test',label:label('文本条件','Text condition'),options:[
          {value:'contains',label:label('包含','Contains')},{value:'begins',label:label('开头是','Begins with')},
          {value:'ends',label:label('结尾是','Ends with')},{value:'equals',label:label('等于','Equals')},
          {value:'excludes',label:label('不包含','Does not contain')}]
      },{id:'text',label:label('文本','Text')}],values=>{
        if(!values.text)throw new Error(label('请输入筛选文字。','Enter filter text.'));
        const term=values.text.replace(/[~*?]/gu,c=>'~'+c);
        const value=(values.test==='begins'||values.test==='equals'?'':'*')+term+
          (values.test==='ends'||values.test==='equals'?'':'*');
        return commit({kind:'custom',and:true,conditions:[{operator:values.test==='excludes'?'notEqual':'equal',value}]});
      });
    });
    color.disabled=advanced.disabled=true;
    function switchPalette(show:boolean){
      for(const node of [search,operations,allRow,list,status,apply])node.hidden=show;
      palette.hidden=!show;
      content.setAttribute('aria-pressed',String(!show));
      color.setAttribute('aria-pressed',String(show));
    }
    switchPalette(false);
    tabs.append(content,color,advanced);
    panel.append(tabs,search,operations,allRow,list,status,palette,footer);
    const lifetime = new AbortController();
    let choices: readonly WorksheetFilterValue[] = [];
    let matching: readonly WorksheetFilterValue[] = [];
    const selected = new Set<string>();
    let changed = false;
    let shown = 100;
    apply.disabled = all.disabled = search.disabled = true;
    const moreChoices = button(label('显示更多值','Show more values'),() => { shown += 100; render() },undefined,'flat-button');
    const display = (choice: WorksheetFilterValue) => choice.label || label('空白','Blanks');
    function updateAll(): void {
      const checked = matching.reduce((count,choice) => count+Number(selected.has(choice.key)),0);
      apply.disabled=!edit?.filterAllowed || !selected.size;
      apply.disabled=!selected.size || !edit?.filterAllowed;
      all.disabled = !matching.length || !edit?.filterAllowed;
      all.checked = matching.length > 0 && checked === matching.length;
      all.indeterminate = checked > 0 && checked !== matching.length;
    }
    function render(): void {
      updateAll();
      const total=choices.reduce((count,choice)=>count+choice.count,0);
      list.replaceChildren(...matching.slice(0,shown).map(choice => {
        const control = element('input');
        control.type = 'checkbox';
        control.checked = selected.has(choice.key);
        control.disabled = !edit?.filterAllowed;
        const row = element('label','worksheet-filter-choice');
        const caption = display(choice);
        const ratio=(100*choice.count/Math.max(1,total)).toFixed(1)+'%';
        row.title = caption;
        row.append(control,element('span','',caption),element('span','worksheet-filter-count',String(choice.count)));
        const only=button(label('仅选','Only')+' '+caption,()=>{
          changed=true;
          selected.clear();
          selected.add(choice.key);
          render();
        },undefined,'worksheet-filter-only');
        only.disabled=!edit?.filterAllowed;
        only.textContent=label('仅选','Only');
        row.append(element('small','muted',ratio),only);
        control.addEventListener('change',() => {
          changed = true;
          if (control.checked) selected.add(choice.key);
          else selected.delete(choice.key);
          updateAll();
        });
        return row;
      }));
      if (matching.length > shown) list.append(moreChoices);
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
      if (order.value) filtered.sort((a,b)=>order.value==='name'?display(a).localeCompare(display(b)):
        order.value==='least'?a.count-b.count:b.count-a.count);
      matching=filtered;
      allCaption.textContent = query ? label('全选匹配项','Select all matching values') : label('全选','Select all');
      shown = 100;
      list.scrollTop = 0;
      render();
    });
    app.popups.open(control,panel,true,false,'bottom',() => {
      lifetime.abort();
      control.setAttribute('aria-expanded','false');
    });
    control.setAttribute('aria-expanded','true');
    void edit.values(lifetime.signal).then(result => {
      if (lifetime.signal.aborted) return;
      choices = matching = result.choices;
      months = result.months ?? [];
      byMonth.disabled = !months.length || !edit.filterAllowed;
      advanced.disabled=!edit.filterAllowed;
      color.disabled=false;
      advanced.dataset.type=result.columnType;
      const name=months.length?label('日期筛选','Date filter'):result.columnType==='number'?
        label('数字筛选','Number filter'):label('文本筛选','Text filter');
      advanced.textContent=name;
      advanced.setAttribute('aria-label',name);
      for(const source of ['fill','font'] as const){
        const caption=source==='fill'?label('填充色','Cell fill'):label('字体色','Text color');
        const choices=result.colors?.[source]??[];
        const row=element('div','worksheet-filter-swatches');
        for(const rgb of choices) {
          const swatch=button(caption+' '+rgb,()=>app.act(async()=>{
            app.popups.close();
            await commit({kind:'color',cellColor:source==='fill'},rgb);
          }));
          swatch.disabled=!edit.filterAllowed;
          swatch.style.backgroundColor=rgb;
          swatch.title=rgb;
          swatch.textContent='';
          row.append(swatch);
        }
        palette.append(element('strong','',caption),row);
        if(choices.length<2)palette.append(element('small','muted',choices.length?
          label('本列仅有一种直接设置的颜色。','Only one direct color in this column.'):
          label('本列未直接设置颜色。','No direct colors in this column.')));
      }
      for (const choice of choices) if (choice.selected) selected.add(choice.key);
      search.disabled = false;
      apply.disabled = !edit.filterAllowed;
      render();
      if (panel.contains(document.activeElement)) search.focus({preventScroll:true});
    }).catch(error => {
      if (!lifetime.signal.aborted) status.textContent = error instanceof Error ? error.message : String(error);
    });
  }, glyph, 'worksheet-filter-button');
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
  blank:WorksheetFilterValue|undefined,commit:(criteria:Fields)=>Promise<void>): void {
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
    const dateGroups = months.flatMap(({year,month},index)=>checked[index]!.checked ? [{year,month,grouping:'month'}] : []);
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
}
