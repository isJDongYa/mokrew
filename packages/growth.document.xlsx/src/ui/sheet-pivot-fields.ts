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
import { itemAt } from '@mokrew/contracts/field-values';
import type { SpreadsheetEdit, SheetSelection } from './sheet-workbench.js';
import { booleanFields, isNumberList, isSheetRecord, isStringList, nullableNumber, numericFields, recordsOf, textFields } from './sheet-inputs.js';
import { sheetRange } from '@mokrew/document/sheet-layout';
import { button, element, field, input, textButton } from '@mokrew/workbench/ui/elements';
import { officeLabel, type Caption } from '@mokrew/workbench/ui/values';
import type { Workbench } from '@mokrew/growth.web/ui/web';
import {mountQueryPivot,queryReport} from './sheet-query-pivot.js';

type Fields=Record<string,unknown>;
const axisNames=['row','column','value','filter'] as const;
type Axis=typeof axisNames[number];
type Options={rowSort:string;columnSort:string;layout:string;style?:Record<string,boolean|string>;caption:string;summary:string;summaryTop:boolean;showAll:boolean;
  insertBlankRow:boolean;insertPageBreak:boolean;showDataAs:string;baseField:number;baseItem:number;numberFormatId:number;
  filter:number|null;selected:number|null};
type Pivot={id:string;name:string;range:string;cacheId:number;records:number;dependentReports:string[];
  presentation:Options;fields:{index:number;name:string;items:string[]}[];rows:number;columns:number|null;values:number;subtotal:string;
  dateFields:number[];grouping:{field:number;unit:string}|null;error?:string};

function pivotModel(value: Fields): value is Pivot {
  const options=value.presentation;
  return textFields(value,'id','name','range','subtotal') && numericFields(value,'cacheId','records','rows','values')
    && nullableNumber(value.columns) && isStringList(value.dependentReports) && isNumberList(value.dateFields)
    && (value.grouping === null || isSheetRecord(value.grouping) && typeof value.grouping.field === 'number'
      && typeof value.grouping.unit === 'string')
    && recordsOf(value.fields, field => typeof field.index === 'number' && typeof field.name === 'string' && isStringList(field.items))
    && isSheetRecord(options) && textFields(options,'rowSort','columnSort','layout','caption','summary','showDataAs')
    && booleanFields(options,'summaryTop','showAll','insertBlankRow','insertPageBreak')
    && numericFields(options,'baseField','baseItem','numberFormatId')
    && nullableNumber(options.filter) && nullableNumber(options.selected)
    && (options.style === undefined || isSheetRecord(options.style)
      && Object.values(options.style).every(item => item === undefined || typeof item === 'string' || typeof item === 'boolean'));
}

export function openSheetPivotFields(app:Workbench,anchor:HTMLElement,selection:SheetSelection,
    query:(fields:Fields,signal:AbortSignal)=>Promise<Fields>,apply:(command:SpreadsheetEdit)=>Promise<void>,
    dock?:{wrapper:HTMLElement;design:boolean;automatic?:boolean;current:()=>SheetSelection|undefined;again:()=>void}) {
  const local=(caption:Caption)=>officeLabel(app,caption);
  const title=local(['透视字段布局','Pivot fields and layout']);
  const panel=element('div','menu form-popover sheet-pivot-fields');
  // The persistent field list can coexist with a floating layout dialog.
  panel.setAttribute('role',dock ? 'region' : 'dialog');
  panel.setAttribute('aria-label',title);
  const content=element('div','sheet-pivot-panel-content');
  const source=element('div','sheet-pivot-field-list');
  const axes=element('div','sheet-pivot-axis-list');
  const status=element('p','muted sheet-data-status');
  status.setAttribute('role','status');
  const required=element('p','muted sheet-data-status',local(['请保留行字段和值字段。','Choose a row field and a value field.']));
  required.hidden=true;
  const tools=element('div','sheet-data-actions');
  const save=textButton(local(['应用透视字段','Apply pivot fields']),()=>void commit(false),'check');
  const refresh=textButton(local(['刷新共享缓存','Refresh shared cache']),()=>void commit(true),'refresh-cw');
  const search=input(local(['搜索字段','Search fields']),'','search');
  const details=element('details','sheet-pivot-preferences');
  details.open=!!dock?.design;
  details.append(element('summary','',local(['布局、分类汇总与值显示','Layout, subtotals and value display'])));
  let collect:()=>Partial<import('../engine/xlsxRuntime/spreadsheet/pivotPlans.js').PivotPresentation>;
  let syncOptions=()=>{};
  let close=()=>app.popups.close(true);
  tools.append(button(app.tr('close'),()=>close(),'x'),refresh,save);
  content.append(element('strong','',title),status,search,source,axes,details,required,tools);
  panel.append(content);
  const controller=new AbortController();
  const context={view:'pivotRevision',sheetId:selection.sheet,cell:selection.cell};
  let value:Pivot|undefined;
  let choices:Record<Axis,HTMLSelectElement>|undefined;
  let subtotal:HTMLSelectElement|undefined;
  let grouping:HTMLSelectElement|undefined;
  let activeDate:number|undefined;
  let busy=false, pinned=false;
  const transfer='text/x-mokrew-pivot-field';

  if (dock) {
    if(!dock.automatic)app.popups.closeAll();
    const pin=button(local(['固定字段列表','Pin field list']),()=>{
      pinned=!pinned;pin.setAttribute('aria-pressed',String(pinned));
    },'pin');
    pin.setAttribute('aria-pressed','false');tools.prepend(pin);
    dock.wrapper.querySelector<HTMLElement>('.sheet-pivot-dock')?.dispatchEvent(new Event('dismiss'));
    panel.className='sheet-pivot-fields sheet-pivot-dock';
    dock.wrapper.append(panel);
    const observe=new MutationObserver(()=>{
      const point=dock.current();
      const area=value&&sheetRange(value.range);
      if(!panel.isConnected || !point || point.sheet!==selection.sheet || !pinned&&area &&
        (point.row<area.start.row || point.row>area.end.row || point.column<area.start.column || point.column>area.end.column))close();
    });
    observe.observe(document.body,{childList:true,subtree:true,attributes:true,attributeFilter:['aria-selected']});
    close=()=>{observe.disconnect();controller.abort();panel.remove()};
    panel.addEventListener('dismiss',close);
    panel.onkeydown=event=>{if(event.key==='Escape')close()};
  } else app.popups.open(anchor.getBoundingClientRect(),panel,true,false,'bottom',()=>controller.abort());
  search.oninput=()=>{
    for(const node of source.querySelectorAll<HTMLElement>('[data-pivot-field]'))
      node.hidden=!node.textContent?.toLocaleLowerCase().includes(search.value.trim().toLocaleLowerCase());
  };
  panel.setAttribute('aria-busy','true');
  void query(context,controller.signal).then(result=>{
    if(controller.signal.aborted)return;
    if(typeof result.error === 'string'){
      // An unavailable automatic panel must not cover a newly inserted control.
      // Explicitly opened or pinned panels still explain the limitation.
      if(dock?.automatic && !pinned)close();
      else status.textContent=result.error;
      return;
    }
    if(result.query===true){
      const report=queryReport(result);
      mountQueryPivot(app,panel,report,close,async queryFields=>{
        await apply({kind:'sheet.revisePivotFields',sheetId:selection.sheet,pivotId:report.id,
          queryFields:{...queryFields,digest:report.digest}});
        const remount=panel.isConnected;
        close();
        if(dock&&remount)requestAnimationFrame(dock.again);
      },controller.signal);
      return;
    }
    if (!pivotModel(result)) throw new Error('Invalid PivotTable field model');
    value=result;
    mount(value);
  }).catch(report).finally(()=>panel.removeAttribute('aria-busy'));
  status.textContent=local(['正在读取原生透视字段…','Reading native pivot fields…']);
  save.disabled=refresh.disabled=true;

  function report(error:unknown) {
    if(!controller.signal.aborted)status.textContent=error instanceof Error?error.message:String(error);
  }
  function mount(model:Pivot) {
    const {fields}=model;
    source.replaceChildren(...fields.map(item=>{
      const node=element('span','sheet-pivot-drag-field',item.name);
      node.dataset.pivotField=String(item.index);
      node.draggable=true;
      const checked=input(item.name,'','checkbox');
      checked.onchange=()=>{
        if (!choices)return;
        const id=String(item.index);
        const active=choices;
        const axis=axisNames.find(key=>active[key].value===id);
        if(axis)assign(axis,'');
        else assign(!choices.row.value?'row':!choices.value.value?'value':!choices.column.value?'column':'filter',id);
      };
      node.prepend(checked);
      node.addEventListener('dragstart',event=>{
        event.dataTransfer?.setData(transfer,String(item.index));
        if(event.dataTransfer)event.dataTransfer.effectAllowed='move';
      });
      return node;
    }));
    const select=(axis:Axis,caption:Caption,initial:number|null)=>{
      const dropdown=element('select');
      const name=local(caption);
      dropdown.setAttribute('aria-label',name);
      dropdown.append(new Option(local(['无','None']),''),...fields.map(item=>new Option(item.name,String(item.index))));
      dropdown.value=initial===null?'':String(initial);
      const zone=field(name,dropdown);
      zone.dataset.pivotAxis=axis;
      zone.addEventListener('dragover',event=>{
        if(!busy && event.dataTransfer?.types.includes(transfer)){
          event.preventDefault();
          event.dataTransfer.dropEffect='move';
          zone.setAttribute('data-drop-target','');
        }
      });
      zone.addEventListener('dragleave',event=>{
        if (!(event.relatedTarget instanceof Node) || !zone.contains(event.relatedTarget)) zone.removeAttribute('data-drop-target');
      });
      zone.addEventListener('drop',event=>{
        zone.removeAttribute('data-drop-target');
        if(busy)return;
        const item=event.dataTransfer?.getData(transfer)??'';
        if(!fields.some(field=>String(field.index)===item))return;
        event.preventDefault();
        assign(axis,item);
      });
      dropdown.addEventListener('change',()=>assign(axis,dropdown.value));
      axes.append(zone);
      return dropdown;
    };
    choices={row:select('row',['行字段','Row field'],model.rows),column:select('column',['列字段','Column field'],model.columns),
      value:select('value',['值字段','Value field'],model.values),
      filter:select('filter',['筛选器','Filter'],model.presentation.filter)};
    panel.addEventListener('dragend',()=>{ for(const zone of axes.children) zone.removeAttribute('data-drop-target') });
    subtotal=element('select');
    const summaryName=local(['值汇总方式','Summarize values by']);
    subtotal.setAttribute('aria-label',summaryName);
    subtotal.append(...([
      ['sum',['求和','Sum']],['average',['平均值','Average']],['count',['非空计数','Count']],
      ['countNums',['数值计数','Count numbers']],['max',['最大值','Max']],['min',['最小值','Min']],
    ] as const).map(([value,caption])=>new Option(local(caption),value)));
    subtotal.value=model.subtotal;
    subtotal.addEventListener('change',enable);
    axes.append(field(summaryName,subtotal));
    grouping=element('select');
    const groupCaption=local(['日期分组','Group dates']);
    grouping.setAttribute('aria-label',groupCaption);
    grouping.append(...([
      ['',['不分组','Ungrouped']],['months',['按月份','By month']],
      ['quarters',['按季度','By quarter']],['years',['按年份','By year']],
    ] as const).map(([unit,label])=>new Option(local(label),unit)));
    axes.append(field(groupCaption,grouping));
    const settings=model.presentation;
    const t=(zh:string,en:string)=>local([zh,en]);
    function option(label:string,list:string[][],initial?:string) {
      const node=element('select');
      node.setAttribute('aria-label',label);
      node.append(...list.map(([v,text])=>new Option(text,v)));
      if (initial!=null)node.value=initial;
      details.append(field(label,node));
      return node;
    }
    function toggle(label:string,initial:unknown) {
      const node=input(label,'','checkbox');
      node.checked=!!initial;
      details.append(field(label,node));
      return node;
    }
    const selected=element('select');
    selected.setAttribute('aria-label',t('筛选项','Filter item'));
    axes.append(field(t('筛选项','Filter item'),selected));
    const caption=input(t('显示名称','Display name'),settings.caption);
    details.append(field(t('显示名称','Display name'),caption));
    const layout=option(t('报表布局','Report layout'),[['compact',t('紧凑','Compact')],['outline',t('大纲','Outline')],['tabular',t('表格','Tabular')]],settings.layout);
    const orders=[['manual',t('默认顺序','Default order')],['ascending',t('升序','Ascending')],['descending',t('降序','Descending')]];
    const rowSort=option(t('行标签排序','Sort row labels'),orders,settings.rowSort);
    const columnSort=option(t('列标签排序','Sort column labels'),orders,settings.columnSort);
    const summary=option(t('分类汇总','Subtotals'),[['auto',t('自动','Automatic')],['none',t('无','None')],['sum',t('求和','Sum')],
      ['countA',t('计数','Count')],['avg',t('平均值','Average')],['max',t('最大值','Max')],['min',t('最小值','Min')],
      ['product',t('乘积','Product')],['count',t('数值计数','Count numbers')],['stdDev','StdDev'],['stdDevP','StdDevP'],['var','Var'],['varP','VarP']],settings.summary);
    const summaryTop=toggle(t('组顶部显示汇总','Subtotals at top'),settings.summaryTop);
    const syncSubtotals=()=>{
      summaryTop.disabled=layout.value==='tabular'||summary.value==='none';
    };
    layout.addEventListener('change',syncSubtotals);
    summary.addEventListener('change',syncSubtotals);
    syncSubtotals();
    const showAll=toggle(t('显示无数据的项','Show items without data'),settings.showAll);
    const blank=toggle(t('每项后插入空行','Blank row after each item'),settings.insertBlankRow);
    const page=toggle(t('每项后插入分页符','Page break after each item'),settings.insertPageBreak);
    const show=option(t('值显示方式','Show values as'),[['normal',t('无计算','Normal')],['percentOfTotal',t('总计百分比','% of grand total')],
      ['percentOfRow',t('行汇总百分比','% of row')],['percentOfCol',t('列汇总百分比','% of column')],['difference',t('差异','Difference from')],
      ['percent',t('百分比','% of')],['percentDiff',t('差异百分比','% difference from')],['runTotal',t('按字段汇总','Running total')],['index',t('指数','Index')]],settings.showDataAs);
    const base=option(t('基准字段','Base field'),[]),item=option(t('基准项','Base item'),[]);
    const formats=[['0',t('常规','General')],['1','0'],['2','0.00'],['3','#,##0'],['4','#,##0.00'],['9','0%'],['10','0.00%']];
    if(!formats.some(([id])=>id===String(settings.numberFormatId)))formats.push([String(settings.numberFormatId),t('原格式','Original format')]);
    const number=option(t('值数字格式','Value number format'),formats,String(settings.numberFormatId));
    const styleNames=['Light','Medium','Dark'].flatMap(name=>Array.from({length:28},(_,i)=>'PivotStyle'+name+(i+1)));
    const original=String(settings.style?.name??'PivotStyleLight16');
    if(!styleNames.includes(original))styleNames.unshift(original);
    const style=option(t('透视表样式','Pivot style'),styleNames.map(name=>[name,name]),original);
    const flags=([
      ['showRowHeaders',t('行标题','Row headers')],['showColumnHeaders',t('列标题','Column headers')],
      ['showRowStripes',t('镶边行','Banded rows')],['showColumnStripes',t('镶边列','Banded columns')],
    ] as const).map(([key,name])=>({key:key,node:toggle(name,settings.style?.[key])}));
    const members=(node:HTMLSelectElement,index:string,all:boolean,initial:number|null)=>{
      if (node.dataset.field===index)return;
      node.dataset.field=index;
      const list=index!==''?fields[Number(index)]?.items??[]:[];
      node.replaceChildren(...(all?[new Option(t('全部','All'),'')]:[]),...list.map((name,i)=>new Option(name,String(i))));
      if(!all&&list.length)node.append(new Option(t('上一项','Previous item'),'1048828'),new Option(t('下一项','Next item'),'1048829'));
      if(initial!=null&&[...node.options].some(option=>option.value===String(initial)))node.value=String(initial);
    };
    syncOptions=()=>{
      if(!choices)return;
      summaryTop.disabled=summary.value==='none'||layout.value==='tabular';
      members(selected,choices.filter.value,true,settings.filter===Number(choices.filter.value)?settings.selected:null);
      selected.disabled=!choices.filter.value;
      columnSort.disabled=!choices.column.value;
      const chosen=base.value||String(settings.baseField);
      const indexes=[choices.row.value,choices.column.value].filter(Boolean);
      base.replaceChildren(...indexes.map(id=>new Option(fields[Number(id)]?.name,id)));
      if (indexes.includes(chosen))base.value=chosen;
      members(item,base.value,false,settings.baseItem);
      base.disabled=!['difference','percent','percentDiff','runTotal'].includes(show.value);
      item.disabled=base.disabled||show.value==='runTotal';
      for(const control of source.querySelectorAll<HTMLInputElement>('input')){
        const id=control.parentElement?.dataset.pivotField;
        control.checked=Object.values(choices).some(choice=>choice.value===id);
      }
    };
    show.onchange=()=>{if (show.value.startsWith('percent'))number.value='10';syncOptions()};
    layout.onchange=summary.onchange=base.onchange=syncOptions;
    collect=()=>({rowSort:rowSort.value,columnSort:columnSort.value,caption:caption.value.trim(),summary:summary.value,summaryTop:summaryTop.checked,layout:layout.value,
      showAll:showAll.checked,insertBlankRow:blank.checked,insertPageBreak:page.checked,numberFormatId:Number(number.value),
      showDataAs:show.value,baseField:Number(base.value),baseItem:Number(item.value),
      filter:!choices?.filter.value?null:Number(choices.filter.value),selected:selected.value===''?null:Number(selected.value),
      style:{name:style.value,showRowHeaders:itemAt(flags,0).node.checked,showColumnHeaders:itemAt(flags,1).node.checked,
        showRowStripes:itemAt(flags,2).node.checked,showColumnStripes:itemAt(flags,3).node.checked,showLastColumn:settings.style?.showLastColumn===true}});
    syncOptions();
    refresh.dataset.hint=model.dependentReports.join(' · ');
    updateGrouping();
    status.textContent=model.name+' · '+model.range+' · '+local([
      model.records+' 条缓存记录 · '+model.dependentReports.length+' 份共享报表',
      model.records+' cached rows · '+model.dependentReports.length+' dependent reports',
    ]);
    enable();
  }
  function assign(axis:Axis,item:string) {
    if(!choices)return;
    choices[axis].value=item;
    for(const key of axisNames) {
      if(key!==axis&&choices[key].value===item)choices[key].value='';
    }
    updateGrouping();
    enable();
  }
  function updateGrouping() {
    if(!value||!grouping||!choices)return;
    const axes=[choices.row.value,choices.column.value].filter(Boolean).map(Number);
    const dates=value.dateFields;
    const selectedDate=axes.find(index=>dates.includes(index));
    grouping.disabled=selectedDate===undefined;
    if(selectedDate!==activeDate||selectedDate===undefined)
      grouping.value=selectedDate!==undefined&&value.grouping?.field===selectedDate?value.grouping.unit:'';
    activeDate=selectedDate;
  }
  function enable() {
    syncOptions();
    const incomplete=Boolean(choices&&(!choices.row.value||!choices.value.value));
    required.hidden=!incomplete;
    save.disabled=busy||!value||Boolean(value.error)||incomplete;
    refresh.disabled=busy||!value||Boolean(value.error);
  }
  async function commit(rebuild:boolean) {
    if(!value||!choices||!subtotal||(rebuild?refresh:save).disabled)return;
    const pivotId=value.id;
    busy=true;
    enable();
    try{
      await apply({kind:rebuild?'sheet.refreshPivotCache':'sheet.revisePivotFields',sheetId:selection.sheet,pivotId,
        rowField:Number(choices.row.value),columnField:choices.column.value===''?null:Number(choices.column.value),
        valueField:Number(choices.value.value),subtotal:subtotal.value,
        ...(!rebuild?{presentation:collect()}:{}),
        ...(!rebuild&&activeDate!==undefined&&grouping?{grouping:grouping.value?{field:activeDate,unit:grouping.value}:null}:{}),
      });
      if (dock) {close();requestAnimationFrame(dock.again)}
      else if(!controller.signal.aborted)app.popups.close(true);
    }catch(error){report(error)}
    finally{busy=false;enable()}
  }
}
