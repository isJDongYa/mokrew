import { button,element,field,textButton } from './dom.js';
import { officeLabel,type Caption } from './office-ribbon.js';
import type { SheetSelection } from './office-workbench.js';
import type { Workbench } from './web.js';

type Fields=Record<string,unknown>;
type Axis='row'|'column'|'value';
type Pivot={id:string;name:string;range:string;cacheId:number;records:number;dependentReports:string[];
  fields:{index:number;name:string}[];rows:number;columns:number|null;values:number;subtotal:string;
  dateFields:number[];grouping:{field:number;unit:string}|null;error?:string};

export function openSheetPivotFields(app:Workbench,anchor:HTMLElement,selection:SheetSelection,
    query:(fields:Fields,signal:AbortSignal)=>Promise<Fields>,apply:(command:Fields)=>Promise<void>) {
  const local=(caption:Caption)=>officeLabel(app,caption);
  const title=local(['透视字段布局','Pivot fields and layout']);
  const panel=element('div','menu form-popover sheet-pivot-fields');
  panel.setAttribute('role','dialog');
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
  tools.append(button(app.tr('close'),()=>app.popups.close(true),'x'),refresh,save);
  content.append(element('strong','',title),status,source,axes,required,tools);
  panel.append(content);
  const controller=new AbortController();
  const context={view:'pivotRevision',sheetId:selection.sheet,cell:selection.cell};
  let value:Pivot|undefined;
  let choices:Record<Axis,HTMLSelectElement>|undefined;
  let subtotal:HTMLSelectElement|undefined;
  let grouping:HTMLSelectElement|undefined;
  let activeDate:number|undefined;
  let busy=false;
  const transfer='text/x-mokrew-pivot-field';

  app.popups.open(anchor.getBoundingClientRect(),panel,true,false,'bottom',()=>controller.abort());
  void query(context,controller.signal).then(result=>{
    if(controller.signal.aborted)return;
    value=result as unknown as Pivot;
    if(value.error){status.textContent=value.error;return}
    mount(value);
  }).catch(report);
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
      value:select('value',['值字段','Value field'],model.values)};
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
    for(const key of Object.keys(choices) as Axis[]) {
      if(key!==axis&&choices[key].value===item)choices[key].value='';
    }
    updateGrouping();
    enable();
  }
  function updateGrouping() {
    if(!value||!grouping||!choices)return;
    const axes=[choices.row.value,choices.column.value].filter(Boolean).map(Number);
    const selectedDate=axes.find(index=>value!.dateFields.includes(index));
    grouping.disabled=selectedDate===undefined;
    if(selectedDate!==activeDate||selectedDate===undefined)
      grouping.value=selectedDate!==undefined&&value.grouping?.field===selectedDate?value.grouping.unit:'';
    activeDate=selectedDate;
  }
  function enable() {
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
        ...(!rebuild&&activeDate!==undefined&&grouping?{grouping:grouping.value?{field:activeDate,unit:grouping.value}:null}:{}),
      });
      if(!controller.signal.aborted)app.popups.close(true);
    }catch(error){report(error)}
    finally{busy=false;enable()}
  }
}
