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
import type { EditOf, SheetTools, SheetSelection } from './sheet-workbench.js';
import { optionalField, itemAt, isList, object, records, stringValue, type Fields } from '@mokrew/contracts/field-values';
import { isSheetList } from './sheet-inputs.js';
import {generatePivotReference,togglePivotReference} from './sheet-pivot-reference.js';
import {gridPickButton} from './sheet-tool-controls.js';
import type {RangePicker} from './sheet-page-setup.js';
import {splitTool} from './sheet-style-actions.js';
import { openFilterConnections } from './sheet-pivot-slicer-editor.js';
import { sheetColumn,sheetRange } from '@mokrew/document/sheet-layout';
import { button, element, type MenuAction } from '@mokrew/workbench/ui/elements';
import type { OfficeField } from '@mokrew/document/ui/office-ribbon';

const enabled=new WeakMap<HTMLElement,boolean>();
const colors=['#65798a','#3679af','#db753a','#7a7e85','#ce9a28','#4489b3','#56865b'];
export function pivotActions(tools:SheetTools,sheet:Fields,target:SheetSelection,
  bridge:{read:(fields:Fields)=>Promise<Fields>;locate:(id:string,ref:string)=>void;drawingGrid:()=>HTMLElement|undefined;pick:RangePicker;pickSheet:RangePicker;selectAreas:(refs:string[])=>void},sheets:Fields[]) {
  const table=records(sheet.pivotReports).find(report=>{
    const b=sheetRange(stringValue(report.reference));
    return b&&target.row>=b.start.row&&target.row<=b.end.row&&target.column>=b.start.column&&target.column<=b.end.column;
  });
  if (!table) throw new Error('No worksheet pivot report selected');
  const b=sheetRange(stringValue(table.reference));
  if (!b) throw new Error('Invalid pivot report range');
  const loc=object(table.location),p=object(table.presentation),style=object(p.style);
  const row=b.start.row+Number(loc.firstDataRow),col=b.start.column+Number(loc.firstDataColumn);
  const labels=target.column<col&&target.row>=row;
  const value=target.column>=col&&target.row>=row;
  const names=isList(table.names)?table.names.map(String):[];
  const group=labels?object(isSheetList(table.hierarchy)?table.hierarchy[target.row-row]:undefined):{};
  const active=labels?group.field??table.rowField:value||table.columnField===null?table.valueField:table.columnField;
  const fieldName=names[Number(active)]??'';
  const base={sheetId:target.sheet,pivotId:stringValue(table.id)};
  const edit=(change:Fields):EditOf<'sheet.setPivotOptions'>=>({...base,kind:'sheet.setPivotOptions',...change});
  const rowField=typeof table.rowField==='number'?table.rowField:undefined;
  const revise=(change:Fields,extra:Omit<EditOf<'sheet.revisePivotFields'>,'kind'|'sheetId'|'pivotId'>={}):EditOf<'sheet.revisePivotFields'>=>({...base,kind:'sheet.revisePivotFields',...optionalField('rowField',rowField),
      ...optionalField('columnField',typeof table.columnField==='number'||table.columnField===null?table.columnField:undefined),
    ...optionalField('valueField',typeof table.valueField==='number'?table.valueField:undefined),
    ...optionalField('subtotal',typeof table.subtotal==='string'?table.subtotal:undefined),presentation:{...p,...change},...extra});
  const refresh=(update:Fields={}):EditOf<'sheet.refreshPivotCache'>=>({...base,kind:'sheet.refreshPivotCache',...update});
  const source=object(table.source);
  const label=(zh:string,en:string)=>tools.label([zh,en]);
  const text=(id:string,zh:string,en:string,v:unknown):OfficeField=>({id,label:[zh,en],value:String(v??'')});
  const yesNo=(id:string,zh:string,en:string,v:unknown):OfficeField=>({...text(id,zh,en,v?'1':'0'),type:'select',
    options:[['1',['显示','Show']],['0',['隐藏','Hide']]]});
  const options=tools.form(['透视表选项','PivotTable options'],'settings',[
    text('name','报表名称','Report name',table.name),
    {id:'layout',label:['报表布局','Report layout'],type:'select',value:stringValue(p.layout)||'tabular',
      options:[['compact',['紧凑','Compact']],['outline',['大纲','Outline']],['tabular',['表格','Tabular']]]},
    yesNo('showHeaders','字段标题和筛选下拉框','Field captions and filters',table.showHeaders),
    yesNo('showDrill','展开与折叠按钮','Expand and collapse buttons',table.showDrill),
  ],v=>{
    const options=edit({name:v.name,showHeaders:v.showHeaders==='1',showDrill:v.showDrill==='1'});
    return p.layout&&v.layout!==p.layout?{kind:'document.batch',commands:[revise({layout:v.layout}),options]}:options;
  });
  const rename=tools.form(['透视表名称','PivotTable name'],'pencil',[text('name','报表名称','Report name',table.name)],v=>edit({name:v.name}));
  const valueName=stringValue(table.valueCaption)||fieldName;
  const current=element('output','sheet-current-field',value?valueName:fieldName||stringValue(table.name));
  current.title=label('活动字段','Active field')+' · '+target.cell;
  current.dataset.activePivotField=fieldName;
  const formats:OfficeField['options']=[['0',['常规','General']],...['0','0.00','#,##0','#,##0.00','0%','0.00%'].map((v,i)=>
    [String([1,2,3,4,9,10][i]),[v,v]] as const)];
  const outputFormats=formats.some(([n])=>n===String(p.numberFormatId))?formats:
    [...formats,[String(p.numberFormatId),['原格式','Original format']] as const];
  const fields=tools.form(value?['值字段设置','Value field settings']:['字段设置','Field settings'],'settings',value?[
    {...text('source','源名称','Source name',fieldName),disabled:true},
    text('caption','自定义名称','Custom name',valueName),
    {id:'subtotal',label:['汇总方式','Summarize values by'],value:stringValue(table.subtotal),type:'select',
      options:[['sum',['求和','Sum']],['average',['平均值','Average']],['count',['计数','Count']],['countNums',['数值计数','Count numbers']],
        ['max',['最大值','Max']],['min',['最小值','Min']]]},
    {id:'display',label:['值显示方式','Show values as'],value:stringValue(p.showDataAs),type:'select',
      options:[['normal',['无计算','No calculation']],['percentOfTotal',['总计的百分比','% of grand total']],
        ['percentOfRow',['行汇总的百分比','% of row total']],['percentOfCol',['列汇总的百分比','% of column total']],
        ['index',['指数','Index']],...(['difference','percent','percentDiff','runTotal'].includes(stringValue(p.showDataAs))
          ?[[stringValue(p.showDataAs),['保留基准字段','Keep base field']] as const]:[])]},
    {id:'format',label:['数字格式','Number format'],value:String(p.numberFormatId),options:outputFormats},
  ]:[text('caption','自定义名称','Custom name',p.caption||fieldName),yesNo('all','无数据项','Items without data',p.showAll)],
    value?v=>revise({...(v.caption!==valueName?{valueCaption:v.caption?.trim()}:{}),showDataAs:v.display,numberFormatId:Number(v.format)},
      {subtotal:v.subtotal}):labels||target.column===b.start.column?v=>revise({caption:v.caption,showAll:v.all==='1'}):undefined);
  const filters=(hide:boolean)=>tools.app.act(async()=>{
    const result=await bridge.read({view:'pivotFieldFilter',...base,cell:target.cell});
    if(result.error)throw new Error(String(result.error));
    const filters=records(result.fields).filter(f=>!hide||f.index===active).map(f=>({field:Number(f.index),
      items:records(f.items).filter(item=>!hide||item.selected&&item.label!==target.value).map(i=>Number(i.index))}));
    if(filters.length)await tools.dispatch({...base,kind:'sheet.filterPivotField',filters});
  });
  const hide=tools.action(['隐藏当前项','Hide selected item'],'eye-off',()=>{
    if(value){tools.app.act(()=>{throw new Error(label('不能隐藏选定区域。请选择行标签。','Select a row label to hide an item.'))});return}
    filters(true);
  },{disabled:!value&&(!labels||!target.value||target.row===b.end.row&&p.columnGrandTotals!==false)});
  const confirm=(anchor:HTMLElement,remove:boolean)=>tools.app.form(anchor,[
    {id:'check',label:label(remove?'移除当前报表和结果区域？':'清空当前报表的字段和结果？',remove?'Remove this report and its output?':'Clear all fields and results?'),
      value:String(table.name),type:'text'}],async v=>{
        if(v.check!==table.name)throw new Error(label('请核对报表名称','Check the report name'));
        await tools.dispatch(edit(remove?{remove:true}:{clear:true}));
      });
  let clear:HTMLButtonElement;
  clear=tools.menu(['清除','Clear'],'eraser',[
    {label:label('全部清除','Clear all'),run:()=>confirm(clear,false)},
    {label:label('清除筛选','Clear filters'),disabled:!table.filtered,run:()=>filters(false)}]);
  const grid=bridge.drawingGrid();
  const selectionEnabled=()=>grid?enabled.get(grid)!==false:true;
  const full=String(table.reference);
  const marks=(refs:readonly string[])=>refs.map(ref=>ref.replace(/^([A-Z]+[0-9]+):\1$/u,'$1')).sort().join(',');
  const choose=(zh:string,en:string,refs:string[]):MenuAction=>({label:label(zh,en),
    get disabled(){return !selectionEnabled()||!reportSelection},run:()=>bridge.selectAreas(refs)});
  const range=(r:number,c:number,y=b.end.row,x=b.end.column)=>sheetColumn(c)+r+':'+sheetColumn(x)+y;
  const values=[range(row,col)];
  const captions=[range(b.start.row,b.start.column,row-1,b.end.column),range(row,b.start.column,b.end.row,col-1)];
  const selected=marks(target.ranges??[target.range]);
  const reportSelection=[marks([full]),marks(values),marks(captions)].includes(selected);
  const select=tools.menu(['选择','Select'],'mouse-pointer-2',[
    choose('标签和值','Labels and values',[full]),
    choose('仅值','Values only',values),
    choose('仅标签','Labels only',captions),
    {label:label('整个数据透视表','Entire PivotTable'),run:()=>bridge.selectAreas([full])},
    {label:label('启用选定内容','Enable selection'),get checked(){return selectionEnabled()},run:()=>{
      if(grid)enabled.set(grid,!selectionEnabled());
      bridge.locate(target.sheet,target.cell);
    }}]);
  const extra=tools.menu(['透视表选项菜单','PivotTable options menu'],'chevron-down',[
    {label:label('选项','Options'),run:()=>options.click()},
    {label:label('显示报表筛选页','Show report filter pages'),disabled:true,run:()=>{}},
    {label:label('生成 GetPivotData','Generate GetPivotData'),toggle:true,get checked(){return generatePivotReference()},run:togglePivotReference},
  ],true);
  const title=element('output','sheet-current-field',stringValue(table.name));
  title.dataset.pivotName=stringValue(table.name);
  const reportGroup=tools.group(['透视表','PivotTable'],tools.rows([title],[rename]),splitTool(options,extra));
  const hierarchy=isSheetList(table.hierarchy);
  const drill=(collapse:boolean)=>{
    const ready=group.index!==undefined&&group.collapsed===!collapse&&table.showDrill!==false;
    const command:EditOf<'sheet.setPivotGroupCollapsed'>={...base,kind:'sheet.setPivotGroupCollapsed',collapsed:collapse,...optionalField('rowIndex',typeof group.index==='number'?group.index:undefined)};
    return collapse?tools.command(['折叠字段','Collapse field'],'minus',ready?command:undefined):
      tools.menu(['展开字段','Expand field'],'plus',[
        tools.item([names[Number(group.child)]||'下一级字段',names[Number(group.child)]||'Next field'],ready?command:undefined)
      ]);
  };
  const expand=drill(false);
  expand.disabled=group.index===undefined||!group.collapsed||table.showDrill===false;
  const selection=sheetRange(target.range);
  const selectedRows=isSheetList(table.rowLabels)&&selection&&selection.start.column===b.start.column&&selection.end.column===b.start.column?
    table.rowLabels.slice(Math.max(0,selection.start.row-row),selection.end.row-row+1).filter(x=>x!=null):[];
  const enabledGroup=rowField!==undefined&&labels&&!hierarchy&&!table.grouped&&!table.filtered;
  const groupingItems:MenuAction[]=[
    {label:label('组合选定内容','Group selection'),disabled:!enabledGroup||selectedRows.length<2,run:()=>{
      if(rowField===undefined)return;
      tools.app.form(grouping,[{id:'name',label:label('组名称','Group name'),value:label('组合1','Group1')}],
        v=>tools.dispatch(revise({},{grouping:{field:rowField,unit:'selection',members:selectedRows.map(String),...optionalField('name',v.name)}})));
    }},
    {label:label('数值分组','Numeric grouping'),disabled:!enabledGroup||!selectedRows.length||selectedRows.some(x=>typeof x!=='number'),run:()=>{
      if(rowField===undefined)return;
      tools.app.form(grouping,[{id:'step',label:label('步长','Interval'),value:'10',type:'number'}],
        v=>tools.dispatch(revise({},{grouping:{field:rowField,unit:'range',interval:Number(v.step)}})));
    }},
    tools.item(['取消组合','Ungroup'],table.grouped?revise({},{grouping:null}):undefined),
  ];
  const grouping=tools.menu(['组合','Group'],'group',groupingItems);
  const combine=tools.action(['组合选择','Group selection'],'group',()=>itemAt(groupingItems, 0).run(),{...optionalField('disabled', itemAt(groupingItems, 0).disabled)});
  const separate=tools.command(['取消组合','Ungroup'],'ungroup',table.grouped?revise({},{grouping:null}):undefined);
  const fieldGroup=tools.group(['活动字段','Active field'],tools.rows([current],[fields,hide]),tools.rows([expand],[drill(true)]),
    tools.rows([combine],[separate]),grouping);
  const connections=records(table.connections);
  const connect=tools.action(['筛选器连接','Filter connections'],'link',anchor=>
    openFilterConnections(tools,anchor,target.sheet,table),{disabled:!connections.length});
  const one=tools.command(['刷新','Refresh'],'refresh-cw',refresh());
  const all=new Map<string|number,EditOf<'sheet.refreshPivotCache'>>();
  for(const owner of sheets)for(const report of records(owner.pivotReports))
    if((typeof report.cacheId==='string'||typeof report.cacheId==='number')&&typeof owner.id==='string'&&typeof report.id==='string'&&!all.has(report.cacheId))
      all.set(report.cacheId,{kind:'sheet.refreshPivotCache',sheetId:owner.id,pivotId:report.id});
  const more=tools.menu(['刷新选项','Refresh options'],'chevron-down',[
    tools.item(['刷新数据','Refresh data'],refresh()),
    tools.item(['全部刷新','Refresh all'],all.size?{kind:'document.batch',commands:[...all.values()]}:undefined),
  ],true);
  const qualified=(name:unknown,ref:unknown)=>"'"+stringValue(name).replaceAll("'","''")+"'!"+stringValue(ref).replace(/([A-Z]+)(\d+)/gu,'$$$1$$$2');
  const address=(value:string,defaultSheet:unknown)=>{
    const match=/^(?:(?:'((?:[^']|'')+)'|([^!]+))!)?(\$?[A-Z]+\$?[0-9]+(?::\$?[A-Z]+\$?[0-9]+)?)$/iu.exec(value.trim());
    if(!match)throw new Error(label('请填写工作表区域。','Enter a worksheet range.'));
    return {sheetName:match[1]?.replaceAll("''","'")??match[2]??stringValue(defaultSheet),ref:itemAt(match,3).replaceAll('$','').toUpperCase()};
  };
  const picker=(control:HTMLInputElement,single=false)=>{
    const wrapper=element('div','sheet-sparkline-source');
    wrapper.append(control,gridPickButton(tools.app,wrapper,control,change=>bridge.pickSheet(ref=>
      change(ref.includes('!')?ref:qualified(sheet.name,ref))),single));return wrapper;
  };
  const dataGroup=tools.group(['透视表数据','PivotTable data'],connect,splitTool(one,more),
    tools.form(['更改数据源','Change data source'],'database',[{...text('reference','源区域','Source range',qualified(source.sheetName,source.reference)),
      decorateInput:picker}],source.reference?v=>{
        const input=address(v.reference??'',source.sheetName);
        if(input.sheetName.toLowerCase()!==stringValue(source.sheetName).toLowerCase())
          throw new Error(label('请在源工作表中选择完整区域。','Select a range in the source worksheet.'));
        return refresh({sourceRange:input.ref,isolate:true});
      }:undefined,'position'));
  const calculation=pivotCalculationMenu(tools,table,base,labels&&isSheetList(table.rowLabels)&&table.rowLabels[target.row-row]!=null);
  const reportActions=tools.group(['操作','Actions'],clear,select,calculation,
    tools.form(['移动透视表','Move PivotTable'],'move',[
      {id:'mode',label:['放置位置','Placement'],type:'select',value:'existing',options:[
        ['new',['新工作表','New worksheet']],['existing',['现有工作表','Existing worksheet']]]},
      {...text('destination','目标首格','Destination',qualified(sheet.name,sheetColumn(b.start.column)+b.start.row)),
        enabledWhen:{id:'mode',value:'existing'},decorateInput:control=>picker(control,true)},
    ],v=>{
      if(v.mode==='new'){
        let index=1;
        while(sheets.some(s=>stringValue(s.name).toLowerCase()==='sheet'+index))index++;
        const name='Sheet'+index;
        return {kind:'document.batch',commands:[{kind:'workbook.addSheet',name},edit({destinationSheet:name,destination:'A3'})]};
      }
      const {ref,sheetName}=address(v.destination??'',sheet.name);
      const owner=sheets.find(s=>stringValue(s.name).toLowerCase()===sheetName.toLowerCase());
      if(!owner||ref.includes(':'))throw new Error(label('请选择工作表及目标首格。','Choose a worksheet and one destination cell.'));
      return owner.id===sheet.id?revise({},{destination:ref}):edit({destinationSheet:owner.name,destination:ref});
    },'position',(form,read)=>{
      const pick=form.querySelector<HTMLButtonElement>('.sheet-sparkline-source button');
      const refresh=()=>{if(pick)pick.disabled=read().mode!=='existing'};
      form.addEventListener('change',refresh);
      return ()=>form.removeEventListener('change',refresh);
    }),
    tools.action(['删除透视表','Delete PivotTable'],'trash-2',a=>confirm(a,true)));
  const show=tools.group(['显示','Show'],
    ...([['showDrill','加减按钮','Expand/collapse buttons','square-plus'],['showHeaders','字段标题','Field headers','list-filter']] as const)
      .map(([k,zh,en,icon])=>tools.command([zh,en],icon,edit({[k]:!table[k]}),{pressed:!!table[k]})));

  const choice=(zh:string,en:string,change:Fields,checked?:boolean):MenuAction=>({
    ...tools.item([zh,en],hierarchy&&change.summary?
      {...base,kind:'sheet.setPivotGroupCollapsed',summary:change.summary==='none'?'none':change.summaryTop?'top':'bottom'}:revise(change)),...optionalField('checked', checked)});
  const totals=(zh:string,en:string,r:boolean,c:boolean)=>choice(zh,en,{rowGrandTotals:r,columnGrandTotals:c},
    !!p.rowGrandTotals===r&&!!p.columnGrandTotals===c);
  const layout=tools.group(['布局','Layout'],
    tools.menu(['分类汇总','Subtotals'],'list-tree',[
      choice('不显示分类汇总','Do not show subtotals',{summary:'none'},p.summary==='none'),
      choice('在组底部显示所有分类汇总','Subtotals at bottom',{summary:'auto',summaryTop:false},p.summary!=='none'&&!p.summaryTop),
      choice('在组顶部显示所有分类汇总','Subtotals at top',{summary:'auto',summaryTop:true,layout:p.layout==='tabular'?'outline':p.layout},p.summary!=='none'&&!!p.summaryTop)]),
    tools.menu(['总计','Grand totals'],'sigma',[
      totals('对行和列启用','On for rows and columns',true,true),totals('对行和列禁用','Off for rows and columns',false,false),
      totals('仅对行启用','On for rows only',true,false),totals('仅对列启用','On for columns only',false,true)]),
    tools.menu(['报表布局','Report layout'],'panels-top-left',[
      choice('以压缩形式显示','Compact form',{layout:'compact'},p.layout==='compact'),
      choice('以大纲形式显示','Outline form',{layout:'outline'},p.layout==='outline'),
      choice('以表格形式显示','Tabular form',{layout:'tabular'},p.layout==='tabular'),
      choice('重复所有项目标签','Repeat item labels',{repeatLabels:true},!!p.repeatLabels),
      choice('不显示重复项目标签','Do not repeat item labels',{repeatLabels:false},!p.repeatLabels)]),
    tools.menu(['空行','Blank rows'],'rows-3',[
      choice('在每个项目后插入空行','Insert blank line after each item',{insertBlankRow:true},!!p.insertBlankRow),
      choice('删除每个项目后的空行','Remove blank lines',{insertBlankRow:false},!p.insertBlankRow)]));
  const styleChange=(patch:Fields)=>revise({style:{...style,...patch}});
  const switches=([['showRowHeaders','行标题','Row headers'],['showColumnHeaders','列标题','Column headers'],
    ['showRowStripes','镶边行','Banded rows'],['showColumnStripes','镶边列','Banded columns']] as const).map(([id,zh,en])=>
      tools.command([zh,en],style[id]?'square-check':'square',styleChange({[id]:!style[id]}),{pressed:!!style[id],compact:true}));
  const tile=(name:string,n:number)=>{
    const control=button(name,()=>{tools.app.popups.close();tools.app.act(()=>tools.dispatch(styleChange({name})))},undefined,'pivot-style-tile');
    control.setAttribute('aria-pressed',String(name===style.name));
    control.style.setProperty('--pivot-tone',itemAt(colors, n%7));
    const preview=element('table');
    for(let r=0;r<5;r++){
      const tr=preview.insertRow();
      for(let c=0;c<5;c++){
        const cell=tr.insertCell();
        if(!r||r===4||!c)cell.className='pivot-edge';
        else if(r%2===0||Math.floor(n/7)%2&&c%2===0)cell.className='pivot-stripe';
      }
    }
    control.dataset.tone=name.replace(/PivotStyle|\d+/gu,'');
    control.replaceChildren(preview);
    return control;
  };
  const gallery=element('div','sheet-pivot-styles');
  const match=stringValue(style.name).match(/^PivotStyle(Light|Medium|Dark)(\d+)$/u);
  const first=Math.min(24,Math.max(1,Number(match?.[2]??16)-1));
  for(let n=first;n<first+5;n++)gallery.append(tile('PivotStyle'+(match?.[1]??'Light')+n,n-1));
  gallery.append(tools.action(['透视表样式','PivotTable styles'],'chevron-down',anchor=>{
    const panel=element('div','menu pivot-style-gallery');
    for(const family of ['Light','Medium','Dark']){
      const group=element('div','sheet-pivot-styles');
      for(let i=1;i<=28;i++)group.append(tile('PivotStyle'+family+i,i-1));
      panel.append(element('strong','',label(family==='Light'?'浅色':family==='Medium'?'中等':'深色',family)),group);
    }
    tools.app.popups.open(anchor,panel,true,false,'bottom');
  },{compact:true}));
  const styles=tools.group(['样式选项','Style options'],tools.rows(switches.slice(0,2),switches.slice(2)),gallery);
  return {value,reportGroup,fieldGroup,dataGroup,reportActions,show,layout,styles};
}

function pivotCalculationMenu(tools:SheetTools,table:Fields,base:{sheetId:string;pivotId:string},onMember:boolean){
  const state=object(table.calculations),fields=records(state.fields),items=records(state.items);
  const label=(zh:string,en:string)=>tools.label([zh,en]);
  const names=isList(table.names)?table.names.map(String):[];
  const rows=isSheetList(table.rowLabels)?table.rowLabels.filter(n=>n!=null).map(String):[];
  const titles={field:label('计算字段','Calculated field'),item:label('计算项','Calculated item'),
    order:label('求解次序','Solve order'),list:label('列出公式','List formulas')};
  let anchor:HTMLButtonElement;
  const show=(mode:keyof typeof titles)=>{
    const panel=element('section','menu form-popover pivot-calculations');
    const close=()=>tools.app.popups.close(true);
    const apply=button(tools.app.tr('confirm'),()=>tools.app.act(async()=>{
      apply.disabled=true;
      try{
        const update:EditOf<'sheet.setPivotCalculation'>={...base,kind:'sheet.setPivotCalculation',mode,
          ...(mode==='order'?{order:ordered.map(v=>Number(v.index))}:{name:name.value,formula:formula.value})};
        await tools.dispatch(state.canIsolate?{kind:'document.batch',commands:[
          {...base,kind:'sheet.refreshPivotCache',sourceRange:stringValue(object(table.source).reference),isolate:true,separateCache:true},update,
        ]}:update);
        close();
      }finally{apply.disabled=false}
    }),undefined,'primary-button');
    const ordered=items.slice(),name=element('input'),formula=element('input');
    const select=element('select');
    const option=(caption:string,value:string)=>{
      const o=element('option','',caption);o.value=value;select.append(o);
    };
    const field=(title:string,input:HTMLInputElement|HTMLSelectElement)=>{
      const row=element('label','',title);input.setAttribute('aria-label',title);row.append(input);panel.append(row);
    };
    panel.append(element('strong','',titles[mode]+' · '+table.name));
    if(mode==='list'){
      for(const [group,formulas] of [[titles.field,fields],[titles.item,items]] as const){
        if(!formulas.length)continue;
        panel.append(element('strong','',group));
        formulas.forEach((f,i)=>panel.append(element('div','pivot-expression',String(i+1)+'. '+f.name+' = '+f.formula)));
      }
      if(!fields.length&&!items.length)panel.append(element('p','',!state.canIsolate&&stringValue(state.reason)||label('当前报表没有计算公式。','This report has no calculations.')));
    }else if(mode==='order'){
      select.size=Math.max(2,Math.min(8,items.length));
      const up=button(label('上移','Move up'),()=>move(-1)),down=button(label('下移','Move down'),()=>move(1));
      function update(){
        up.disabled=select.selectedIndex<=0;
        down.disabled=select.selectedIndex<0||select.selectedIndex>=ordered.length-1;
      }
      function render(i:number){
        select.replaceChildren();
        ordered.forEach((f,j)=>option((j+1)+'. '+f.name+' = '+f.formula,String(j)));
        select.selectedIndex=i;
        update();
      }
      function move(by:number){
        const i=select.selectedIndex;
        ordered.splice(i+by,0,itemAt(ordered.splice(i,1), 0));
        render(i+by);
      }
      select.onchange=update;
      render(0);
      apply.disabled=items.length<2;
      field(titles.order,select);
      const actions=element('div','pivot-calc-actions');
      actions.append(up,down);panel.append(actions);
    }else{
      if(state.canIsolate)panel.append(element('small','',label('确定后会刷新并分离此报表的共享缓存。其他报表保持原状。',
        'This report will refresh into an independent cache. Other reports will be unchanged.')));
      const existing=mode==='field'?fields:items;
      option(label('新建','New'),'');
      existing.forEach((f,i)=>option(String(f.name),String(i)));
      select.onchange=()=>{
        const current=select.value!==''?existing[Number(select.value)]:undefined;
        name.value=stringValue(current?.name);name.readOnly=!!current;
        formula.value='='+stringValue(current?.formula);
      };
      if(existing.length)field(label('新建或修改','Add or edit'),select);
      field(label('名称','Name'),name);name.maxLength=255;
      formula.value='=';formula.maxLength=2049;
      field(label('公式','Formula'),formula);
      const choices=element('div','pivot-operands');
      for(const n of mode==='field'?names:rows){
        choices.append(button(n,()=>{
          const a=formula.selectionStart??formula.value.length,b=formula.selectionEnd??a;
          formula.setRangeText("'"+n.replace(/'/gu,"''")+"'",a,b,'end');formula.focus();
        }));
      }
      panel.append(element('small','',mode==='field'?label('点击插入字段，结果作为当前值字段。','Insert a field. Result replaces the active measure.'):
        label('点击插入行标签，在总计前增加计算项。','Insert a row label. Items appear before the total.')),choices);
      panel.append(element('small','','+  −  ×  ÷  ^  %   ·   SUM  MIN  MAX  AVERAGE  ABS  ROUND'));
    }
    const footer=element('div','pivot-calc-actions');
    footer.append(button(mode==='list'?label('关闭','Close'):tools.app.tr('cancel'),close));
    if(mode!=='list')footer.append(apply);
    panel.append(footer);
    tools.app.popups.open(anchor,panel,true,false,'bottom');
  };
  anchor=tools.menu(['字段、项目和集','Fields, items & sets'],'calculator',([
    'field','item','order','list'] as const).map(mode=>({
      label:titles[mode],run:()=>show(mode),
      disabled:mode!=='list'&&(!state.available&&!state.canIsolate||mode==='item'&&!onMember),
    })));
  if(state.reason&&!state.canIsolate)anchor.title=String(state.reason);
  return anchor;
}
