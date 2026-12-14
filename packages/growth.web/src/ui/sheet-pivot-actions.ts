import { sheetColumn,sheetRange } from '@mokrew/document/sheet-layout';
import { button,element, type MenuAction } from './dom.js';
import { object,records,stringValue,type Caption,type Fields,type OfficeTools,type OfficeField } from './office-ribbon.js';
import type { SheetSelection } from './office-workbench.js';

const enabled=new WeakMap<HTMLElement,boolean>();
const colors=['#65798a','#3679af','#db753a','#7a7e85','#ce9a28','#4489b3','#56865b'];
export function pivotActions(tools:OfficeTools,sheet:Fields,target:SheetSelection,
  bridge:{read:(fields:Fields)=>Promise<Fields>;locate:(id:string,ref:string)=>void;drawingGrid:()=>HTMLElement|undefined}) {
  const table=records(sheet.pivotReports).find(report=>{
    const b=sheetRange(stringValue(report.reference));
    return b&&target.row>=b.start.row&&target.row<=b.end.row&&target.column>=b.start.column&&target.column<=b.end.column;
  })!;
  const b=sheetRange(stringValue(table.reference))!;
  const loc=object(table.location),p=object(table.presentation),style=object(p.style);
  const row=b.start.row+Number(loc.firstDataRow),col=b.start.column+Number(loc.firstDataColumn);
  const labels=target.column<col&&target.row>=row;
  const value=target.column>=col&&target.row>=row;
  const names=Array.isArray(table.names)?table.names.map(String):[];
  const group=labels?object(Array.isArray(table.hierarchy)?table.hierarchy[target.row-row]:undefined):{};
  const active=labels?group.field??table.rowField:value||table.columnField===null?table.valueField:table.columnField;
  const fieldName=names[Number(active)]??'';
  const base={sheetId:target.sheet,pivotId:table.id};
  const edit=(change:Fields)=>({...base,kind:'sheet.setPivotOptions',...change});
  const revise=(change:Fields,extra:Fields={})=>({...base,kind:'sheet.revisePivotFields',rowField:table.rowField,
    columnField:table.columnField,valueField:table.valueField,subtotal:table.subtotal,presentation:{...p,...change},...extra});
  const refresh=(update:Fields={})=>({...base,kind:'sheet.refreshPivotCache',...update});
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
  const current=element('output','sheet-current-field',fieldName||stringValue(table.name));
  current.title=label('活动字段','Active field')+' · '+target.cell;
  current.dataset.activePivotField=fieldName;
  const fields=tools.form(value?['值字段设置','Value field settings']:['字段设置','Field settings'],'settings',value?
    [{id:'subtotal',label:['汇总方式','Summarize values by'],value:stringValue(table.subtotal),type:'select',
      options:[['sum',['求和','Sum']],['average',['平均值','Average']],['count',['计数','Count']],['max',['最大值','Max']],['min',['最小值','Min']]]}]
    :[text('caption','自定义名称','Custom name',p.caption||fieldName),yesNo('all','无数据项','Items without data',p.showAll)],
    value?v=>revise({},{subtotal:v.subtotal}):labels||target.column===b.start.column?v=>revise({caption:v.caption,showAll:v.all==='1'}):undefined);
  const filters=(hide:boolean)=>tools.app.act(async()=>{
    const result=await bridge.read({view:'pivotFieldFilter',...base,cell:target.cell});
    if(result.error)throw new Error(String(result.error));
    const filters=records(result.fields).filter(f=>!hide||f.index===active).map(f=>({field:f.index,
      items:records(f.items).filter(item=>!hide||item.selected&&item.label!==target.value).map(i=>i.index)}));
    if(filters.length)await tools.dispatch({...base,kind:'sheet.filterPivotField',filters});
  });
  const hide=tools.action(['隐藏当前项','Hide selected item'],'eye-off',()=>filters(true),{disabled:!labels||!target.value||
    target.row===b.end.row&&p.columnGrandTotals!==false});
  const confirm=(anchor:HTMLElement,remove:boolean)=>tools.app.form(anchor,[
    {id:'check',label:label(remove?'移除当前报表和结果区域？':'清空当前报表的字段和结果？',remove?'Remove this report and its output?':'Clear all fields and results?'),
      value:String(table.name),type:'text'}],async v=>{
        if(v.check!==table.name)throw new Error(label('请核对报表名称','Check the report name'));
        await tools.dispatch(edit(remove?{remove:true}:{clear:true}));
      });
  let clear:HTMLButtonElement;
  clear=tools.menu(['清除','Clear'],'eraser',[
    {label:label('清除筛选','Clear filters'),disabled:!table.filtered,run:()=>filters(false)},
    {label:label('全部清除','Clear all'),run:()=>confirm(clear,false)}]);
  const grid=bridge.drawingGrid();
  const selectionEnabled=()=>grid?enabled.get(grid)!==false:true;
  const choose=(zh:string,en:string,ref:string):MenuAction=>({label:label(zh,en),get disabled(){return !selectionEnabled()},run:()=>bridge.locate(target.sheet,ref)});
  const range=(r:number,c:number,y=b.end.row,x=b.end.column)=>sheetColumn(c)+r+':'+sheetColumn(x)+y;
  const select=tools.menu(['选择','Select'],'mouse-pointer-2',[
    choose('标签和值','Labels and values',range(row,b.start.column)),
    choose('仅值','Values only',range(row,col)),
    choose('仅标签','Labels only',range(row,b.start.column,b.end.row,Math.max(b.start.column,col-1))),
    choose('整个数据透视表','Entire PivotTable',String(table.reference)),
    {label:label('启用选定内容','Enable selection'),get checked(){return selectionEnabled()},run:()=>{
      if(grid)enabled.set(grid,!selectionEnabled());
      bridge.locate(target.sheet,target.cell);
    }}]);
  const reportGroup=tools.group(['透视表','PivotTable'],tools.rows([rename],[options]));
  const hierarchy=Array.isArray(table.hierarchy);
  const drill=(collapse:boolean)=>{
    const ready=group.index!==undefined&&group.collapsed===!collapse&&table.showDrill!==false;
    const command={...base,kind:'sheet.setPivotGroupCollapsed',collapsed:collapse,rowIndex:group.index};
    return collapse?tools.command(['折叠字段','Collapse field'],'minus',ready?command:undefined):
      tools.menu(['展开字段','Expand field'],'plus',[
        tools.item([names[Number(group.child)]||'下一级字段',names[Number(group.child)]||'Next field'],ready?command:undefined)
      ]);
  };
  const expand=drill(false);
  expand.disabled=group.index===undefined||!group.collapsed||table.showDrill===false;
  const selection=sheetRange(target.range);
  const selectedRows=Array.isArray(table.rowLabels)&&selection&&selection.start.column===b.start.column&&selection.end.column===b.start.column?
    table.rowLabels.slice(Math.max(0,selection.start.row-row),selection.end.row-row+1).filter(x=>x!=null):[];
  const enabledGroup=labels&&!hierarchy&&!table.grouped&&!table.filtered;
  const grouping=tools.menu(['组合','Group'],'group',[
    {label:label('组合选定内容','Group selection'),disabled:!enabledGroup||selectedRows.length<2,run:()=>{
      tools.app.form(grouping,[{id:'name',label:label('组名称','Group name'),value:label('组合1','Group1')}],
        v=>tools.dispatch(revise({},{grouping:{field:table.rowField,unit:'selection',members:selectedRows.map(String),name:v.name}})));
    }},
    {label:label('数值分组','Numeric grouping'),disabled:!enabledGroup||!selectedRows.length||selectedRows.some(x=>typeof x!=='number'),run:()=>{
      tools.app.form(grouping,[{id:'step',label:label('步长','Interval'),value:'10',type:'number'}],
        v=>tools.dispatch(revise({},{grouping:{field:table.rowField,unit:'range',interval:Number(v.step)}})));
    }},
    tools.item(['取消组合','Ungroup'],table.grouped?revise({},{grouping:null}):undefined),
  ]);
  const fieldGroup=tools.group(['活动字段','Active field'],grouping,tools.rows([current],[fields,hide]),tools.rows([expand],[drill(true)]));
  const connections=records(table.connections);
  const connect=tools.action(['报表连接','Report connections'],'link',anchor=>{
    const panel=element('section','menu form-popover pivot-connections');
    panel.append(element('strong','',label('报表连接','Report connections')+' · '+table.name));
    const checks=connections.map(c=>{
      const row=element('label'),check=element('input');
      check.type='checkbox';check.checked=Array.isArray(c.refs)&&c.refs.includes(table.name);
      check.setAttribute('aria-label',String(c.name));
      row.append(check,document.createTextNode(String(c.name)));panel.append(row);
      return check;
    });
    panel.append(button(tools.app.tr('cancel'),()=>tools.app.popups.close(true)),button(tools.app.tr('confirm'),()=>tools.app.act(async()=>{
      await tools.dispatch({...base,kind:'sheet.setPivotConnections',
        connections:connections.map((c,i)=>({cachePart:c.cachePart,connected:checks[i]!.checked}))});
      tools.app.popups.close(true);
    }),undefined,'primary-button'));
    tools.app.popups.open(anchor,panel,true,false,'bottom');
  },{disabled:!connections.length});
  const dataGroup=tools.group(['透视表数据','PivotTable data'],connect,tools.command(['刷新','Refresh'],'refresh-cw',refresh()),
    tools.form(['更改数据源','Change data source'],'database',[text('reference','源区域','Source range',source.reference)],
      source.reference?v=>refresh({sourceRange:v.reference,isolate:true}):undefined));
  const calculation=pivotCalculationMenu(tools,table,base,labels&&Array.isArray(table.rowLabels)&&table.rowLabels[target.row-row]!=null);
  const reportActions=tools.group(['操作','Actions'],clear,select,calculation,
    tools.form(['移动透视表','Move PivotTable'],'move',[text('destination','目标首格','Destination',sheetColumn(b.start.column)+b.start.row)],
      v=>revise({},{destination:v.destination})),
    tools.action(['删除透视表','Delete PivotTable'],'trash-2',a=>confirm(a,true)));
  const show=tools.group(['显示','Show'],
    ...([['showDrill','加减按钮','Expand/collapse buttons','square-plus'],['showHeaders','字段标题','Field headers','list-filter']] as const)
      .map(([k,zh,en,icon])=>tools.command([zh,en],icon,edit({[k]:!table[k]}),{pressed:!!table[k]})));

  const choice=(zh:string,en:string,change:Fields,checked?:boolean):MenuAction=>({
    ...tools.item([zh,en],hierarchy&&change.summary?
      {...base,kind:'sheet.setPivotGroupCollapsed',summary:change.summary==='none'?'none':change.summaryTop?'top':'bottom'}:revise(change)),checked});
  const totals=(zh:string,en:string,r:boolean,c:boolean)=>choice(zh,en,{rowGrandTotals:r,columnGrandTotals:c},
    !!p.rowGrandTotals===r&&!!p.columnGrandTotals===c);
  const layout=tools.group(['布局','Layout'],
    tools.menu(['分类汇总','Subtotals'],'list-tree',[
      choice('不显示分类汇总','Do not show subtotals',{summary:'none'},p.summary==='none'),
      choice('在组底部显示所有分类汇总','Subtotals at bottom',{summary:'auto',summaryTop:false},p.summary!=='none'&&!p.summaryTop),
      choice('在组顶部显示所有分类汇总','Subtotals at top',{summary:'auto',summaryTop:true,layout:p.layout==='tabular'?'outline':p.layout},p.summary!=='none'&&!!p.summaryTop)]),
    tools.menu(['总计','Grand totals'],'sigma',[
      totals('对行和列禁用','Off for rows and columns',false,false),totals('对行和列启用','On for rows and columns',true,true),
      totals('仅对行启用','On for rows only',true,false),totals('仅对列启用','On for columns only',false,true)]),
    tools.menu(['报表布局','Report layout'],'panels-top-left',[
      choice('以压缩形式显示','Compact form',{layout:'compact'},p.layout==='compact'),
      choice('以大纲形式显示','Outline form',{layout:'outline'},p.layout==='outline'),
      choice('以表格形式显示','Tabular form',{layout:'tabular'},p.layout==='tabular'),
      choice('重复所有项目标签','Repeat item labels',{repeatLabels:true},!!p.repeatLabels),
      choice('不重复项目标签','Do not repeat item labels',{repeatLabels:false},!p.repeatLabels)]),
    tools.menu(['空行','Blank rows'],'rows-3',[
      choice('每项后插入空行','Insert blank line after each item',{insertBlankRow:true},!!p.insertBlankRow),
      choice('删除每项后的空行','Remove blank lines',{insertBlankRow:false},!p.insertBlankRow)]));
  const styleChange=(patch:Fields)=>revise({style:{...style,...patch}});
  const switches=([['showRowHeaders','行标题','Row headers'],['showColumnHeaders','列标题','Column headers'],
    ['showRowStripes','镶边行','Banded rows'],['showColumnStripes','镶边列','Banded columns']] as const).map(([id,zh,en])=>
      tools.command([zh,en],style[id]?'square-check':'square',styleChange({[id]:!style[id]}),{pressed:!!style[id],compact:true}));
  const tile=(name:string,n:number)=>{
    const control=button(name,()=>{tools.app.popups.close();tools.app.act(()=>tools.dispatch(styleChange({name})))},undefined,'pivot-style-tile');
    control.setAttribute('aria-pressed',String(name===style.name));
    control.style.setProperty('--pivot-tone',colors[n%7]!);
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
  for(let n=0;n<5;n++)gallery.append(tile('PivotStyleLight'+(15+n),n+14));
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

function pivotCalculationMenu(tools:OfficeTools,table:Fields,base:Fields,onMember:boolean){
  const state=object(table.calculations),fields=records(state.fields),items=records(state.items);
  const label=(zh:string,en:string)=>tools.label([zh,en]);
  const names=Array.isArray(table.names)?table.names.map(String):[];
  const rows=Array.isArray(table.rowLabels)?table.rowLabels.filter(n=>n!=null).map(String):[];
  const titles={field:label('计算字段','Calculated field'),item:label('计算项','Calculated item'),
    order:label('求解次序','Solve order'),list:label('列出公式','List formulas')};
  let anchor:HTMLButtonElement;
  const show=(mode:keyof typeof titles)=>{
    const panel=element('section','menu form-popover pivot-calculations');
    const close=()=>tools.app.popups.close(true);
    const apply=button(tools.app.tr('confirm'),()=>tools.app.act(async()=>{
      apply.disabled=true;
      try{
        await tools.dispatch({...base,kind:'sheet.setPivotCalculation',mode,
          ...(mode==='order'?{order:ordered.map(v=>v.index)}:{name:name.value,formula:formula.value})});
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
      if(!fields.length&&!items.length)panel.append(element('p','',stringValue(state.reason)||label('当前报表没有计算公式。','This report has no calculations.')));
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
        ordered.splice(i+by,0,ordered.splice(i,1)[0]!);
        render(i+by);
      }
      select.onchange=update;
      render(0);
      field(titles.order,select);
      const actions=element('div','pivot-calc-actions');
      actions.append(up,down);panel.append(actions);
    }else{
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
      disabled:mode!=='list'&&(!state.available||mode==='item'&&!onMember||mode==='order'&&!items.length),
    })));
  if(state.reason)anchor.title=String(state.reason);
  return anchor;
}
