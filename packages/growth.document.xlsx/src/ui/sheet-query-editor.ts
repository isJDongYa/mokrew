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
import { choiceSelect } from './sheet-inputs.js';
import { optionalField, itemAt } from '@mokrew/contracts/field-values';
import {sheetColumn,sheetLimits,sheetRange} from '@mokrew/document/sheet-layout';
import { button, element, field, icon, input, textButton } from '@mokrew/workbench/ui/elements';
import type { OfficeTools } from '@mokrew/document/ui/office-ribbon';
import {queryPivot,queryColumns,transformQuery,type QueryMatrix,type QueryPivot,type QueryStep,type QueryType} from './sheet-query-plan.js';

type QueryOrigin={sheetId:string;range:string};
export type QueryItem={name:string;matrix:QueryMatrix;steps?:QueryStep[];reload:()=>Promise<QueryMatrix>;unavailable?:string;
  origin?:QueryOrigin;connectionOnly?:boolean};
export type QueryResult={index:number;name:string;matrix:QueryMatrix;steps:QueryStep[];
  onlyConnection?:boolean;pivot?:QueryPivot;destination?:{sheetId:string;startCell:string};replacementConfirmed?:true};
type Placement=Pick<QueryResult,'destination'|'onlyConnection'|'pivot'|'replacementConfirmed'>;
type Config={
  items:QueryItem[];selectedItem?:number;existing?:QueryItem[];selectedExisting?:number;
  sheets:{id:string;name:string}[];
  output:(results:QueryResult[])=>Promise<void>;
  update?:(result:QueryResult)=>Promise<void>;
  add?:(kind:'file'|'folder'|'range')=>Promise<boolean>;
};
type Choice<T extends string = string>=[T,string];
type Label=(zh:string,en:string)=>string;
const explain=(e:unknown)=>e instanceof Error?e.message:String(e);

function select<T extends string>(name:string,choices:Choice<T>[],value?:string){
  const el=element('select');
  el.ariaLabel=name;
  for(const [key,label] of choices)el.add(new Option(label,key));
  if(value!==undefined)el.value=value;
  return choiceSelect(el, choices);
}
function infer(matrix:QueryMatrix,col:number):QueryType|'mixed'{
  let kind:QueryType|undefined;
  for(let i=1;i<matrix.length;i++){
    const v=itemAt(matrix, i)[col];
    if(v===null||v==='')continue;
    const next=typeof v==='boolean'?'boolean':typeof v==='number'?'number':'text';
    if(kind&&next!==kind)return 'mixed';
    kind=next;
  }
  return kind??'text';
}

function confirmReplacement(t:Label,address:string):Promise<boolean>{
  const dialog=element('dialog','sheet-settings sheet-query-confirm');
  dialog.setAttribute('role','alertdialog');
  const name=t('将删除已输出表格','Remove the previous output table');
  dialog.ariaLabel=name;
  const title=element('header','sheet-query-title');
  const warning=element('div','',t('切换输出方式或输出位置，会删除已输出的表格，是否继续？',
    'Changing the output type or location removes the previous table. Continue?'));
  const note=element('div','sheet-query-origin',t('点击“输出”后才会清除 ','Only cleared when you select Load: ')+address);
  dialog.setAttribute('aria-description',warning.textContent+' '+note.textContent);
  const actions=element('div','sheet-settings-actions');
  return new Promise(resolve=>{
    const done=(confirmed:boolean)=>{dialog.close();dialog.remove();resolve(confirmed)};
    const cancel=button(t('取消','Cancel'),()=>done(false));
    title.append(element('strong','',name),button(t('关闭','Close'),()=>done(false),'x'));
    actions.append(cancel,button(t('继续切换','Continue'),()=>done(true),undefined,'primary-button'));
    dialog.oncancel=e=>{e.preventDefault();done(false)};
    dialog.append(title,warning,note,actions);
    document.body.append(dialog);dialog.showModal();cancel.focus();
  });
}

function outputOptions(t:Label,queries:QueryResult[],sheets:Config['sheets'],submit:(locations:Placement[])=>Promise<void>,
    origin?:QueryOrigin){
  const dialog=element('dialog','sheet-settings sheet-query-output');
  dialog.ariaLabel=t('选择输出方式','Choose output');
  const cancel=t('取消','Cancel'),close=t('关闭','Close');
  const list=element('div','sheet-query-destinations');
  const head=element('div','sheet-query-destination');
  const heading=t('输出位置','Output location');
  const format=t('输出为','Output as');
  for(const name of [t('连接名称','Connection name'),format,heading])head.append(element('strong','',name));
  list.append(head);
  const read=queries.map(({name,matrix})=>{
    const row=element('div','sheet-query-destination');
    const type=select(format+' · '+name,[['table',t('表格','Table')],['pivot',t('透视表','PivotTable')],
      ['connection',t('仅创建连接','Only create connection')]]);
    const destinations:Choice[]=[['',t('新工作表','New worksheet')],...sheets.map(({id,name}):Choice=>[id,name])];
    let previous='';
    if(origin){
      const sheet=sheets.find(s=>s.id===origin.sheetId);
      const range=sheetRange(origin.range);
      if(!sheet||!range)throw Error(t('原输出区域不可用。','The original output range is unavailable.'));
      const point=(v:typeof range.start)=>'$'+sheetColumn(v.column)+'$'+v.row;
      previous="'"+sheet.name.replaceAll("'","''")+"'!"+point(range.start)+':'+point(range.end);
    }
    const choice=select(heading+' · '+name,destinations);
    const original=previous?new Option(previous,previous,true,true):undefined;
    if(original){choice.add(original,0);choice.selectedIndex=0}
    const start=input(t('起始单元格','Start cell')+' · '+name,'A1');
    start.hidden=true;
    const pivot=element('div','sheet-query-pivot-options');
    pivot.hidden=true;
    let selectedPivot:(()=>QueryPivot)|undefined;
    function configurePivot(){
      const defaults=queryPivot(matrix);
      const names:Choice[]=queryColumns(matrix[0]).map(name=>[name,name]);
      const fieldChoice=<T extends string>(label:string,choices:Choice<T>[],initial:string)=>{
        const selector=select(label+' · '+name,choices,initial);
        pivot.append(field(label,selector));
        return selector;
      };
      const rows=fieldChoice(t('行字段','Rows'),names,defaults.row);
      const columns=fieldChoice(t('列字段','Columns'),[['',t('无','None')],...names],'');
      const values=fieldChoice(t('值字段','Values'),names,defaults.value);
      const op=fieldChoice(t('值汇总方式','Summarize values by'),[
        ['sum',t('求和','Sum')],['average',t('平均值','Average')],['count',t('非空计数','Count')],
        ['countNums',t('数值计数','Count numbers')],['max',t('最大值','Maximum')],['min',t('最小值','Minimum')]],defaults.op);
      selectedPivot=()=>queryPivot(matrix,{row:rows.value,...optionalField('column', columns.value||undefined),
        value:values.value,op:op.selectedValue()});
    }
    let confirmed=false;
    const sync=()=>{
      message.textContent='';
      const keep=!!original&&type.value==='table'&&choice.selectedIndex===0;
      if(original){original.disabled=type.value!=='table';if(keep)confirmed=false}
      choice.disabled=type.value==='connection';
      start.hidden=keep||choice.disabled||!choice.value;
      // Converting an existing table creates an empty native report. Choose
      // its fields on the destination sheet after the user commits Load.
      pivot.hidden=type.value!=='pivot'||!!original;
      if(!pivot.hidden&&!selectedPivot){
        try{configurePivot()}
        catch(e){message.textContent=name+' · '+explain(e)}
      }
    };
    if(original){
      const reset=()=>{
        type.value='table';choice.selectedIndex=0;sync();
      };
      const change=async()=>{
        const nextType=type.value,nextTarget=choice.selectedIndex;
        if(nextType==='table'&&nextTarget===0){reset();return}
        if(!confirmed){
          reset();
          if(!await confirmReplacement(t,previous))return;
          confirmed=true;
          type.value=nextType;
        }
        // Changing the type initially proposes a new sheet. No table is
        // released until the final Load action and its atomic transaction.
        choice.selectedIndex=nextTarget||1;
        sync();
      };
      type.onchange=()=>type.value==='table'?reset():void change();
      choice.onchange=()=>void change();
    }else type.onchange=choice.onchange=sync;
    const column=element('div');
    column.append(choice,start);
    row.append(element('span','',name),type,column,pivot);list.append(row);
    return ():Placement=>{
      const result:Placement={};
      if(original){
        if(type.value==='table'&&choice.selectedIndex===0)return result;
        if(!confirmed)throw Error(t('请先确认切换输出方式。','Confirm the output change first.'));
        result.replacementConfirmed=true;
      }
      if(type.value==='connection')return {...result,onlyConnection:true};
      if(type.value==='pivot'){
        if(!original&&!selectedPivot)configurePivot();
        if(!original && !selectedPivot)throw new Error('Missing query pivot source');
        result.pivot=original || !selectedPivot?queryPivot(matrix):selectedPivot();
      }
      if(!choice.value)return result;
      const ref=sheetRange(start.value.trim());
      if(!ref||ref.sheet||ref.start.row!==ref.end.row||ref.start.column!==ref.end.column||
        ref.start.column>sheetLimits.columns||ref.start.row>sheetLimits.rows){
        start.focus();throw Error(t('请输入有效的起始单元格。','Enter a valid starting cell.'));
      }
      if(origin&&choice.value===origin.sheetId){
        const prior=sheetRange(origin.range);
        if (!prior) throw new Error('Invalid query range');
        const rows=result.pivot?18:matrix.length,cols=result.pivot?3:itemAt(matrix, 0).length;
        if(ref.start.row<=prior.end.row&&ref.start.column<=prior.end.column&&
          ref.start.row+rows>prior.start.row&&ref.start.column+cols>prior.start.column){
          start.focus();throw Error(t('请选取与原表不重叠的空白区域。','Choose empty cells outside the previous output table.'));
        }
      }
      return {...result,destination:{sheetId:choice.value,startCell:sheetColumn(ref.start.column)+ref.start.row}};
    };
  });
  let busy=false;
  const closeDialog=()=>{if(!busy){dialog.close();dialog.remove()}};
  const message=element('div','sheet-query-warning');
  message.setAttribute('role','status');
  const actions=element('div','sheet-settings-actions');
  actions.append(button(cancel,closeDialog),button(t('输出','Load'),async()=>{
    if(busy)return;
    message.textContent='';
    try{
      const positions=read.map(get=>get());
      busy=true;dialog.inert=true;
      await submit(positions);
      dialog.close();dialog.remove();
    }catch(e){message.textContent=explain(e)}
    finally{dialog.inert=false;busy=false}
  },undefined,'primary-button'));
  const title=element('header','sheet-query-title');
  title.append(element('strong','',dialog.ariaLabel),button(close,closeDialog,'x'));
  dialog.oncancel=e=>{e.preventDefault();closeDialog()};
  dialog.append(title,list,message,actions);
  document.body.append(dialog);dialog.showModal();
}

export function openQueryEditor(tools:OfficeTools,config:Config):void{
  const t:Label=(zh,en)=>tools.label([zh,en]);
  type Draft = QueryItem & {index:number; existing:boolean; steps:QueryStep[]; initial:string; when:Date; manual:boolean; selected:number; page:number; view:number|undefined};
  const prepare=(query:QueryItem,index:number,existing:boolean):Draft=>({
    ...query,index,existing,steps:structuredClone(query.steps??[]),initial:JSON.stringify(query.steps??[]),
    when:new Date(),manual:false,selected:0,page:0,view:undefined
  });
  const original=(config.existing??[]).map((q,index)=>prepare(q,index,true));
  const additions=config.items.map((q,index)=>prepare(q,index,false));
  const items=[...original,...additions];
  type Item=typeof items[number];
  const changed=(item:Item)=>item.initial!==JSON.stringify(item.steps);
  const editor=element('dialog','sheet-settings sheet-query-editor');
  editor.ariaLabel=t('查询编辑器','Query editor');
  const title=element('header','sheet-query-title');
  const toolbar=element('div','sheet-query-toolbar');
  const body=element('div','sheet-query-body');
  const sources=element('aside','sheet-query-list');
  const middle=element('div','sheet-query-middle');
  const viewport=element('div','sheet-query-view');
  const pager=element('div','sheet-query-pager');
  const right=element('aside','sheet-query-steps');
  const status=element('div','sheet-query-warning');status.setAttribute('role','status');
  let active=config.selectedExisting!==undefined&&original[config.selectedExisting]?config.selectedExisting:
    additions.length?original.length+(additions[config.selectedItem??0]?.index??0):0;
  let busy=false,valid=true,collapsed=false;
  let preview:QueryMatrix=[];
  const current=()=>itemAt(items, active);
  const columns=()=>queryColumns(preview[0]);
  const column=()=>itemAt(columns(), current().selected);
  const types:Choice<QueryType|'mixed'>[]=[['mixed',t('混合','Mixed')],['text',t('文本','Text')],['number',t('数字','Number')],
    ['integer',t('整数','Whole number')],['boolean',t('逻辑值','Boolean')],['date',t('日期','Date')]];
  const type=select(t('数据类型','Data type'),types);
  itemAt(type.options, 0).disabled=true;
  const control=(name:string,glyph:string,action:()=>void)=>textButton(name,action,glyph);
  const cancel=t('取消','Cancel'),ok=t('确定','OK'),close=t('关闭','Close');
  const closeEditor=()=>{if(!busy){editor.close();editor.remove()}};
  const outputMenu=element('div','sheet-query-load-menu');outputMenu.hidden=true;
  const load=control(t('输出数据','Load data'),'log-out',()=>{
    outputMenu.hidden=!outputMenu.hidden;
    load.setAttribute('aria-expanded',String(!outputMenu.hidden));
  });
  const outputGroup=element('div','sheet-query-load');
  const hideOutput=()=>{outputMenu.hidden=true;load.setAttribute('aria-expanded','false')};
  const addMenu=element('div','sheet-query-add-menu');
  addMenu.hidden=true;
  const addSource=control(t('获取数据','Get data'),'plus',()=>{
    addMenu.hidden=!addMenu.hidden;
    addSource.setAttribute('aria-expanded',String(!addMenu.hidden));
  });
  addSource.classList.add('sheet-query-add');
  addSource.append(icon('chevron-down'));
  const hideAdd=()=>{addMenu.hidden=true;addSource.setAttribute('aria-expanded','false')};
  async function add(kind:'file'|'folder'){
    if(!config.add||busy)return;
    hideAdd();busy=true;
    try{
      if(await config.add(kind)){editor.close();editor.remove()}
    }catch(e){status.textContent=explain(e)}
    finally{busy=false}
  }
  addMenu.append(control(t('从文件获取(F)…','From File…'),'file',()=>void add('file')),
    control(t('从文件夹获取(J)…','From Folder…'),'folder',()=>void add('folder')));
  const check=()=>{
    if(busy)return;
    hideOutput();closeEditor();
  };
  editor.oncancel=event=>{
    event.preventDefault();
    if(!outputMenu.hidden)hideOutput();else if(!addMenu.hidden)hideAdd();else check();
  };
  editor.addEventListener('pointerdown',e=>{
    if(!(e.target instanceof Node))return;
    if(!outputGroup.contains(e.target))hideOutput();
    if(!addMenu.contains(e.target)&&!addSource.contains(e.target))hideAdd();
  });
  title.append(element('strong','',editor.ariaLabel),button(t('切换窗口大小','Toggle size'),()=>editor.classList.toggle('expanded'),'square'),
    button(close,check,'x'));
  function result(item:Item):QueryResult{
    const steps=structuredClone(item.steps);
    return {index:item.index,name:item.name,matrix:transformQuery(item.matrix,steps),steps};
  }
  async function output(locations:Placement[]){
    if(busy)throw Error(t('请等待当前操作完成。','Wait for the current operation.'));
    busy=true;editor.inert=true;
    try{
      const results=additions.map((item,index)=>{
        const base=result(item);
        const {matrix}=base;
        const placement=locations[index];
        const destination=placement?.destination;
        if(destination&&!placement.pivot){
          const range=sheetRange(destination.startCell);
          if (!range) throw new Error('Invalid query destination');
          if(range.start.row+matrix.length-1>sheetLimits.rows||range.start.column+itemAt(matrix, 0).length-1>sheetLimits.columns)
            throw Error(item.name+t(' 的结果超出工作表范围。',' exceeds the worksheet bounds.'));
        }
        return {...base,...placement};
      });
      await config.output(results);
      editor.close();editor.remove();
    }finally{editor.inert=false;busy=false}
  }
  async function updateExisting(query:QueryResult){
    if(busy||!config.update||!current().existing)return;
    busy=true;editor.inert=true;
    try{
      await config.update(query);
      editor.close();editor.remove();
    }finally{busy=false;editor.inert=false}
  }
  const newSheet=button(t('输出到新工作表','Load to new worksheet'),()=>{
    hideOutput();void output([]).catch((error: unknown)=>{status.textContent=explain(error)});
  });
  outputMenu.append(newSheet,button(t('其他输出方式','Other output options'),()=>{
    hideOutput();
    try{
      const item=current();
      if(item.existing){
        if(!item.origin||!config.update)return;
        const query=result(item);
        outputOptions(t,[query],config.sheets,([placement])=>updateExisting({...query,...placement}),item.origin);
      }else outputOptions(t,additions.map(result),config.sheets,output);
    }catch(e){status.textContent=explain(e)}
  }));
  const update=control(t('更新原表','Update original table'),'save',async()=>{
    try{await updateExisting(result(current()))}
    catch(e){status.textContent=explain(e)}
  });
  outputGroup.append(load,update,outputMenu);
  async function refresh(manual=true){
    if(busy)return;
    const item=current();
    busy=true;editor.inert=true;status.textContent=t('正在更新预览…','Refreshing preview…');
    try{
      const raw=await item.reload();
      transformQuery(raw,[]);
      item.matrix=raw;item.manual=manual;item.when=new Date();item.page=0;item.view=undefined;
      render();
    }catch(e){status.textContent=(item.matrix.length?t('未更新，保留原预览。','Previous preview retained. '):'')+explain(e)}
    finally{busy=false;editor.inert=false}
  }
  const captions:Record<QueryStep['kind'],string>={
    type:t('修改列类型','Changed type'),rename:t('重命名列','Rename column'),move:t('移动列','Move column'),
    remove:t('删除列','Remove columns'),keep:t('保留列','Keep columns'),sort:t('排序','Sort'),filter:t('筛选','Filter'),
    replace:t('替换值','Replace values'),rows:t('行操作','Row selection'),nonempty:t('删除空白行','Remove blank rows'),
    unique:t('删除重复行','Remove duplicates'),promote:t('提升表头','Use first row as headers'),
    demote:t('降级表头','Use headers as first row'),fill:t('填充','Fill'),format:t('格式','Format'),
    transpose:t('转置','Transpose'),copy:t('重复列','Duplicate column'),split:t('拆分列','Split column'),
    merge:t('合并列','Merge columns'),calculate:t('自定义列','Custom column'),condition:t('条件列','Conditional column'),
    group:t('分组聚合','Group by'),pivot:t('透视列','Pivot column'),unpivot:t('逆透视','Unpivot'),
  };
  function change(step:QueryStep){
    const item=current();
    if(!valid||item.view!==undefined||item.unavailable)return;
    const next=[...item.steps,step];
    const matrix=transformQuery(item.matrix,next);
    item.steps=next;item.view=undefined;item.page=0;
    const focus=step.kind==='move'?step.column:'name' in step?step.name:undefined;
    if(focus)item.selected=Math.max(0,itemAt(matrix, 0).indexOf(focus));
    render(matrix);
  }
  function attempt(step:QueryStep){
    try{change(step)}
    catch(e){status.textContent=explain(e);selectColumn(current().selected)}
  }
  type Parameter=HTMLInputElement|HTMLSelectElement;
  function prompt(name:string,controls:Parameter[],step:()=>QueryStep){
    const dialog=element('dialog','sheet-settings sheet-query-action');
    dialog.ariaLabel=name;
    const form=element('form');
    const error=element('div','sheet-query-warning');error.setAttribute('role','status');
    const actions=element('div','sheet-settings-actions');
    const confirm=button(ok,()=>{},undefined,'primary-button');confirm.type='submit';
    actions.append(button(cancel,()=>dialog.close()),confirm);
    form.append(element('strong','',name),...controls.map(el=>field(el.ariaLabel??'',el)),error,actions);
    form.onsubmit=e=>{
      e.preventDefault();
      try{change(step());dialog.close()}
      catch(ex){error.textContent=explain(ex)}
    };
    dialog.onclose=()=>dialog.remove();
    dialog.append(form);document.body.append(dialog);dialog.showModal();
    controls[0]?.focus();
  }
  const actions:HTMLButtonElement[]=[];
  function action(zh:string,en:string,glyph:string,run:()=>void){
    const b=control(t(zh,en),glyph,run);actions.push(b);return b;
  }
  const other=(caption:string,exclude=false)=>select(caption,columns().filter(name=>!exclude||name!==column()).map(name=>[name,name]));
  function filter(){
    const test=select(t('筛选条件','Filter condition'),[['contains',t('包含','Contains')],['equals',t('等于','Equals')],
      ['different',t('不等于','Does not equal')],['above',t('大于','Greater than')],['below',t('小于','Less than')],
      ['empty',t('为空','Is blank')],['nonempty',t('不为空','Not blank')]]);
    const value=input(t('筛选值','Filter value'));
    test.onchange=()=>value.disabled=['empty','nonempty'].includes(test.value);
    prompt(captions.filter,[test,value],()=>({kind:'filter',column:column(),test:test.selectedValue(),value:value.value}));
  }
  function rows(remove:boolean){
    const top=remove?'removeTop':'keepTop',bottom=remove?'removeBottom':'keepBottom';
    const extras:Choice[]=remove?[['nonempty',captions.nonempty],['unique',captions.unique]]:[];
    const direction=select(t('行范围','Rows'),[[top,t('前几行','Top rows')],[bottom,t('后几行','Bottom rows')],
      ...extras]);
    const count=input(t('行数','Number of rows'),'1','number');count.min='0';count.required=true;
    direction.onchange=()=>count.disabled=['nonempty','unique'].includes(direction.value);
    prompt(remove?t('删除行','Remove rows'):t('保留行','Keep rows'),[direction,count],()=>{
      if(direction.value==='nonempty')return {kind:'nonempty'};
      if(direction.value==='unique')return {kind:'unique',columns:[column()]};
      return {kind:'rows',action:direction.value===top?top:bottom,count:count.valueAsNumber};
    });
  }
  function rename(copy=false){
    const name=input(t('列名','Column name'),column()+(copy?t(' 副本',' copy'):''));
    prompt(copy?captions.copy:captions.rename,[name],()=>({kind:copy?'copy':'rename',column:column(),name:name.value}));
    name.select();
  }
  function group(...children:HTMLElement[]){
    const group=element('div','sheet-query-tools');
    group.append(...children);toolbar.append(group);
  }
  const reload=control(t('立即更新','Refresh now'),'refresh-cw',()=>void refresh());
  const steps=control(t('步骤窗格','Steps pane'),'panel-right',()=>{
    right.hidden=!right.hidden;
    steps.setAttribute('aria-pressed',String(!right.hidden));
  });
  steps.setAttribute('aria-pressed','true');
  type.onchange=()=>{const kind=type.selectedValue();if(kind!=='mixed')attempt({kind:'type',column:column(),type:kind})};
  toolbar.append(outputGroup,reload);
  group(type,action('重命名','Rename','pencil',()=>rename()));
  group(action('提升表头','Promote headers','arrow-up-from-line',()=>attempt({kind:'promote'})),
    action('降级表头','Demote headers','arrow-down-from-line',()=>attempt({kind:'demote'})));
  group(action('移动列','Move column','move-horizontal',()=>{
    const way=select(t('移动到','Move to'),[['left',t('向左','Left')],['right',t('向右','Right')],['first',t('最前','First')],['last',t('最后','Last')]]);
    prompt(captions.move,[way],()=>({kind:'move',column:column(),to:way.selectedValue()}));
  }),action('删除列','Remove column','columns-2',()=>attempt({kind:'remove',columns:[column()]})));
  group(action('保留行','Keep rows','rows-3',()=>rows(false)),action('删除行','Remove rows','list-minus',()=>rows(true)));
  group(action('排序','Sort','arrow-down-wide-narrow',()=>{
    const order=select(t('排序方式','Order'),[['asc',t('升序','Ascending')],['desc',t('降序','Descending')]]);
    prompt(captions.sort,[order],()=>({kind:'sort',column:column(),descending:order.value==='desc'}));
  }),action('筛选','Filter','filter',filter));
  group(action('替换值','Replace values','replace',()=>{
    const find=input(t('查找值','Find')),replacement=input(t('替换为','Replace with'));
    prompt(captions.replace,[find,replacement],()=>({kind:'replace',column:column(),find:find.value,replacement:replacement.value}));
  }),action('填充','Fill','arrow-down-to-line',()=>{
    const way=select(t('填充方向','Direction'),[['down',t('向下','Down')],['up',t('向上','Up')]]);
    prompt(captions.fill,[way],()=>({kind:'fill',column:column(),direction:way.value==='up'?'up':'down'}));
  }));
  group(action('重复列','Duplicate column','copy',()=>rename(true)),action('拆分列','Split column','split',()=>{
    const delimiter=input(t('分隔符','Delimiter'),',');
    prompt(captions.split,[delimiter],()=>({kind:'split',column:column(),delimiter:delimiter.value}));
  }));
  const newName=(value:string)=>input(t('新列名称','New column name'),value);
  group(action('合并列','Merge columns','combine',()=>{
    const next=other(t('合并到所选列','Merge with'),true);
    const delimiter=input(t('分隔符','Delimiter'),' ');
    const name=newName(t('已合并','Merged'));
    prompt(captions.merge,[next,delimiter,name],()=>({kind:'merge',columns:[column(),next.value],delimiter:delimiter.value,name:name.value}));
  }),action('格式','Format','case-sensitive',()=>{
    const rule=select(t('文本转换','Format'),[['trim',t('删除首尾空格','Trim')],['upper',t('大写','Uppercase')],['lower',t('小写','Lowercase')]]);
    prompt(captions.format,[rule],()=>({kind:'format',column:column(),style:rule.selectedValue()}));
  }));
  group(action('自定义列','Custom column','square-function',()=>{
    const op=select(t('运算符','Operator'),(['+','-','*','/'] as const).map(c=>[c,c]));
    const operand=other(t('右侧列','Right operand'));
    const name=newName(t('自定义','Custom'));
    prompt(captions.calculate,[op,operand,name],()=>({kind:'calculate',column:column(),other:operand.value,
      op:op.selectedValue(),name:name.value}));
  }),action('条件列','Conditional column','list-checks',()=>{
    const equals=input(t('等于','Equals')),yes=input(t('则输出','Then')),no=input(t('否则输出','Else'));
    const name=newName(t('条件','Condition'));
    prompt(captions.condition,[equals,yes,no,name],()=>({kind:'condition',column:column(),equals:equals.value,yes:yes.value,no:no.value,name:name.value}));
  }));
  group(action('分组聚合','Group by','group',()=>{
    const summary=select(t('聚合方式','Aggregate'),[['count',t('计数','Count')],['sum',t('求和','Sum')],
      ['average',t('平均值','Average')],['min',t('最小值','Minimum')],['max',t('最大值','Maximum')]]);
    const value=other(t('聚合列','Value column')),name=newName(t('结果','Result'));
    prompt(captions.group,[summary,value,name],()=>({kind:'group',column:value.value,by:column(),
      op:summary.selectedValue(),name:name.value}));
  }),action('转置','Transpose','rotate-cw',()=>attempt({kind:'transpose'})));
  group(action('透视列','Pivot column','table-properties',()=>{
    const value=other(t('值列','Value column'),true);
    prompt(captions.pivot,[value],()=>({kind:'pivot',column:column(),value:value.value}));
  }),action('逆透视','Unpivot','table-2',()=>{
    const header=input(t('属性列名','Attribute'),t('属性','Attribute'));
    const value=input(t('值列名','Value'),t('值','Value'));
    prompt(captions.unpivot,[header,value],()=>({kind:'unpivot',columns:columns().filter(name=>name!==column()),attribute:header.value,value:value.value}));
  }));
  toolbar.append(steps);
  function selectColumn(col:number){
    const item=current();
    item.selected=col;
    viewport.querySelectorAll<HTMLElement>('th[data-index]').forEach(el=>el.setAttribute('aria-selected',String(Number(el.dataset.index)===col)));
    const names=columns();
    const declared=item.steps.slice(0,item.view).findLast(step=>step.kind==='type'&&step.column===names[col]);
    type.value=declared?.kind==='type'?declared.type:infer(preview,col);
  }
  function showGrid(){
    const item=current();
    const matrix=preview;
    const count=matrix.length-1;
    const size=100;
    const pages=Math.max(1,Math.ceil(count/size));
    item.page=Math.min(item.page,pages-1);
    const first=item.page*size+1;
    const table=element('table','sheet-query-grid');
    const head=table.createTHead().insertRow();
    head.append(element('th'));
    for(const [i,name] of columns().entries()){
      const th=element('th');
      th.dataset.index=String(i);
      const key=button(t('选择列 · ','Select column · ')+name,()=>selectColumn(i));
      const kind=infer(matrix,i);
      const glyph=kind==='text'?'A':kind==='boolean'?'T/F':kind==='mixed'?'A¹':'123';
      key.replaceChildren(element('small','muted',glyph),element('span','',name));
      key.title=name;
      const context=button(t('筛选 · ','Filter · ')+name,()=>{selectColumn(i);filter()},'chevron-down');
      th.append(key,context);head.append(th);
      key.ondblclick=()=>{if(valid&&item.view===undefined)rename()};
      context.disabled=!valid||item.view!==undefined;
    }
    const rows=table.createTBody();
    for(let i=first;i<first+size&&i<=count;i++){
      const tr=rows.insertRow();
      tr.append(element('th','',String(i)));
      itemAt(matrix, i).forEach((value,j)=>{
        const td=tr.insertCell();
        td.textContent=td.title=value===null?'null':String(value);
        td.dataset.kind=value===null?'null':typeof value;
        td.onclick=()=>{
          selectColumn(j);
          table.querySelector('td[aria-selected]')?.removeAttribute('aria-selected');
          td.setAttribute('aria-selected','true');
        };
      });
    }
    const prev=button(t('上一页','Previous page'),()=>{item.page--;showGrid()},'chevron-left');
    const next=button(t('下一页','Next page'),()=>{item.page++;showGrid()},'chevron-right');
    prev.disabled=item.page===0;next.disabled=item.page===pages-1;
    const countLabel=t(columns().length+' 列　'+count+' 行',columns().length+' columns, '+count+' rows');
    pager.replaceChildren(element('span','',countLabel));
    if(pages>1)pager.append(prev,element('span','',(item.page+1)+' / '+pages),next);
    viewport.replaceChildren(table);viewport.scrollTop=0;
    selectColumn(Math.min(item.selected,columns().length-1));
    table.querySelector('tbody td')?.setAttribute('aria-selected','true');
  }
  function activate(index:number){
    if(busy)return;
    active=index;
    render();
    const item=current();
    if(item&&!item.matrix.length&&!item.unavailable)void refresh(false);
  }
  function showList(){
    hideOutput();hideAdd();
    const header=element('header','sheet-query-title');
    const left=element('strong','',t('连接','Connections')+'('+items.length+')');
    const toggle=button(collapsed?t('展开连接','Show connections'):t('收起连接','Collapse connections'),()=>{
      collapsed=!collapsed;showList();
    },collapsed?'chevron-right':'chevron-left');
    sources.classList.toggle('collapsed',collapsed);
    if(collapsed){sources.replaceChildren(toggle);return}
    header.append(left,toggle);
    sources.replaceChildren(header);
    if(config.add)sources.append(addSource,addMenu);
    for(const [i,source] of items.entries()){
      const tab=control(source.name,'table-2',()=>activate(i));
      tab.dataset.kind=source.existing?'existing':'new';
      tab.classList.toggle('changed',changed(source));
      tab.setAttribute('aria-pressed',String(i===active));tab.title=source.name;
      sources.append(tab);
    }
    const selected=sources.querySelector<HTMLElement>('[aria-pressed=true]');
    if(selected&&selected.offsetTop+selected.offsetHeight>sources.clientHeight+sources.scrollTop)
      sources.scrollTop=selected.offsetTop+selected.offsetHeight-sources.clientHeight;
  }
  function render(matrix?:QueryMatrix){
    const item=current();
    showList();
    load.hidden=!!item?.existing&&(!item.origin||!config.update);
    newSheet.hidden=!!item?.existing;update.hidden=!item?.existing||!!item.connectionOnly;
    reload.disabled=!item||!!item.unavailable;
    steps.disabled=!item;
    status.textContent=item?.unavailable??(item?.connectionOnly?
      t('仅创建连接，可更新预览。此查询没有输出表。','Connection only. Refresh the preview without loading a table.'):'');
    valid=!!item&&!item.unavailable&&!item.connectionOnly&&!!item.matrix.length;
    preview=[];
    if(item?.matrix.length){
      try{
        // An unavailable source has only the last saved output, which already
        // includes the transformations. Never replay those steps over it.
        preview=matrix??transformQuery(item.matrix,item.unavailable?[]:item.steps.slice(0,item.view));
      }catch(e){
        valid=false;status.textContent=explain(e);
        try{preview=transformQuery(item.matrix,[])}catch{preview=[]}
      }
    }
    const historical=item?.view!==undefined;
    if(historical&&valid)status.textContent=t('正在预览所选步骤。单击最后一步返回最终结果。','Previewing this step. Select the last step to return.');
    for(const node of [...actions,type])node.disabled=!valid||historical;
    load.disabled=!valid||historical;
    update.disabled=!valid||historical||!config.update;
    if(preview.length)showGrid();
    else{
      type.value='text';
      const empty=element('div','sheet-query-empty');
      empty.append(icon('file-text'),element('span','',t('暂无数据','No data')));
      viewport.replaceChildren(empty);
      pager.replaceChildren(element('span','',t('0 列　0 行','0 columns, 0 rows')));
    }
    if(!item){right.hidden=true;return}
    right.hidden=steps.getAttribute('aria-pressed')!=='true';
    const updated=element('div','sheet-query-updated');
    const stamp=element('time','',item.when.toLocaleString()+'　'+(item.manual?t('手动更新','Manual refresh'):t('最新','Current')));
    stamp.dateTime=item.when.toISOString();
    if(item.unavailable||!item.matrix.length){
      stamp.removeAttribute('datetime');
      stamp.textContent=item.unavailable?t('已保存的结果','Saved result'):t('尚未更新','Not refreshed');
    }
    const refreshButton=control(t('更新当前预览','Refresh current preview'),'refresh-cw',()=>void refresh());
    refreshButton.disabled=reload.disabled;
    updated.append(stamp,refreshButton);
    const stepsTitle=element('header','sheet-query-title');
    stepsTitle.append(element('strong','',t('步骤窗格','Steps pane')),button(t('隐藏步骤窗格','Hide steps pane'),()=>steps.click(),'x'));
    const applied=element('div','sheet-query-history');
    function inspect(index:number){
      item.view=index===item.steps.length?undefined:index;
      item.page=0;render();
    }
    const source=button(t('源','Source'),()=>inspect(0));
    source.disabled=!!item.unavailable||!item.matrix.length;
    source.setAttribute('aria-pressed',String((item.view??item.steps.length)===0));
    applied.append(source);
    for(const [i,step] of item.steps.entries()){
      const entry=element('div');
      const caption=captions[step.kind]+('column' in step?' · '+step.column:'');
      const detail=button(caption,()=>inspect(i+1));
      detail.title=caption;
      detail.setAttribute('aria-pressed',String((item.view??item.steps.length)===i+1));
      const remove=button(t('删除步骤 · ','Remove step · ')+(i+1),()=>{
        item.steps.splice(i,1);item.view=undefined;item.page=0;render();
      },'x');
      detail.disabled=source.disabled;
      remove.disabled=source.disabled||!!item.connectionOnly;
      entry.append(detail,remove);applied.append(entry);
    }
    right.replaceChildren(stepsTitle,element('strong','',t('最近更新','Last refreshed')),updated,
      element('strong','',t('已执行步骤','Applied steps')),applied);
  }
  middle.append(viewport,pager);
  body.append(sources,middle,right);
  editor.append(title,toolbar,body,status);
  tools.app.popups.closeAll();
  document.body.append(editor);editor.showModal();
  activate(active);
}
