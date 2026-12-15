import { sheetColumn, sheetRange } from '@mokrew/document/sheet-layout';
import { button, element, field, input, type MenuAction } from './dom.js';
import type { Fields, OfficeTools } from './office-ribbon.js';
import type { SheetSelection } from './office-workbench.js';
import type { RangePicker } from './sheet-page-setup.js';
import { lookupHeaders, planFormulaTool, type FormulaPlan, type FormulaRequest, type Operation, type Rule } from './sheet-formula-plan.js';

type Read=(request:Fields)=>Promise<Fields>;
type Batch=(commands:Fields[])=>Promise<void>;
type SelectItem=[string,string];
const operations:readonly [Operation,string,string][]=[
  ['condition','条件判断','Conditional results'],['stats','条件统计','Conditional summary'],
  ['evaluate','算式求值','Evaluate expressions'],['join','合并内容','Combine contents'],
  ['interval','计算日期差','Date difference'],['identity','提取身份信息','Extract ID details'],
  ['rank','计算排名','Calculate ranks'],['lookup','查找录入','Match and fill'],
];

export function sheetFormulaTools(tools:OfficeTools,active:()=>SheetSelection|undefined,read:Read,batch:Batch,pick?:RangePicker):MenuAction[] {
  const t=(zh:string,en:string)=>tools.label([zh,en]);
  return operations.map(([kind,zh,en])=>({label:t(zh,en),run:()=>tools.app.act(async()=>{
    const selection=active();
    if(!selection||(selection.ranges?.length??1)>1)throw new Error(t('请先选择一处数据区域','Select a single data range first'));
    openTool(t(zh,en),kind,selection);
  })}));

  function openTool(title:string,kind:Operation,selection:SheetSelection) {
    const sheet=selection.sheet,bounds=sheetRange(selection.range);
    if(!bounds)throw new Error(t('请选择一处数据区域','Select a range'));
    const {start,end}=bounds;
    const column=(index:number)=>sheetColumn(index)+start.row+(start.row===end.row?'':':'+sheetColumn(index)+end.row);
    const dialog=element('dialog','sheet-settings sheet-formula-tool');
    dialog.setAttribute('aria-label',title);
    dialog.style.inlineSize='min(390px,94vw)';
    if(kind!=='lookup')dialog.style.marginInlineEnd='12px';
    const body=element('div','sheet-local-body sheet-range-fields'),params=element('div','sheet-local-body');
    const report=element('div','muted'),preview=element('table','sheet-range-preview'),footer=element('div','sheet-settings-actions');
    report.setAttribute('role','status');
    report.style.overflowWrap='anywhere';
    const confirm=t('确定','OK'),next=t('下一步','Next'),cancel=t('取消','Cancel');
    const close=()=>{generation++;window.clearTimeout(timer);dialog.close();dialog.remove()};
    const cancelButton=button(cancel,close);
    const submit=button(confirm,()=>void apply(),undefined,'primary-button');
    const back=button(t('上一步','Back'),()=>{mapped=false;mapping.replaceChildren();columns=[];params.hidden=false;refresh()});
    const allow=input(t('覆盖输出区域已有数据','Replace existing output data'),'','checkbox');
    const warning=field(allow.placeholder,allow);
    const mapping=element('div','sheet-local-body');
    footer.append(back,cancelButton,submit);
    body.append(params,mapping,preview,report,warning);
    dialog.append(element('h3','',title),body,footer);
    let generation=0,timer=0,mapped=false,busy=false,current:FormulaPlan|undefined,columns:HTMLSelectElement[]=[];
    const rules:Array<()=>Rule>=[],parts=new Map<string,HTMLInputElement>();
    let source:HTMLInputElement|undefined,second:HTMLInputElement|undefined,option:HTMLSelectElement|undefined;
    let target:HTMLInputElement|undefined,mode:HTMLSelectElement|undefined,separator:HTMLInputElement|undefined,fallback:HTMLInputElement|undefined;

    function entry(parent:HTMLElement,label:string,initial=''){
      const control=input(label,initial);
      parent.append(field(label,control));
      return control;
    }
    function select(parent:HTMLElement,label:string,items:SelectItem[]){
      const control=element('select');
      control.setAttribute('aria-label',label);
      control.append(...items.map(([id,name])=>new Option(name,id)));
      parent.append(field(label,control));
      return control;
    }
    function range(parent:HTMLElement,name:string,initial:string,single=false) {
      const control=input(name,initial),row=field(name,control);
      if(pick) {
        const choose=button(t('从网格选择','Pick from grid')+' · '+name,()=>{
          const dock=element('div','sheet-setup-picker');
          dock.style.maxInlineSize='calc(100vw - 28px)';
          const value=input(name,control.value);value.readOnly=true;
          value.style.minInlineSize='0';
          const finish=(ok:boolean)=>{
            if(ok)control.value=value.value;
            restore?.();dock.remove();dialog.showModal();control.focus();refresh();
          };
          dock.append(value,button(confirm,()=>finish(true)),button(cancel,()=>finish(false)));
          document.body.append(dock);dialog.close();
          const restore=pick(v=>{
            const data=sheetRange(v);if(!data)return;
            const a=sheetColumn(data.start.column)+data.start.row,b=sheetColumn(data.end.column)+data.end.row;
            value.value=a+(single||a===b?'':':'+b);
          });
          if(!restore)finish(false);
        },'scan');
        const group=element('div','sheet-range-footer');
        control.style.flex='1';group.append(control,choose);row.append(group);
      }
      parent.append(row);return control;
    }
    function addRule(list:HTMLElement) {
      const panel=element('div','sheet-local-body');
      const area=range(panel,kind==='stats'?t('条件列','Criteria column'):t('条件单元格','Condition range'),column(start.column));
      const op=select(panel,t('比较符','Operator'),['=','<>','>','>=','<','<='].map(v=>[v,v]));
      const value=entry(panel,t('比较值','Compare with'));
      const result=kind==='condition'?entry(panel,t('满足结果','If true')):undefined;
      const rule=()=>({range:area.value,op:op.value,value:value.value,result:result?.value??''});
      if(rules.length)panel.append(button(t('删除条件','Remove condition'),()=>{
        rules.splice(rules.indexOf(rule),1);panel.remove();refresh();
      }));
      rules.push(rule);list.append(panel);
    }
    if(kind==='condition'||kind==='stats'){
      if(kind==='stats')option=select(params,t('计算方式','Calculation'),[
        ['sum',t('按条件求和','Sum')],['count',t('按条件计数','Count')],['average',t('按条件求平均','Average')]]);
      else params.append(element('small','muted',t('按顺序判断，返回首个满足条件的结果。例如成绩 ≥ 60 时填“通过”。','The first matching rule wins. For example, return Pass for a score ≥ 60.')));
      const list=element('div','sheet-local-body');addRule(list);
      params.append(list,button(t('添加条件','Add condition'),()=>{addRule(list);refresh()}));
      if(kind==='stats')source=range(params,t('计算区域','Calculation range'),column(end.column));
      else fallback=entry(params,t('不满足结果','Otherwise'));
    }else if(kind==='lookup'){
      source=range(params,t('查找表区域','Lookup table'),selection.range);
      second=range(params,t('录入表区域','Destination table'),'');
      params.append(element('small','muted',t('两表都需包含标题行。下一步将自动配对同名字段。','Include headers in both ranges. Matching fields will be paired automatically.')));
    }else if(kind==='join'){
      source=range(params,t('内容区域','Content range'),selection.range);
      option=select(params,t('组合方式','Group by'),[['row',t('整行合并','Rows')],['column',t('整列合并','Columns')],['all',t('全部合并','All cells')]]);
      separator=entry(params,t('间隔内容','Separator'));
    }else if(kind==='interval'){
      source=range(params,t('开始日期','Start dates'),column(start.column));
      second=range(params,t('结束日期','End dates'),column(Math.max(start.column+1,end.column)));
      option=select(params,t('计算单位','Units'),[['days',t('天','Days')],['weeks',t('整周','Whole weeks')],['months',t('整月','Whole months')],['years',t('整年','Whole years')]]);
    }else if(kind==='rank'){
      source=range(params,t('排名区域','Rank range'),column(start.column));
      option=select(params,t('排名顺序','Order'),[['desc',t('从大到小','Descending')],['asc',t('从小到大','Ascending')]]);
      mode=select(params,t('同名次是否占用排序','Ties'),[['skip',t('占用 · 1、2、2、4','Skip · 1, 2, 2, 4')],['dense',t('不占用 · 1、2、2、3','Dense · 1, 2, 2, 3')]]);
    }else{
      source=range(params,kind==='identity'?t('身份证号区域','ID number range'):t('文字算式区域','Expressions'),column(start.column));
      if(kind==='identity'){
        params.append(element('small','muted',t('仅在本机处理 18 位身份证文本。籍贯按号码前两位显示省级地区。','18-character IDs are processed locally. The first two digits identify the issuing province.')));
        for(const [key,label] of [['birth',t('出生日期','Birth date')],['gender',t('性别','Gender')],['age',t('年龄','Age')],['region',t('籍贯','Province')]] as const){
          const box=input(label,'','checkbox');box.checked=key==='birth';
          parts.set(key,box);params.append(field(label,box));
        }
      }else params.append(element('small','muted',t('支持数字、括号、加减乘除、乘方和百分号。','Use numbers, parentheses, arithmetic operators, powers and percentages.')));
      const positions:SelectItem[]=[['insert',t('在原位置后插入新列','Insert columns after source')],['custom',t('自定义输出位置','Custom location')]];
      if(kind==='evaluate')positions.splice(1,0,['overwrite',t('原位覆盖','Replace source')]);
      mode=select(params,t('输出方式','Output mode'),positions);
    }
    if(kind!=='lookup'){
      const offset=kind==='interval'&&start.column===end.column?2:1;
      target=range(params,t('输出位置','Output cell'),sheetColumn(end.column+offset)+start.row,true);
    }
    const check=()=>{
      if(active()?.sheet!==sheet)throw new Error(t('请切回原工作表','Return to the original sheet'));
    };
    const request=():FormulaRequest=>{
      const conditions=rules.map(get=>get());
      return {kind,range:(kind==='stats'&&option?.value==='count'?undefined:source?.value)??conditions[0]?.range??'',
        second:second?.value,target:target?.value??'',mode:mode?.value,option:option?.value,
        separator:separator?.value,rules:conditions,fallback:fallback?.value,
        parts:[...parts].filter(([,box])=>box.checked).map(([key])=>key),columns:columns.map(c=>Number(c.value))};
    };
    function show(plan:FormulaPlan){
      current=plan;
      preview.replaceChildren();
      for(const line of plan.preview.slice(0,8)){
        const row=preview.insertRow();
        for(const value of line){const cell=row.insertCell();cell.textContent=cell.title=value}
      }
      const summary=[plan.written+' '+t('个输出单元格','output cells')];
      if(plan.occupied)summary.push(plan.occupied+' '+t('格已有内容','already occupied'));
      if(plan.warnings.length)summary.push(...plan.warnings);
      report.textContent=summary.join(' · ');
      warning.hidden=!plan.occupied;
      submit.disabled=!plan.commands.length||Boolean(plan.occupied&&!allow.checked);
    }
    function refresh(){
      if(busy)return;
      const tick=++generation;
      current=undefined;allow.checked=false;warning.hidden=true;
      if(target)target.closest('label')!.hidden=['insert','overwrite'].includes(mode?.value??'');
      if(kind==='stats')source!.closest('label')!.hidden=option!.value==='count';
      const first=kind==='lookup'&&!mapped;
      back.hidden=!mapped;preview.replaceChildren();report.textContent='';
      submit.textContent=first?next:confirm;submit.setAttribute('aria-label',submit.textContent);
      submit.disabled=!first;
      window.clearTimeout(timer);
      if(first)return;
      timer=window.setTimeout(async()=>{
        try{
          check();
          const plan=await planFormulaTool(read,sheet,request(),t);
          if(tick===generation)show(plan);
        }catch(error){if(tick===generation)report.textContent=error instanceof Error?error.message:String(error)}
      },140);
    }
    async function mapFields(){
      const [a,b]=await lookupHeaders(read,sheet,[source!.value,second!.value],t);
      const options=(rows:typeof a):SelectItem[]=>rows!.map((item,i)=>[String(i),item.column+' · '+item.name]);
      const pairs=a!.map(h=>b!.findIndex(g=>h.name!==''&&h.name.trim().toLowerCase()===g.name.trim().toLowerCase()));
      const key=Math.max(0,pairs.findIndex(i=>i>=0));
      const match=Math.max(0,pairs[key]!);
      let from=pairs.findIndex((index,i)=>i!==key&&index>=0&&index!==match);
      if(from<0)from=key?0:1;
      const to=pairs[from]!>=0&&pairs[from]!==match?pairs[from]!:match?0:1;
      columns=[
        select(mapping,t('查找表键列','Source key'),options(a)),select(mapping,t('查找字段','Source value'),options(a)),
        select(mapping,t('录入表键列','Destination key'),options(b)),select(mapping,t('录入字段','Destination value'),options(b)),
      ];
      [key,from,match,to].forEach((index,i)=>columns[i]!.value=String(index));
      mode=select(mapping,t('录入方式','Write mode'),[['blanks',t('仅填空白','Fill empty cells')],['replace',t('完全覆盖','Overwrite matches')]]);
      mapped=true;params.hidden=true;
    }
    async function apply(){
      if(busy||submit.disabled)return;
      const first=kind==='lookup'&&!mapped;
      busy=true;submit.disabled=true;body.inert=true;back.disabled=true;cancelButton.disabled=true;
      try{
        check();
        if(first){await mapFields();return}
        const plan=await planFormulaTool(read,sheet,request(),t);
        check();
        if(!dialog.open)return;
        if(!current||JSON.stringify(plan)!==JSON.stringify(current)){
          allow.checked=false;show(plan);
          report.textContent=t('数据已变化，请重新确认。','Data changed. Review again. ')+report.textContent;
          return;
        }
        await batch(plan.commands);
        if(kind!=='lookup'){close();return}
        report.textContent=t('成功录入 ','Entries written ')+plan.written;
        footer.replaceChildren(button(t('完成','Done'),close,undefined,'primary-button'));
        params.remove();mapping.remove();
      }catch(error){report.textContent=error instanceof Error?error.message:String(error)}
      finally{
        busy=false;body.inert=false;back.disabled=false;cancelButton.disabled=false;
        if(first&&mapped)refresh();
        else if(first||current)submit.disabled=Boolean(current?.occupied&&!allow.checked);
      }
    }
    allow.oninput=()=>{if(current)show(current)};
    for(const parent of [params,mapping])parent.addEventListener('input',refresh);
    dialog.oncancel=event=>{event.preventDefault();if(!busy)close()};
    document.body.append(dialog);dialog.showModal();refresh();
  }
}
