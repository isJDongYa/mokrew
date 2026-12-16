import {button,element,icon,input} from './dom.js';
import {officeLabel,type Caption} from './office-ribbon.js';
import type {Workbench} from './web.js';

type Axis='row'|'column'|'value';
type Field={index:number;name:string;numeric:boolean};
export type QueryReport={
  id:string;name:string;range:string;records:number;fields:Field[];query:true;digest:string;
  rows:number|null;columns:number|null;values:number|null;subtotal:string;
};
type Layout=Record<Axis,number|null>&{subtotal:string};

export function mountQueryPivot(app:Workbench,panel:HTMLElement,model:QueryReport,close:()=>void,
    save:(layout:Layout)=>Promise<void>,signal:AbortSignal){
  const t=(zh:string,en:string)=>officeLabel(app,[zh,en] as Caption);
  const layout:Layout={row:model.rows,column:model.columns,value:model.values,subtotal:model.subtotal};
  const axes:[Axis,string][]=[['column',t('列','Columns')],['row',t('行','Rows')],['value',t('值','Values')]];
  const operations=[['sum',t('求和','Sum')],['average',t('平均值','Average')],['count',t('计数','Count')],
    ['countNums',t('数值计数','Count numbers')],['min',t('最小值','Min')],['max',t('最大值','Max')]] as const;
  const title=t('数据透视表','PivotTable');
  panel.classList.add('sheet-query-fields');
  panel.setAttribute('aria-label',title);
  panel.dataset.queryReport=model.id;
  const heading=element('header');
  heading.append(element('strong','',title),button(t('关闭字段列表','Close field list'),close,'x'));
  const header=element('strong','',t('字段列表','Field list'));
  const prompt=element('span','muted',t('将字段拖动至数据透视表区域','Drag fields into the PivotTable areas'));
  const search=input(t('搜索字段','Search fields'),'','search');
  const list=element('div','sheet-query-choices');
  const targets=element('div','sheet-query-zones');
  const status=element('span','sheet-query-warning');
  status.setAttribute('role','status');
  const hint=element('span','muted',model.name+' · '+model.range+' · '+model.records+t(' 条缓存记录',' cached records'));
  let busy=false;
  async function change(next:Layout){
    if(busy||signal.aborted||JSON.stringify(next)===JSON.stringify(layout))return;
    busy=true;panel.inert=true;
    try{
      await save(next);
    }catch(error){
      if(!signal.aborted)status.textContent=error instanceof Error?error.message:String(error);
    }finally{busy=false;panel.inert=false}
  }
  const current=(index:number)=>axes.find(([axis])=>layout[axis]===index)?.[0];
  function assign(axis:Axis,index:number|null){
    const next={...layout};
    if(index!==null){
      const old=current(index);
      if(old)next[old]=null;
      if(axis==='value')next.subtotal=model.fields[index]?.numeric?'sum':'count';
    }
    next[axis]=index;
    void change(next);
  }
  const sorted=model.fields.slice().sort((a,b)=>a.name.localeCompare(b.name,undefined,{numeric:true}));
  const mime='application/x-mokrew-query-field';
  for(const item of sorted){
    const {name,index,numeric}=item;
    const label=element('label');
    label.draggable=true;
    label.ondragstart=event=>event.dataTransfer?.setData(mime,String(index));
    const check=element('input');check.type='checkbox';check.ariaLabel=name;
    check.checked=!!current(index);
    check.onchange=()=>{
      // Keep the last committed state visible until the revision succeeds.
      check.checked=!!current(index);
      const old=current(index);
      if(old){assign(old,null);return}
      const order:Axis[]=numeric?['value','row','column']:['row','column','value'];
      assign(order.find(axis=>layout[axis]===null)??order[0]!,index);
    };
    label.append(icon('grip-vertical'),check,element('span','',name));
    list.append(label);
  }
  search.oninput=()=>{
    for(const row of list.querySelectorAll('label'))row.hidden=!row.textContent?.toLocaleLowerCase().includes(search.value.trim().toLocaleLowerCase());
  };
  for(const [axis,name] of axes){
    const box=element('label');box.dataset.queryAxis=axis;
    const choice=element('select');choice.ariaLabel=name+t('字段',' field');
    choice.add(new Option(t('无','None'),''));
    for(const field of sorted)choice.add(new Option(field.name,String(field.index)));
    const before=layout[axis]===null?'':String(layout[axis]);
    choice.value=before;
    choice.onchange=()=>{
      const next=choice.value;choice.value=before;
      assign(axis,next===''?null:Number(next));
    };
    box.ondragover=event=>{
      if(event.dataTransfer?.types.includes(mime)){
        event.preventDefault();box.toggleAttribute('data-drop-target',true);
      }
    };
    box.ondragleave=()=>box.removeAttribute('data-drop-target');
    box.ondrop=event=>{
      event.preventDefault();box.removeAttribute('data-drop-target');
      const raw=event.dataTransfer?.getData(mime);
      if(raw&&model.fields.some(f=>String(f.index)===raw))assign(axis,Number(raw));
    };
    box.append(element('span','',axis==='value'?'Σ  '+name:name),choice);
    targets.append(box);
  }
  const summary=element('select');summary.ariaLabel=t('值汇总方式','Summarize values by');
  for(const [value,title] of operations)summary.add(new Option(title,value));
  summary.value=layout.subtotal;
  summary.disabled=layout.value===null;
  summary.onchange=()=>{
    const subtotal=summary.value;summary.value=layout.subtotal;void change({...layout,subtotal});
  };
  const reset=button(t('清空字段','Clear fields'),()=>void change({row:null,column:null,value:null,subtotal:'sum'}));
  reset.disabled=axes.every(([axis])=>layout[axis]===null);
  const footer=element('footer');footer.append(summary,reset);
  panel.replaceChildren(heading,header,prompt,search,list,element('strong','',t('数据透视表区域','PivotTable areas')),
    targets,footer,hint,status);
}
