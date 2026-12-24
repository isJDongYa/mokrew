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
import { isList, numbers } from '@mokrew/contracts/field-values';
import type { PdfSelection } from './pdf-selection.js';
import { button, element, field, input } from '@mokrew/workbench/ui/elements';
import { numeric, object, records, stringValue } from '@mokrew/contracts/field-values';
import { officeLabel } from '@mokrew/workbench/ui/values';
import type { Fields } from '@mokrew/contracts/field-values';
import type { Workbench } from '@mokrew/growth.web/ui/web';
import {pdfEditableAnnotation} from './office-pdf-annotations.js';

const asHex=(color:unknown,backup='#000000')=>{
  if(!numbers(color))return backup;
  const [gray=0]=color;
  const rgb=color.length===1 ? [gray,gray,gray] : color;
  return rgb.length===3?'#'+rgb.map(x=>Math.round(Math.min(1,Math.max(0,x))*255).toString(16).padStart(2,'0')).join(''):backup;
};
const channels=(value:string)=>[1,3,5].map(offset=>parseInt(value.slice(offset,offset+2),16)/255);

export function showPdfFieldEditor(app:Workbench,target:PdfSelection,fields:Fields[],allowed:boolean,signal:AbortSignal,
  commit:(edit:Fields)=>Promise<void>){
  if(!target.field)return;
  const source=target.field,widget=object(source.widget);
  if(!widget.id || signal.aborted || document.querySelector('dialog.pdf-field-editor[open]'))return;
  const l=(zh:string,en:string)=>officeLabel(app,[zh,en]);
  const dialog=element('dialog','pdf-field-editor');
  const title=l('字段属性','Field properties')+' · '+stringValue(source.name);
  const flags=numeric(source.flags),visible=numeric(widget.flags)&38;
  const writable=allowed&&pdfEditableAnnotation(widget)&&source.terminal===true&&['Tx','Ch','Btn'].includes(stringValue(source.type));
  const text=source.type==='Tx' && !(flags&(8192|1048576|16777216|33554432));
  const buttons=element('nav'),body=element('div','pdf-field-panel'),foot=element('footer');
  const status=element('div','pdf-field-feedback');
  status.setAttribute('role','status');
  dialog.setAttribute('aria-label',title);
  const tabButtons:HTMLButtonElement[]=[],views:HTMLElement[]=[];
  const activate=(i:number)=>{
    tabButtons.forEach((b,index)=>b.setAttribute('aria-pressed',String(index===i)));
    views.forEach((v,index)=>v.hidden=i!==index);
  };
  const group=(label:string,enabled=true)=>{
    const index=views.length;
    const trigger=button(label,()=>activate(index));
    const pane=element('fieldset');
    pane.dataset.group=label;
    pane.disabled=!enabled||!writable;
    views.push(pane);tabButtons.push(trigger);
    body.append(pane);buttons.append(trigger);return pane;
  };
  const hint=(parent:HTMLElement,label:string)=>parent.append(element('p','muted',label));
  const control=(parent:HTMLElement,label:string,initial:string,type='text')=>{
    const node=input(label,initial,type);
    parent.append(field(label,node));return node;
  };
  const check=(parent:HTMLElement,label:string,initial:boolean)=>{
    const node=control(parent,label,'','checkbox');node.checked=initial;return node;
  };
  const choice=(parent:HTMLElement,label:string,initial:string,options:string[][])=>{
    const node=element('select');
    node.setAttribute('aria-label',label);
    for(const [key,name] of options)node.append(new Option(name,key));
    node.value=initial;
    parent.append(field(label,node));return node;
  };
  const general=group(l('常规','General'));
  const partial=stringValue(source.partialName??source.name);
  const name=control(general,l('字段名','Field name'),partial);
  const tooltip=control(general,l('提示文字','Tooltip'),stringValue(source.alternateName));
  const locked=check(general,l('只读','Read only'),!!(flags&1));
  const required=check(general,l('必填','Required'),!!(flags&2));
  const visibility=choice(general,l('可见范围','Visibility'),String(visible&2?2:visible),[
    ['4',l('屏幕和打印','Screen and print')],['0',l('仅屏幕','Screen only')],['36',l('仅打印','Print only')],['2',l('隐藏','Hidden')]]);
  const mk=object(widget.appearanceCharacteristics),border=object(widget.borderStyle),count=records(source.widgets).length;
  hint(general,l('控件方向 ','Widget rotation ')+numeric(mk.rotation)+'° · '+l('第 ','Page ')+target.page+l(' 页',''));
  hint(general,l('名称、取值和输入规则作用于共用此字段的 '+count+' 处控件。可见范围、填充和边框仅作用于当前控件。',
    'Name, value and input rules apply to '+count+' widgets. Visibility, fill and border affect this widget only.'));
  const appearance=group(l('外观','Appearance'),text);
  const da=stringValue(source.defaultAppearance);
  const match=da.match(/\/([^\s/]+)\s+([\d.]+)\s+Tf/u);
  const paint=da.match(/([\d.]+)\s+([\d.]+)\s+([\d.]+)\s+rg\b/u),gray=da.match(/([\d.]+)\s+g\b/u);
  const font=stringValue(source.appearanceFont)||match?.[1]||'—';
  const family=control(appearance,l('字体','Font'),font);family.readOnly=true;
  const size=control(appearance,l('字号（pt）','Font size (pt)'),match?.[2]??'0','number');
  size.step='0.5';size.min='0';size.max='512';
  const sizeHint=element('small','muted');appearance.append(sizeHint);
  const ink=control(appearance,l('文字颜色','Text color'),asHex(paint?paint.slice(1).map(Number):[Number(gray?.[1]??0)]),'color');
  const fill=control(appearance,l('填充颜色','Fill color'),asHex(mk.backgroundColor,'#ffffff'),'color');
  const edge=control(appearance,l('边框颜色','Border color'),asHex(mk.borderColor),'color');
  const line=choice(appearance,l('边框线型','Border style'),stringValue(border.style)||'S',[['S',l('实线','Solid')],['D',l('虚线','Dashed')]]);
  const width=control(appearance,l('边框宽度（pt）','Border width (pt)'),stringValue(border.width??1),'number');
  width.min='0';width.max='50';width.step='0.25';
  hint(appearance,text?l('字号和字色作用于同一字段的所有控件。填写提示底色不会保存。','Font and color apply to all widgets. Field highlighting is temporary.')
    :l('此控件保留文件原始外观。','This widget keeps its original appearance.'));
  const snapshot=()=>JSON.stringify([ink.value,fill.value,edge.value,size.value,width.value,line.value]);
  const original=snapshot();
  const options=group(l('选项','Options'),text);
  const align=choice(options,l('文字对齐','Alignment'),String(numeric(source.quadding)),[['0',l('左对齐','Left')],['1',l('居中','Center')],['2',l('右对齐','Right')]]);
  const multiline=check(options,l('多行','Multiline'),!!(flags&4096));
  const limit=control(options,l('字符上限','Character limit'),stringValue(source.maxLength),'number');limit.min='1';
  const defaultValue=control(options,l('默认显示','Default value'),text?stringValue(source.defaultValue):'');
  if(text)hint(options,l('当前值 ','Current value ')+stringValue(source.value)+l(' · 重置时使用默认值',' · Reset restores the default'));
  const numericRule=object(source.numberRule),range=object(numericRule.range),style=object(numericRule.format);
  const special=!source.numberRule&&records(source.additionalActions).some(a=>['F','K','V'].includes(stringValue(a.event)));
  const format=group(l('格式与验证','Format and validation'),text&&!special);
  const type=choice(format,l('格式','Format'),source.numberRule?'number':'none',[['none',l('无','None')],['number',l('数值','Number')]]);
  if(special)hint(format,l('已保留原文件的格式和验证规则。','Original format and validation rules retained.')+stringValue(source.dateFormat));
  const precision=control(format,l('小数位数','Decimal places'),String(style.precision??2),'number');
  precision.min='0';precision.max='12';
  const validate=choice(format,l('数值验证','Validation'),numericRule.range?'bounds':'off',[['off',l('不验证','None')],['bounds',l('数值范围','Range')]]);
  const min=control(format,l('最小值','Minimum'),stringValue(range.min),'number'),max=control(format,l('最大值','Maximum'),stringValue(range.max),'number');
  min.step=max.step='any';
  const previous=()=>JSON.stringify([type.value,precision.value,validate.value,min.value,max.value]);
  const prior=previous();
  const remove=check(format,l('同时移除已有的数值格式和验证规则','Remove existing number format and validation rules'),false);
  const actions=group(l('动作','Actions'));
  const sources=[...(widget.action?[{event:'A',action:widget.action}]:[]),...records(widget.additionalActions),
    ...(widget.ref===source.ref&&records(widget.additionalActions).length?[]:records(source.additionalActions))];
  if(!sources.length)hint(actions,l('没有动作','No actions'));
  const events:Record<string,string>={A:l('激活','Activate'),U:l('鼠标松开','Mouse up'),D:l('鼠标按下','Mouse down'),K:l('输入','Keystroke'),
    F:l('格式化','Format'),V:l('验证','Validate'),C:l('计算','Calculate'),Fo:l('获得焦点','Focus'),Bl:l('失去焦点','Blur')};
  for(const entry of sources){
    const root=object(entry.action),code=stringValue(entry.event);
    const linked=new Map(records(root.linkedActions).map(item=>[item.id,item]));
    const seen=new Set<unknown>();
    const queue=[{action:root,next:root.next,id:root.id}];
    const list=element('ol');
    actions.append(element('strong','',events[code]??code),list);
    while(queue.length){
      const current=queue.shift();
      if(!current)break;
      if(seen.has(current.id))continue;
      seen.add(current.id);
      const a=current.action,reset=a.type==='ResetForm';
      const names=isList(a.fieldNames)?a.fieldNames.map(stringValue):[];
      if(isList(a.fieldRefs))for(const ref of a.fieldRefs)names.push(stringValue(fields.find(f=>f.ref===ref)?.name??ref));
      const description=reset?l('重置表单','Reset form')+' · '+(a.exclude?l('排除 ','Exclude '):'')+(names.join('、')||l('全部字段','All fields'))
        :stringValue(a.type)+' · '+l('保留声明，属性页不执行','Preserved, not executed in properties');
      list.append(element('li','',description));
      if(isList(current.next))for(const id of [...current.next].reverse()){
        const node=linked.get(id);if(node)queue.unshift({action:object(node.action),next:node.next,id});
      }
    }
  }
  if(sources.length)hint(actions,l('按触发条件列出执行顺序。只预览，未支持的动作原样保留。','Order by trigger. Preview only. Unsupported actions are preserved.'));
  const apply=button(l('应用字段属性','Apply field properties'),()=>app.act(save),undefined,'primary-button');
  const close=button(l('关闭','Close'),()=>dialog.close());
  function update(){
    const number=type.value==='number',bounds=number&&validate.value==='bounds',removing=!!source.numberRule&&!number;
    sizeHint.textContent=size.valueAsNumber===12?l('小四 · 12 pt','12 pt'):size.valueAsNumber===0?l('自动字号','Auto size'):'';
    precision.disabled=validate.disabled=!number;min.disabled=max.disabled=!bounds;
    if(remove.parentElement)remove.parentElement.hidden=!removing;
    const qualified=stringValue(source.name).slice(0,-partial.length)+name.value.trim();
    let issue='';
    if(!writable)issue=l('当前控件只供查看。','This widget is view only.');
    else if(!name.value.trim()||name.value.includes('.'))issue=l('请输入有效的字段名。','Enter a valid field name.');
    else if(qualified!==source.name&&fields.some(f=>f.id!==source.id&&(f.name===qualified||stringValue(f.name).startsWith(qualified+'.'))))
      issue=l('已存在同名字段 ','Duplicate field ')+qualified;
    else if(bounds && (!min.value&&!max.value||min.valueAsNumber>max.valueAsNumber))issue=l('请指定有效范围，最小值不能大于最大值。','Set a valid range. Minimum cannot exceed maximum.');
    else if(removing&&!remove.checked)issue=l('切换为无格式将清除数值规则，请确认。','Confirm removal of existing number rules.');
    else if([...dialog.querySelectorAll('input')].some(node=>!node.checkValidity()))issue=l('请检查输入值。','Check the input values.');
    status.textContent=issue;apply.disabled=!!issue;
  }
  async function save(){
    if(apply.disabled||signal.aborted)return;
    const settings:Fields={widgetId:widget.id},change:Fields={operation:'updateFormField',pageNumber:target.page,fieldId:source.id};
    if(name.value.trim()!==partial)change.partialName=name.value.trim();
    if(tooltip.value!==stringValue(source.alternateName))change.alternateName=tooltip.value;
    if(required.checked!==!!(flags&2))settings.required=required.checked;
    if(locked.checked!==!!(flags&1))settings.readOnly=locked.checked;
    if(+visibility.value!==(visible&2?2:visible))settings.visibility=+visibility.value;
    if(text){
      if(defaultValue.value!==stringValue(source.defaultValue))change.defaultValue=defaultValue.value;
      if(multiline.checked!==!!(flags&4096))settings.multiline=multiline.checked;
      if(+align.value!==numeric(source.quadding))settings.align=+align.value;
      if(limit.value!==stringValue(source.maxLength))settings.limit=+limit.value;
      if(previous()!==prior)settings.number=type.value==='none'?null:{precision:+precision.value,
        ...(validate.value==='bounds'&&min.value?{min:+min.value}:{}),...(validate.value==='bounds'&&max.value?{max:+max.value}:{})};
      if(snapshot()!==original)settings.style={ink:channels(ink.value),size:+size.value,background:channels(fill.value),
        border:channels(edge.value),width:+width.value,line:line.value};
    }
    if(Object.keys(settings).length>1)change.settings=settings;
    if(Object.keys(change).length===3){dialog.close();return}
    apply.disabled=true;
    try{await commit(change);dialog.close()}
    catch(error){status.textContent=error instanceof Error?error.message:String(error);apply.disabled=false}
  }
  foot.append(close,apply);
  body.addEventListener('input',update);body.addEventListener('change',update);
  dialog.append(element('h3','',title),buttons,body,status,foot);
  const abort=()=>dialog.close();
  signal.addEventListener('abort',abort,{once:true});
  dialog.addEventListener('close',()=>{signal.removeEventListener('abort',abort);dialog.remove()},{once:true});
  document.body.append(dialog);activate(0);update();dialog.showModal();
}
