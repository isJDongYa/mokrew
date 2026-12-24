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
import { itemAt, isList, isObject, stringFields } from '@mokrew/contracts/field-values';
import {button,element,input} from '@mokrew/workbench/ui/elements';
import { officeLabel, type Caption } from '@mokrew/workbench/ui/values';
import type {Workbench} from '@mokrew/growth.web/ui/web';

export type PdfSheetGrid={rows:number;columns:number;gap:number;columnOrder:boolean};
type Settings={paper:HTMLSelectElement;orientation:HTMLSelectElement;margin:HTMLInputElement;scale:HTMLInputElement};

// Each input starts with an empty sheet. The first source page supplies
// automatic paper dimensions, including on sheets with mixed orientations.
export function pdfSheetSlot(grid:PdfSheetGrid,index:number,width:number,height:number,inset:number) {
  const {rows,columns,columnOrder,gap}=grid;
  const col=columnOrder ? Math.floor(index/rows) : index%columns;
  const row=columnOrder ? index%rows : Math.floor(index/columns);
  const w=(width-2*inset-(columns-1)*gap)/columns;
  const h=(height-2*inset-(rows-1)*gap)/rows;
  return {row,col,left:inset+col*(w+gap),top:inset+row*(h+gap),width:w,height:h};
}

export function pdfImposition(app:Workbench,settings:Settings,enabled:boolean,refresh:()=>void) {
  const local=(caption:Caption)=>officeLabel(app,caption);
  const mode=element('select','office-select');
  mode.setAttribute('aria-label',local(['页面拼版','Page imposition']));
  mode.append(new Option(local(['每张 1 页','1 per sheet']),'single'),
    new Option(local(['双页拼版','2 per sheet']),'two'),new Option(local(['四页拼版','4 per sheet']),'four'),
    new Option(local(['自定义拼版','Custom grid']),'custom'));
  if(enabled) {mode.value='two';settings.paper.value='a4';settings.orientation.value='landscape'}
  const panel=element('div','pdf-imposition');
  const header=element('div','pdf-imposition-settings');
  const custom=element('div','pdf-imposition-custom');
  const number=(label:Caption,start:string,min:number,container:HTMLElement)=>{
    const field=element('label','',local(label));
    const control=input(local(label),start,'number');
    control.setAttribute('aria-label',local(label));
    control.min=String(min);
    control.step=min===0?'any':'1';
    field.append(control);container.append(field);
    return control;
  };
  const rows=number(['行','Rows'],'2',1,custom);
  const columns=number(['列','Columns'],'2',1,custom);
  const order=element('select','office-select');
  order.setAttribute('aria-label',local(['拼版顺序','Page order']));
  order.append(new Option(local(['先行后列 →','Across first →']),'row'),new Option(local(['先列后行 ↓','Down first ↓']),'column'));
  header.append(custom,order);
  const gap=number(['间距（pt）','Gap (pt)'],'0',0,header);
  const note=element('p','muted',local([
    '每个文件从新纸张开始。拼版仅保留所选页的打印外观。书签和链接失去导航功能，表单不可再填写，原签名不能验证新文件。',
    'Each file starts on a new sheet. Selected pages keep their printed appearance only. Bookmarks and links lose navigation, forms become static, and original signatures cannot verify the output.',
  ]));
  const state=element('span','pdf-imposition-status');
  state.setAttribute('role','status');
  const sync=()=>{
    panel.hidden=mode.value==='single';
    custom.hidden=mode.value!=='custom';
  };
  const grid=():PdfSheetGrid|undefined=>{
    if(mode.value==='single')return;
    const r=mode.value==='custom'?rows.valueAsNumber:mode.value==='four'?2:1;
    const c=mode.value==='custom'?columns.valueAsNumber:2;
    const g=gap.valueAsNumber*4/3;
    if(!(Number.isSafeInteger(r*c) && Number.isInteger(r) && Number.isInteger(c) && r>=1 && c>=1 && Number.isFinite(g) && g>=0))
      throw new RangeError(local(['行、列须为正整数，间距须为非负数。','Use positive whole rows and columns and a nonnegative gap.']));
    return {rows:r,columns:c,gap:g,columnOrder:order.value==='column'};
  };
  const select=element('select','office-select');
  select.setAttribute('aria-label',local(['拼版方案','Imposition preset']));
  const title=input(local(['方案名称','Preset name']),'');
  title.setAttribute('aria-label',title.placeholder);
  const fields={mode,rows,columns,gap,order,...settings};
  const keys=['mode','rows','columns','gap','order','paper','orientation','margin','scale'] as const;
  type Preset={name:string;values:Record<keyof typeof fields,string>};
  const key=app.storage(':pdf-imposition');
  const presets=():Preset[]=>{
    try {
      const data:unknown=JSON.parse(localStorage.getItem(key)??'[]');
      if(!isList(data))return [];
      return data.filter((item):item is Preset=>{
        if(!isObject(item)||typeof item.name!=='string')return false;
        const values=item.values;
        return stringFields(values)&&keys.every(k=>typeof values[k]==='string');
      });
    }catch{return []}
  };
  const fill=(name='')=>{
    select.replaceChildren(new Option(local(['选择拼版方案','Choose a preset']),''));
    for(const entry of presets())select.add(new Option(entry.name,entry.name));
    select.value=name;
    rename.disabled=remove.disabled=!name;
  };
  function change(action:'save'|'rename'|'delete') {
    const list=presets(),index=list.findIndex(item=>item.name===select.value);
    if(action!=='save' && index<0)return fill();
    const name=title.value.trim();
    if(action!=='delete' && (!name||list.some(item=>item.name===name))) {
      state.textContent=local(['请输入未使用的方案名称。','Enter an unused preset name.']);
      title.focus();return;
    }
    try {
      if(action==='delete')list.splice(index,1);
      else if(action==='rename')itemAt(list, index).name=name;
      else {
        grid();
        if(!settings.margin.value || !settings.margin.checkValidity() || !settings.scale.checkValidity())
          throw new Error(local(['请先检查边距和缩放。','Check margin and scale first.']));
        const values={
          mode:mode.value,rows:rows.value,columns:columns.value,gap:gap.value,order:order.value,
          paper:settings.paper.value,orientation:settings.orientation.value,
          margin:settings.margin.value,scale:settings.scale.value,
        };
        list.push({name,values});
      }
      localStorage.setItem(key,JSON.stringify(list));
      title.value=action==='delete'?'':name;
      fill(title.value);
      state.textContent=action==='delete'?local(['方案已删除','Preset deleted']):local(['方案已保存','Preset saved']);
    }catch(error){state.textContent=error instanceof Error?error.message:String(error)}
  }
  const save=button(local(['保存拼版方案','Save preset']),()=>change('save'),'save');
  const rename=button(local(['重命名拼版方案','Rename preset']),()=>change('rename'),'pencil');
  const remove=button(local(['删除拼版方案','Delete preset']),()=>change('delete'),'trash-2');
  fill();
  select.addEventListener('change',()=>{
    const item=presets().find(entry=>entry.name===select.value);
    rename.disabled=remove.disabled=!item;
    title.value=item?.name??'';
    if(!item)return;
    for(const key of keys) fields[key].value=item.values[key];
    state.textContent='';sync();refresh();
  });
  for(const field of [mode,rows,columns,gap,order])field.addEventListener('change',()=>{state.textContent='';sync();refresh()});
  header.append(select,title,save,rename,remove,state);
  panel.append(header,note);
  sync();
  return {mode,panel,grid};
}
