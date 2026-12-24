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
import type { PdfEdit } from './pdf-edit.js';
import { isList, isObject, stringFields } from '@mokrew/contracts/field-values';
import {button,field,input} from '@mokrew/workbench/ui/elements';
import type { OfficeTools } from '@mokrew/document/ui/office-ribbon';

export type WatermarkImage={mimeType:string;dataBase64:string};
type Style={name:string;values:Record<string,string>;image?:WatermarkImage};
type Control={id:string;control:HTMLInputElement|HTMLSelectElement};
const textKeys=['text','face','size','color','offsetX','offsetY','angle','opacity','pattern','spacing'];
const imageKeys=['x','y','opacity','angle','layer'];
const storage=(tools:OfficeTools<PdfEdit>)=>tools.app.storage(':pdf-watermark-styles');

export function watermarkStyles(tools:OfficeTools<PdfEdit>):Style[] {
  try{
    const items:unknown=JSON.parse(localStorage.getItem(storage(tools))??'[]');
    if(isList(items))return items.filter((item):item is Style=>{
      if(!isObject(item)||typeof item.name!=='string'||!item.name)return false;
      const {image,values}=item;
      if(image!==undefined&&(!isObject(image)||(image.mimeType!=='image/png'&&image.mimeType!=='image/jpeg')
        ||typeof image.dataBase64!=='string'||!image.dataBase64))return false;
      return stringFields(values)&&(image?imageKeys:textKeys).every(key=>typeof values[key]==='string');
    });
  }catch{ /* A malformed local preference must not prevent opening the editor. */ }
  return [];
}

// Keep style data separate from page identity, document paths and group names.
// Only an explicit save attaches a local image to the user's profile.
export function watermarkStyleControls(tools:OfficeTools<PdfEdit>,settings:HTMLElement,inputs:Control[],status:HTMLElement,
  prepare:()=>unknown,image?:WatermarkImage){
  const label=tools.label.bind(tools);
  const key=storage(tools);
  const keys=image?imageKeys:textKeys;
  const name=input(label(['样式名称','Style name']));
  const preset=inputs.find(item=>item.id==='preset')?.control;
  const custom=()=>watermarkStyles(tools).filter(item=>!item.image);
  const load=()=>{
    if(!(preset instanceof HTMLSelectElement))return;
    for(const option of Array.from(preset.options))if(option.value.startsWith('saved:'))option.remove();
    for(const item of custom())preset.add(new Option(item.name,'saved:'+item.name));
  };
  load();
  preset?.addEventListener('change',()=>{
    const saved=custom().find(item=>preset.value==='saved:'+item.name);
    name.value=saved?.name??'';
    if(saved)for(const {id,control} of inputs)if(keys.includes(id) && saved.values[id]!==undefined)control.value=saved.values[id];
  });
  for(const {id,control} of inputs)if(keys.includes(id)&&preset)control.addEventListener('input',()=>{preset.value=''});
  const save=button(label(image?['保存图片及样式','Save image and style']:['保存水印样式','Save watermark style']),()=>{
    try{
      const title=name.value.trim(),items=watermarkStyles(tools);
      if(!title||items.some(item=>item.name===title))throw new Error(label(['请填写未使用的样式名称。','Enter an unused style name.']));
      prepare();
      const values=Object.fromEntries(inputs.filter(item=>keys.includes(item.id)).map(({id,control})=>[id,control.value]));
      localStorage.setItem(key,JSON.stringify([...items,{name:title,values,...(image?{image}:{})}]));
      load();
      if(preset)preset.value='saved:'+title;
      status.textContent=label(['已保存到本机 · ','Saved locally · '])+title;
    }catch(error){status.textContent=error instanceof Error?error.message:String(error)}
  });
  const remove=button(label(['删除本机样式','Remove local style']),()=>{
    const title=name.value.trim(),items=watermarkStyles(tools);
    const next=items.filter(item=>item.name!==title||!!item.image!==!!image);
    if(items.length===next.length){
      status.textContent=label(['请填写已保存的样式名称。','Enter the name of a saved style.']);
      return;
    }
    localStorage.setItem(key,JSON.stringify(next));
    name.value='';
    if(preset)preset.value='';
    load();
    status.textContent=label(['已删除本机样式 · ','Removed local style · '])+title;
  });
  settings.append(field(label(['样式名称','Style name']),name),save,remove);
}
