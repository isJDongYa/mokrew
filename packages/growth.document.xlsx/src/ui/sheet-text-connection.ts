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
import { errorText } from '@mokrew/contracts/schema';
import { itemAt } from '@mokrew/contracts/field-values';
import { element, button, field, input } from '@mokrew/workbench/ui/elements';
import {fixedWidthPreview} from './sheet-split-preview.js';
import {decodeQueryText,connectionRows,connectionMatrix,parseQuerySource,type QuerySource,type TextOptions,type TextColumn} from './sheet-query-source.js';
import type { OfficeTools } from '@mokrew/document/ui/office-ribbon';

export function openTextConnection(tools:OfficeTools,file:string,base64:string,previous?:QuerySource){
  const t=(zh:string,en:string)=>tools.label([zh,en]);
  const options:TextOptions=structuredClone(previous?.textOptions??{
    fixed:false,quote:'"',collapse:false,breaks:[],delimiters:[/\.csv$/iu.test(file)?',':'\t'],trailingMinus:true,types:[],
  });
  const formats:[TextColumn,string][]=[['auto',t('常规','General')],['text',t('文本','Text')],['year-month-day','YMD'],
    ['month-day-year','MDY'],['day-month-year','DMY'],['skip',t('不导入此列（跳过）','Skip')]];
  const title=t('文本导入向导','Text Import Wizard');
  const dialog=element('dialog','sheet-settings sheet-connection-wizard');
  const top=element('header'),heading=element('strong'),body=element('section'),preview=element('div','connection-preview');
  const status=element('div','sheet-query-warning'),footer=element('footer');
  status.setAttribute('role','status');
  const close=()=>dialog.close();
  top.append(heading,button(t('关闭','Close'),close,'x'));
  dialog.append(top,body,preview,status,footer);
  let step=0,active=0,start=previous?.header??1,encoding=previous?.encoding??'auto';
  let resolved:QuerySource|undefined,source='',loaded='',matrix:string[][]=[];
  const multiple=t('连续分隔符号视为单个处理','Treat consecutive delimiters as one');
  const select=<T extends string>(name:string,items:[T,string][],value:string,set:(s:T)=>void)=>{
    const box=element('select');box.ariaLabel=name;
    for(const [key,caption] of items)box.add(new Option(caption,key));
    box.value=value;
    box.onchange=()=>{const selected=items.find(([key])=>key===box.value);if(selected)set(selected[0]);render()};
    return box;
  };
  const check=(text:string,checked:boolean,set:(value:boolean)=>void,type='checkbox')=>{
    const control=input(text,'',type);control.checked=checked;
    control.onchange=()=>{set(control.checked);render()};
    return field(text,control);
  };
  const back=button(t('上一步(B)','Back'),()=>{step--;render()});
  const next=button(t('下一步(N)','Next'),()=>{step++;render()},undefined,'primary-button');
  const finish=button(t('完成(F)','Finish'),()=>{
    try{
      const columns=itemAt(matrix, 0).map((_,i)=>i).filter(i=>options.types[i]!=='skip');
      const spec:QuerySource={version:1,name:file,sheet:file.replace(/\.[^.]+$/u,''),kind:'text',columns,encoding,
        delimiter:options.delimiters[0]??'auto',header:start,steps:[],textOptions:options};
      resolved=parseQuerySource(JSON.stringify(spec));
      close();
    }catch(error){status.textContent=errorText(error)}
  },undefined,'primary-button');
  footer.append(button(t('取消','Cancel'),close),back,next,finish);
  function render(){
    const name=step?title+t(' - 3 步骤之 ',' - Step ')+step:t('文件转换','File Conversion');
    heading.textContent=name;dialog.ariaLabel=name;dialog.dataset.step=String(step);
    body.replaceChildren();preview.replaceChildren();status.textContent='';
    back.hidden=step===0;finish.hidden=step===0;
    next.disabled=step===3;finish.disabled=false;
    next.classList.toggle('primary-button',step!==3);
    finish.classList.toggle('primary-button',step===3);
    const example=element('pre');
    if(!step){
      const encodingLabel=t('编码','Encoding');
      const list=select(encodingLabel,[['auto',t('自动识别','Automatic')],['utf-8','UTF-8'],['utf-16le','UTF-16 LE'],
        ['utf-16be','UTF-16 BE'],['gb18030','GB18030 / GBK'],['big5','BIG5'],['windows-1252','Windows 1252']],encoding,x=>encoding=x);
      list.size=6;
      body.append(element('strong','',t('请选择使文档可读的编码。','Choose a readable text encoding.')),field(encodingLabel,list));
    }
    if(step===1){
      const first=input(t('导入起始行','Start import at row'),String(start),'number');
      first.min='1';first.max='50000';first.onchange=()=>{start=first.valueAsNumber;render()};
      body.append(element('strong','',t('原始数据类型','Original data type')),
        check(t('分隔符号(D)','Delimited'),!options.fixed,()=>options.fixed=false,'radio'),
        check(t('固定宽度(W)','Fixed width'),options.fixed,()=>options.fixed=true,'radio'),
        field(first.placeholder,first));
    }
    if(step===2&&options.fixed){
      body.append(element('strong','',t('单击添加分列线，拖动调整，双击删除。','Click to add a break, drag to move, double-click to remove.')));
    }else if(step===2){
      const set=options.delimiters;
      const splits:[string,string][]=[['\t',t('Tab 键','Tab')],[';',t('分号','Semicolon')],[',',t('逗号','Comma')],[' ',t('空格','Space')]];
      const controls=element('div','connection-options');
      for(const [value,caption] of splits)controls.append(check(caption,set.includes(value),on=>{
        options.delimiters=on?[...set,value]:set.filter(s=>s!==value);
      }));
      const special=set.find(x=>!splits.some(pair=>pair[0]===x));
      const other=input(t('其他分隔符','Other delimiter'),special??'');other.maxLength=1;
      other.onchange=()=>{
        options.delimiters=[...new Set([...set.filter(x=>x!==special),...other.value])];
        render();
      };
      const quote=t('文本识别符号','Text qualifier');
      body.append(element('strong','',t('分隔符号','Delimiters')),controls,field(other.placeholder,other),
        check(multiple,options.collapse,v=>options.collapse=v),
        field(quote,select(quote,[['"','"'],["'","'"],['',t('无','None')]],options.quote,x=>options.quote=x)));
    }
    if(step===3){
      const type=t('列数据格式','Column data format');
      body.append(field(type,select(type,formats,options.types[active]??'auto',x=>options.types[active]=x)),
        check(t('按负号跟踪负数(M)','Trailing minus for negative numbers'),options.trailingMinus,x=>options.trailingMinus=x));
    }
    try{
      if(loaded!==encoding){source=decodeQueryText(base64,encoding);loaded=encoding}
      if(!step){example.textContent=source.slice(0,20000);preview.append(example);return}
      if(step===1){
        example.textContent=source.split(/\r\n?|\n/u).slice(start-1,start+29).map((v,i)=>(start+i)+'    '+v).join('\n').slice(0,20000);
        preview.append(example);
      }
      if(step===2&&options.fixed){
        const lines=source.split(/\r\n?|\n/u).slice(start-1,start+29).map((text,i)=>({ref:String(start+i),text}));
        fixedWidthPreview(preview,lines,options.breaks,breaks=>{options.breaks=breaks;render()},t);
      }
      matrix=connectionRows(source,options,start);
      const count=itemAt(matrix, 0).length;
      options.types=Array.from({length:count},(_,i)=>options.types[i]??'auto');
      if(active>=count)active=0;
      if(step===3||step===2&&!options.fixed){
        const table=element('table');
        if(step===3){
          const header=table.insertRow();
          for(let i=0;i<count;i++){
            const label=t('第 '+(i+1)+' 列','Column '+(i+1));
            const select=button(label,()=>{active=i;render()});
            select.textContent=formats.find(x=>x[0]===options.types[i])?.[1]??'';select.ariaPressed=String(i===active);
            header.insertCell().append(select);
          }
        }
        for(const values of matrix.slice(0,Math.min(30,Math.ceil(1500/count)))){
          const row=table.insertRow();
          values.forEach((cell,i)=>{
            const node=row.insertCell();node.textContent=cell;
            if(step===3){
              node.classList.toggle('selected',active===i);
              node.onclick=()=>{active=i;render()};
            }
          });
        }
        preview.append(table);
      }
      connectionMatrix(matrix,options);
    }catch(error){
      status.textContent=errorText(error);
      finish.disabled=true;
      // A non-default qualifier or fixed-width split can repair an initial parse.
      next.disabled=step!==1||!Number.isSafeInteger(start)||start<1||start>50000;
    }
  }
  return new Promise<QuerySource|undefined>(resolve=>{
    dialog.onclose=()=>{dialog.remove();resolve(resolved)};
    document.body.append(dialog);dialog.showModal();render();
  });
}
