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
import type { SpreadsheetEdit, SheetWorkbench } from './sheet-workbench.js';
import { button, element, input, type MenuAction } from '@mokrew/workbench/ui/elements';
import { omitUndefined, optionalField, itemAt, object, stringValue, solidColor, type Fields } from '@mokrew/contracts/field-values';
import {standardColors} from './sheet-format-pickers.js';
import {protectionAction} from './sheet-protection.js';

type Commands={move(id:string,n:number):Promise<void>;copy(id:string,n:number):Promise<void>;rename(id:string,name:string):Promise<void>};
type Sheet={id:string;name:string;tabColorRgb?:string};
type TabTools={
  view:SheetWorkbench;commands?:Commands;order:Fields[];finalized:boolean;theme:Fields;
  copyTo:(id:string,anchor:HTMLElement,move?:boolean)=>void;duplicateName:(name:string)=>string;
  tabSize:()=>number;setTabSize:(n:number)=>void;
};

export function openTabMenu(options:TabTools,anchor:HTMLElement,item?:Sheet,named=false){
  const {view,commands,order,finalized,theme,copyTo,duplicateName,tabSize,setTabSize}=options;
  const {tools}=view,{app}=tools;
  const t=(zh:string,en:string)=>tools.label([zh,en]);
  const send=(edit:SpreadsheetEdit)=>app.act(()=>tools.dispatch(edit));
  const namedSheet=()=>app.form(anchor,[{
    id:'name',label:t('工作表名','Sheet name'),value:duplicateName('Sheet'+(order.length+1)),selectText:true,
  }],values=>tools.dispatch({kind:'workbook.addSheet',name:values.name??''}));
  if(!item){
    if(!commands)return;
    if(named)return namedSheet();
    const names=new Set(order.map(sheet=>stringValue(sheet.name).toLowerCase()));
    let n=1;
    while(names.has('sheet'+n))n++;
    return send({kind:'workbook.addSheet',name:'Sheet'+n});
  }
  const {id,name,tabColorRgb}=item;
  const position=order.findIndex(s=>s.id===id);
  if(position<0)return;
  const lastVisible=order.filter(s=>s.state!=='hidden'&&s.state!=='veryHidden').length<=1;
  const hidden=order.filter(s=>s.state==='hidden');
  const onRibbon=!anchor.classList.contains('worksheet-tab');
  const protect=object(itemAt(order, position).protection);
  const lock=protectionAction(view,id,protect,false,protect.sheet===true,anchor);
  const move=(at:number)=>app.act(()=>commands?.move(id,at));
  const duplicate=()=>app.form(anchor,[{id:'name',label:app.tr('name'),value:duplicateName(name),selectText:true}],
    values=>tools.dispatch({kind:'workbook.copySheet',sheetId:id,name:values.name??''}));
  function dialog(title:string,body:HTMLElement,accept:string,apply:()=>Promise<void>,danger=false){
    const panel=element('dialog','sheet-settings sheet-tab-dialog');
    const form=element('form','sheet-local-body'),footer=element('footer','sheet-settings-actions');
    const status=element('div','sheet-number-status');
    status.setAttribute('role','alert');
    panel.setAttribute('aria-label',title);
    const cancel=button(t('取消','Cancel'),()=>panel.close());
    const ok=button(accept,()=>{},undefined,danger?'danger':'primary-button');
    ok.type='submit';
    footer.append(cancel,ok);
    form.append(element('strong','',title),body,status,footer);
    panel.append(form);document.body.append(panel);
    panel.onclose=()=>panel.remove();
    panel.oncancel=e=>{if(ok.disabled)e.preventDefault()};
    form.onsubmit=event=>{
      event.preventDefault();
      if(ok.disabled)return;
      ok.disabled=cancel.disabled=true;
      app.act(async()=>{
        try{await apply();panel.close()}
        catch(e){status.textContent=e instanceof Error?e.message:String(e);ok.disabled=cancel.disabled=false}
      });
    };
    panel.showModal();
    if(danger)cancel.focus();
  }
  const remove=()=>dialog(t('删除工作表','Delete sheet'),element('span','',t('确认删除工作表「'+name+'」？','Delete worksheet “'+name+'”?')),
    t('删除','Delete'),()=>tools.dispatch({kind:'workbook.deleteSheet',sheetId:id}),true);
  function transfer(){
    const form=element('div','sheet-local-body');
    const choose=(label:string)=>{
      const field=element('label','sheet-local-body'),select=element('select');
      select.setAttribute('aria-label',label);field.append(element('span','',label),select);form.append(field);return select;
    };
    const book=choose(t('工作簿','Workbook'));
    book.append(new Option(t('当前工作簿','This workbook'),'here'),new Option(t('其他工作簿…','Another workbook…'),'other'));
    const to=choose(t('下列工作表之前','Before sheet'));
    order.forEach((s,i)=>to.append(new Option(stringValue(s.name),String(i))));
    to.append(new Option(t('移至最后','Move to end'),String(order.length)));to.size=Math.min(8,order.length+1);
    to.value=String(position);
    const copy=input(t('建立副本','Create a copy'),'','checkbox');
    const row=element('label','office-flatten-option');row.append(copy,element('span','',copy.ariaLabel??''));form.append(row);
    const advice=element('div','sheet-number-status');
    advice.setAttribute('role','status');form.append(advice);
    const refresh=()=>{
      const external=book.value==='other';
      to.disabled=external;
      copy.disabled=external&&lastVisible;
      if(copy.disabled)copy.checked=true;
      advice.textContent=!external?'':lastVisible
        ?t('工作簿须保留至少一张可见工作表，只能建立副本。','The workbook needs at least one visible sheet. Only copying is available.')
        :copy.checked?'':t('先保存目标工作簿，再从当前工作簿移除本表。引用本表的公式可能失效，请分别撤销两个工作簿的更改。',
          'The destination is saved before this sheet is removed. References to the sheet may break. Undo changes in each workbook separately.');
    };
    book.onchange=copy.onchange=refresh;
    dialog(t('移动或复制工作表','Move or copy sheet'),form,t('确定','OK'),async()=>{
      if(book.value==='other'){queueMicrotask(()=>copyTo(id,anchor,!copy.checked));return}
      const destination=Number(to.value);
      if(copy.checked)await commands?.copy(id,destination);
      else {
        const next=destination>position?destination-1:destination;
        if(next!==position)await commands?.move(id,next);
      }
    });
  }
  const color=(hex?:string)=>send({kind:'sheet.setTabColor',sheetId:id,rgb:hex?'FF'+hex.toUpperCase():null});
  function chooseColor(){
    const panel=element('div','menu sheet-tab-palette');
    panel.setAttribute('role','dialog');panel.setAttribute('aria-label',t('标签颜色','Tab color'));
    const pick=(hex?:string)=>{app.popups.closeAll();color(hex)};
    panel.append(button(t('无填充颜色','No fill'),()=>pick()));
    const row=(title:string,values:string[])=>{
      const palette=element('div','sheet-tab-swatches');
      palette.setAttribute('role','group');palette.setAttribute('aria-label',title);
      for(const hex of values){
        const swatch=button('#'+hex,()=>pick(hex));
        swatch.title='#'+hex;swatch.style.backgroundColor='#'+hex;
        swatch.setAttribute('aria-pressed',String(tabColorRgb?.slice(2).toUpperCase()===hex));
        palette.append(swatch);
      }
      panel.append(element('strong','',title),palette);
    };
    const themeColors=object(theme.colors);
    const standard=['FFFFFF','000000','E7E6E6','44546A','4472C4','ED7D31','A5A5A5','FFC000','5B9BD5','70AD47'];
    const keys=['lt1','dk1','lt2','dk2','accent1','accent2','accent3','accent4','accent5','accent6'];
    row(t('主题色','Theme colors'),keys.map((key,i)=>solidColor(themeColors[key])?.slice(1).toUpperCase()||itemAt(standard, i)));
    row(t('标准色','Standard colors'),standardColors);
    panel.append(button(t('其他颜色…','More colors…'),()=>{
      app.popups.closeAll();
      app.form(anchor,[{id:'color',label:t('标签颜色','Tab color'),type:'color',value:'#'+(tabColorRgb?.slice(2)??'53869f')}],
        values=>tools.dispatch({kind:'sheet.setTabColor',sheetId:id,rgb:'FF'+values.color?.slice(1)}));
    }));
    app.popups.open(anchor.getBoundingClientRect(),panel);
  }
  const create:MenuAction={label:t('新建工作表','New worksheet'),icon:'plus',run:namedSheet};
  const deletion:MenuAction={label:t('删除工作表','Delete sheet'),icon:'trash-2',danger:true,disabled:lastVisible,run:remove};
  const copy:MenuAction={label:t('创建副本','Create a copy'),icon:'copy',run:()=>app.act(()=>commands?.copy(id,position+1))};
  const relocate:MenuAction={label:t('移动或复制工作表…','Move or copy sheet…'),icon:'arrow-right-left',run:transfer};
  const actions:MenuAction[]=[
    create,deletion,...(onRibbon?[copy,relocate]:[relocate,copy]),
    {label:app.tr('rename'),icon:'pencil',separated:true,run:()=>app.form(anchor,[{id:'name',label:app.tr('name'),value:name,selectText:true}],
      values=>commands?.rename(id,values.name??''))},
    {label:lock.ariaLabel??'',icon:'lock',disabled:lock.disabled,run:()=>lock.click()},
    {label:t('工作表标签颜色','Sheet tab color'),icon:'palette',run:chooseColor},
    {label:t('标签字号','Tab font size'),icon:'type',run:()=>{},
      children:[100,150,200,300].map(percent=>({label:percent+'%',checked:tabSize()===12*percent/100,run:()=>setTabSize(12*percent/100)}))},
    {label:t('隐藏工作表','Hide sheet'),icon:'eye-off',separated:true,disabled:lastVisible,
      run:()=>send({kind:'workbook.setSheetState',sheetId:id,state:'hidden'})},
    {label:t('取消隐藏','Unhide'),icon:'eye',disabled:!hidden.length,run:()=>{},
      children:hidden.map(s=>({label:stringValue(s.name),run:()=>send({kind:'workbook.setSheetState',sheetId:stringValue(s.id),state:'visible'})}))},
    {label:t('向左移动工作表','Move sheet left'),icon:'arrow-left',disabled:position<=0,separated:true,run:()=>move(position-1)},
    {label:t('向右移动工作表','Move sheet right'),icon:'arrow-right',disabled:position>=order.length-1,run:()=>move(position+1)},
    {label:t('复制工作表','Duplicate sheet'),icon:'copy',run:duplicate},
    {label:t('复制到其他工作簿','Copy to another workbook'),icon:'files',run:()=>copyTo(id,anchor)},
    {label:t('清除标签颜色','Clear tab color'),icon:'eraser',disabled:!tabColorRgb,run:()=>color()},
  ];
  if(!commands){
    const reason=finalized?t('工作簿已定稿','Workbook marked as final'):t('工作簿结构受保护','Workbook structure is protected');
    app.popups.menu(anchor,actions.map(a=>a.icon==='type'?a:omitUndefined({...a,disabled:true,children:undefined})),{caption:reason});
    return;
  }
  app.popups.menu(anchor.getBoundingClientRect(),actions,{...optionalField('caption', lastVisible?t('至少保留一张可见工作表','Keep at least one worksheet visible'):undefined)});
}
