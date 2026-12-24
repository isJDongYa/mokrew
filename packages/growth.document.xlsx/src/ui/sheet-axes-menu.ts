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
import type { SpreadsheetEdit, SheetTools, SheetSelection } from './sheet-workbench.js';
import {sheetLimits,sheetRange,type SheetLayout} from '@mokrew/document/sheet-layout';
import { button, element, icon, input, type MenuAction } from '@mokrew/workbench/ui/elements';
import type { Caption } from '@mokrew/workbench/ui/values';
import type { Fields } from '@mokrew/contracts/field-values';

import {sheetAxisFit,sheetAxisSizes,sheetAxisVisibility,sheetColumnFieldWidth,type SheetAxis} from './sheet-dimensions.js';
import {sheetNumberField} from './sheet-number-field.js';

type Operation=MenuAction & { branch?:()=>Operation[]; count?:number; max?:number; insert?:(n:number)=>void };
type Side='above'|'below'|'left'|'right';
type Sizing=SheetAxis|'default';

export function axisMenu(tools:SheetTools,selected:()=>SheetSelection|undefined,layout:SheetLayout,
  size:(axis:SheetAxis)=>number,protection:Fields,blankRows:MenuAction) {
  const {app}=tools;
  const t=(zh:string,en:string)=>tools.label([zh,en]);
  const selection=selected();
  const locked=(key:string)=>!selection||protection.readOnly===true||protection.sheet===true&&protection[key]!==false;

  function open(anchor:HTMLElement){
    const active=selected();
    const area=active&&sheetRange(active.range);
    if(!area||!active||(active.ranges?.length??1)>1)return;
    const {sheet,range}=active;
    const {start,end}=area;
    const count=(axis:SheetAxis)=>end[axis]-start[axis]+1;
    const command=<K extends string,const P extends object>(name:K,values:P)=>({kind:`sheet.${name}` as const,sheetId:sheet,...values});
    const dispatch=(edit:SpreadsheetEdit)=>{
      const now=selected();
      if(now?.sheet!==sheet||now.range!==range||(now.ranges?.length??1)>1)
        throw new Error(t('选区已更改，请重新选择。','Select the range again.'));
      return tools.dispatch(edit);
    };
    const send=(edit:()=>SpreadsheetEdit)=>app.act(()=>dispatch(edit()));
    const format=(axis:SheetAxis)=>locked(axis==='column'?'formatColumns':'formatRows');
    const modify=(axis:SheetAxis,insert:boolean)=>locked((insert?'insert':'delete')+(axis==='row'?'Rows':'Columns'));
    const limit=(axis:SheetAxis)=>axis==='row'?sheetLimits.rows:sheetLimits.columns;
    const insertAt=(axis:SheetAxis,after:boolean,n:number)=>{
      const point=after?end[axis]+1:start[axis];
      return axis==='row'?command('insertRows',{beforeRow:point,count:n}):command('insertColumns',{beforeColumn:point,count:n});
    };
    const remove=(axis:SheetAxis)=>axis==='row'?command('deleteRows',{startRow:start.row,count:count(axis)}):
      command('deleteColumns',{startColumn:start.column,count:count(axis)});

    function modal(title:string,body:HTMLElement,get:()=>SpreadsheetEdit){
      app.popups.closeAll();
      const dialog=element('dialog','sheet-settings sheet-axes-dialog');
      const form=element('form','sheet-local-body'),footer=element('footer','sheet-settings-actions');
      const error=element('span','sheet-number-status');
      error.setAttribute('role','alert');
      dialog.setAttribute('aria-label',title);
      const cancel=button(t('取消','Cancel'),()=>dialog.close());
      const apply=button(t('确定','OK'),()=>{},undefined,'primary-button');
      apply.type='submit';
      footer.append(cancel,apply);
      form.append(element('strong','',title),body,error,footer);
      dialog.append(form);document.body.append(dialog);
      dialog.onclose=()=>dialog.remove();
      dialog.oncancel=event=>{if(apply.disabled)event.preventDefault()};
      form.onsubmit=event=>{
        event.preventDefault();
        if(apply.disabled)return;
        apply.disabled=cancel.disabled=true;
        app.act(async()=>{
          try{await dispatch(get());dialog.close()}
          catch(e){error.textContent=e instanceof Error?e.message:String(e);apply.disabled=cancel.disabled=false}
        });
      };
      dialog.showModal();
      const initial=body.querySelector<HTMLInputElement>('input:not(:disabled):checked,input[type=number]:not(:disabled)');
      initial?.focus();
      if(initial?.type==='number')initial.select();
    }
    const measure=(axis:Sizing,caption:Caption):Operation=>{
      const label=tools.label(caption),row=axis==='row';
      return {label:label+'…',icon:row?'move-vertical':axis==='column'?'move-horizontal':'columns-3',
        disabled:axis==='default'?locked('formatColumns'):format(axis),run:()=>{
          const value=axis==='default'?sheetColumnFieldWidth(layout):size(axis);
          const spec=sheetNumberField(app,'size',caption,value,{minimum:axis==='default'?.01:0,maximum:row?409.5:255,
            increment:row?1:.25,unit:row?['磅','pt']:['字符','char']});
          const entry=input(label,String(value),'number'),body=element('label','sheet-axis-field');
          body.append(element('span','',label),spec.decorateInput(entry));
          modal(label,body,()=>axis==='default'?command('setFormatProperties',{defaultColumnWidth:entry.valueAsNumber}):
            sheetAxisSizes(sheet,axis,[{min:start[axis],max:end[axis]}],entry.valueAsNumber,entry.valueAsNumber===0));
        }};
    };
    const fit=(axis:SheetAxis,label:string):Operation=>({label,disabled:format(axis),icon:'move',
      run:()=>send(()=>sheetAxisFit(sheet,axis,start[axis],end[axis]))});
    const toggle=(axis:SheetAxis,hidden:boolean,label:string):Operation=>({label,disabled:format(axis),
      icon:hidden?'eye-off':'eye',run:()=>send(()=>sheetAxisVisibility(sheet,axis,start[axis],end[axis],hidden))});
    function shift(insert:boolean){
      const body=element('div','sheet-axis-shifts');
      const rows=modify('row',insert),columns=modify('column',insert);
      const shifts=protection.sheet===true||active?.writable===false;
      const choices: [string,string,boolean][]=[
        [insert?'right':'left',insert?t('活动单元格右移','Shift cells right'):t('右侧单元格左移','Shift cells left'),shifts],
        [insert?'down':'up',insert?t('活动单元格下移','Shift cells down'):t('下方单元格上移','Shift cells up'),shifts],
        ['row',t('整行','Entire row'),rows],['column',t('整列','Entire column'),columns],
      ];
      const amounts=new Map<string,HTMLInputElement>();
      let action=choices.find(([id,,disabled])=>!disabled&&id===(insert?'down':'left'))?.[0]??choices.find(c=>!c[2])?.[0];
      for(const [id,label,disabled] of choices){
        const row=element('label','sheet-axis-field');
        const radio=input(label,id,'radio');radio.name='shift';radio.checked=action===id;radio.disabled=disabled;
        radio.onchange=()=>{action=id;for(const [key,n] of amounts)n.disabled=id!==key};
        row.append(radio,element('span','',label));body.append(row);
        if(insert&&(id==='row'||id==='column')){
          const n=input(id==='row'?t('行数','Rows'):t('列数','Columns'),String(count(id)),'number');
          n.required=true;n.min='1';n.max=String(limit(id)-start[id]+1);n.step='1';n.disabled=action!==id;
          amounts.set(id,n);row.append(n);
        }
      }
      modal(insert?t('插入','Insert'):t('删除','Delete'),body,()=>{
        if(action==='row'||action==='column')return insert?insertAt(action,false,amounts.get(action)?.valueAsNumber??1):remove(action);
        return insert ? command('insertCells',{range,direction:action==='right'?'right':'down'})
          : command('deleteCells',{range,direction:action==='up'?'up':'left'});
      });
    }
    const direction=(side:Side,label:string):Operation=>{
      const axis=side==='above'||side==='below'?'row':'column';
      const after=side==='below'||side==='right';
      const max=limit(axis)-(after?end[axis]+1:start[axis])+1;
      return {label,count:count(axis),max,icon:axis==='row'?'rows-3':'columns-3',disabled:modify(axis,true)||max<1,
        run:()=>{},insert:n=>send(()=>insertAt(axis,after,n))};
    };
    const shiftItem=(insert:boolean):Operation=>({label:insert?t('插入单元格…','Insert cells…'):t('删除单元格…','Delete cells…'),
      icon:'table-cells-split',disabled:modify('row',insert)&&modify('column',insert)&&protection.sheet===true,run:()=>shift(insert)});
    const branch=(label:string,icon:string,entries:Operation[]):Operation=>({label,icon,branch:()=>entries,run:()=>{}});
    const entries:Operation[]=[
      measure('row',['行高','Row height']),fit('row',t('最适合的行高','AutoFit row height')),
      {...measure('column',['列宽','Column width']),separated:true},fit('column',t('最适合列宽','AutoFit column width')),
      measure('default',['标准列宽','Default column width']),
      {...branch(t('插入单元格','Insert cells'),'table-cells-split',[shiftItem(true),
        {...direction('above',t('在上方插入行','Insert rows above')),separated:true},
        direction('below',t('在下方插入行','Insert rows below')),direction('left',t('在左侧插入列','Insert columns left')),
        direction('right',t('在右侧插入列','Insert columns right'))]),separated:true},
      branch(t('删除单元格','Delete cells'),'trash-2',[shiftItem(false),
        {label:t('删除行','Delete rows'),disabled:modify('row',false),run:()=>send(()=>remove('row')),separated:true},
        {label:t('删除列','Delete columns'),disabled:modify('column',false),run:()=>send(()=>remove('column'))},
        {...blankRows,separated:true,disabled:modify('row',false)}]),
      {...branch(t('隐藏与取消隐藏','Hide and unhide'),'eye',[
        toggle('row',true,t('隐藏行','Hide rows')),toggle('column',true,t('隐藏列','Hide columns')),
        {...toggle('row',false,t('取消隐藏行','Unhide rows')),separated:true},toggle('column',false,t('取消隐藏列','Unhide columns'))]),separated:true},
    ];
    function menu(owner:HTMLElement,list:Operation[],child=false){
      const panel=element('div','menu sheet-axes-menu');
      panel.setAttribute('role','menu');
      let close:(()=>void)|undefined;
      let timer:number|undefined;
      for(const item of list){
        if(item.separated)panel.append(element('hr','menu-separator'));
        const execute=()=>{
          if(item.disabled)return;
          if(item.branch){openBranch();return}
          if(amount&&!amount.reportValidity())return;
          app.popups.closeAll();
          if(amount&&item.insert)item.insert(amount.valueAsNumber);
          else item.run();
        };
        const line=button(item.label,execute);
        const openBranch=()=>{
          if(line.ariaExpanded==='true')return;
          close?.();
          if(!item.branch)return;
          line.ariaExpanded='true';
          close=menu(line,item.branch(),true);
        };
        line.disabled=!!item.disabled;line.setAttribute('role','menuitem');
        if(item.icon)line.prepend(icon(item.icon));
        if(item.branch){line.setAttribute('aria-haspopup','menu');line.append(icon('chevron-right'))}
        if(!child)line.onpointerenter=()=>{
          window.clearTimeout(timer);
          timer=window.setTimeout(()=>{if(line.isConnected&&line.matches(':hover'))openBranch()},180);
        };
        const amount=item.insert?input(item.label+' · '+t('数量','Count'),String(item.count),'number'):undefined;
        if(amount){
          amount.required=true;amount.min='1';amount.step='1';amount.max=String(item.max);amount.disabled=line.disabled;
          const holder=element('div','sheet-axis-count');
          const confirm=button(t('确定','Apply')+' · '+item.label,execute,'check');
          confirm.disabled=line.disabled;
          amount.onkeydown=event=>{if(event.key==='Enter'){event.preventDefault();execute()}};
          holder.append(line,amount,confirm);panel.append(holder);
        }else panel.append(line);
      }
      panel.onkeydown=event=>{
        if(event.target instanceof HTMLInputElement)return;
        if(event.key==='ArrowLeft'&&child){event.preventDefault();app.popups.close();owner.focus();return}
        if(event.key==='ArrowRight'&&event.target instanceof HTMLButtonElement&&event.target.hasAttribute('aria-haspopup')){
          event.preventDefault();event.target.click();return;
        }
        if(!['ArrowUp','ArrowDown','Home','End'].includes(event.key))return;
        event.preventDefault();
        const all=Array.from(panel.querySelectorAll<HTMLButtonElement>('button[role=menuitem]:not(:disabled)'));
        const i=all.findIndex(item=>item===document.activeElement);
        const next=event.key==='Home'?0:event.key==='End'?all.length-1:(i+(event.key==='ArrowDown'?1:all.length-1))%all.length;
        all[next]?.focus();
      };
      const dispose=app.popups.open(child?owner:owner.getBoundingClientRect(),panel,!child,false,child?'right':'bottom',()=>{
        window.clearTimeout(timer);if(child)owner.ariaExpanded='false';
      });
      panel.querySelector<HTMLButtonElement>('button:not(:disabled)')?.focus({preventScroll:true});
      return dispose;
    }
    menu(anchor,entries);
  }
  const control=tools.action(['行和列','Rows and columns'],'grid-2x2',open,
    {disabled:!selection||(selection.ranges?.length??1)>1});
  control.setAttribute('aria-haspopup','menu');
  return control;
}
