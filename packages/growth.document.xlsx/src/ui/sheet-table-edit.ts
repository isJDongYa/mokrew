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
import type { EditOf, SheetTools } from './sheet-workbench.js';
import {sheetRange,sheetColumn} from '@mokrew/document/sheet-layout';
import { button, element, input } from '@mokrew/workbench/ui/elements';
import { numeric, records, stringValue, type Fields } from '@mokrew/contracts/field-values';

import {gridPickButton} from './sheet-tool-controls.js';
import type {RangePicker} from './sheet-page-setup.js';

type TableEdit = {
  tools: SheetTools;
  sheets: Fields[];
  sheet: Fields;
  table: Fields;
  definedNames: () => Fields[];
  currentSheet: () => string | undefined;
  tableCommand: (action:string,properties?:Omit<EditOf<'sheet.manageStructuredTable'>,'action'|'kind'|'sheetId'>)=>EditOf<'sheet.manageStructuredTable'>;
  pick: RangePicker;
  preview: (range:string)=>(()=>void)|undefined;
};

function tableAddress(value:string,absolute:boolean):string {
  const area=sheetRange(value);
  if(!area)return value;
  const marker=absolute?'$':'';
  const address=({column,row}:typeof area.start)=>marker+sheetColumn(column)+marker+row;
  return (absolute?'=':'')+address(area.start)+':'+address(area.end);
}

export function tableEditControls({tools,sheets,sheet,table,definedNames,currentSheet,tableCommand,pick,preview}:TableEdit) {
  const {app}=tools;
  const local=(zh:string,en:string)=>tools.label([zh,en]);
  const current=()=>currentSheet()===sheet.id;
  const okLabel=local('确定','OK'),cancelLabel=local('取消','Cancel');
  const position=(width:number,height:number)=>new DOMRect(Math.max(6,(innerWidth-width)/2),Math.max(6,(innerHeight-height)/2),0,0);
  const prompt=(message:string,confirm?:()=>void,closed?:()=>void)=>{
    const box=element('div','menu sheet-table-message');
    box.setAttribute('role','alertdialog');
    box.setAttribute('aria-modal','true');
    box.setAttribute('aria-label',message);
    const symbol=element('span','sheet-table-symbol',confirm?'i':'!');
    symbol.dataset.kind=confirm?'info':'warning';
    symbol.setAttribute('aria-hidden','true');
    const actions=element('div','sheet-table-actions');
    if(confirm)actions.append(button(cancelLabel,()=>app.popups.close(true)));
    const ok=button(okLabel,()=>{
      app.popups.close(true);
      if(current())confirm?.();
    });
    ok.classList.add('primary-button');
    actions.append(ok);
    box.append(symbol,element('span','',message),actions);
    app.popups.open(position(340,146),box,false,true,'bottom',closed);
    ok.focus();
  };

  const original=stringValue(table.name);
  const caption=local('表名称','Table name');
  const nameField=element('label','sheet-table-name-control');
  const name=input(caption,original);
  name.classList.add('office-select');
  nameField.append(document.createTextNode(caption+local('：',':')),name);
  name.onfocus=()=>name.select();
  // The editor commits the name field on focus loss, including Escape. Both paths
  // share the same guards. The resize and conversion dialogs cancel on Escape.
  const finishName=()=>{
    if(!name.isConnected||name.readOnly||!current())return;
    const value=name.value.trim();
    if(value===original){name.value=original;return}
    // Match the engine's defined-name rules, including R1C1 and reserved R/C.
    const invalid=!value||[...value].length>255||!/^[\p{L}_\\][\p{L}\p{N}_.\\]*$/u.test(value)
      ||/^(?:[RC]|[A-Z]{1,3}[1-9]\d*|R\d+C\d+)$/iu.test(value);
    const matches=(other:unknown)=>stringValue(other).toLowerCase()===value.toLowerCase();
    const duplicate=sheets.some(s=>records(s.tables).some(t=>(s.id!==sheet.id||t.id!==table.id)
      &&(matches(t.name)||matches(t.displayName))))||definedNames().some(n=>!n.scopeSheetId&&matches(n.name));
    if(invalid||duplicate){
      name.value=original;
      prompt(invalid?local('该名称无效。请使用字母或下划线开头，不要使用单元格地址、空格或特殊字符。','Enter a valid table name. Avoid cell references, spaces and special characters.'):
        local('该名称已存在。请输入其他名称。','That name already exists. Enter a different name.'),undefined,()=>{
          if(name.isConnected)name.select();
        });
      return;
    }
    name.readOnly=true;
    app.act(async()=>{
      try{await tools.dispatch({kind:'sheet.updateTable',sheetId:stringValue(sheet.id),tableId:stringValue(table.id),name:value})}
      finally{name.readOnly=false}
    });
  };
  name.onblur=finishName;
  name.onkeydown=event=>{
    if(event.isComposing||!['Escape','Enter'].includes(event.key))return;
    event.preventDefault();
    event.stopPropagation();
    name.blur();
  };

  const resize=tools.action(['调整表格大小','Resize table'],'scan',()=>{
    if(!current())return;
    const old=sheetRange(stringValue(table.range));
    if(!old)return;
    const panel=element('div','menu form-popover sheet-table-resize-dialog');
    const title=local('调整表大小','Resize Table');
    panel.setAttribute('role','dialog');
    panel.setAttribute('aria-label',title);
    panel.setAttribute('aria-modal','true');
    const form=element('form');
    const entry=input(local('表格范围','Table range'),tableAddress(stringValue(table.range),true));
    const address=element('div','sheet-table-range');
    const select=gridPickButton(app,panel,entry,change=>pick(value=>change(tableAddress(value,true))));
    address.append(entry,select);
    const footer=element('div','sheet-table-actions');
    const submit=element('button','primary-button',okLabel);
    submit.type='submit';
    footer.append(button(cancelLabel,()=>app.popups.close(true)),submit);
    const area=()=>{
      const result=sheetRange(entry.value);
      if(!result||result.sheet&&result.sheet.toLowerCase()!==stringValue(sheet.name).toLowerCase())return;
      return result;
    };
    let restore:(()=>void)|undefined;
    const show=()=>{
      restore?.();
      restore=area()?preview(tableAddress(entry.value,false)):undefined;
    };
    entry.oninput=show;
    entry.onkeydown=event=>{
      if(event.key!=='Enter'||event.isComposing)return;
      event.preventDefault();
      form.requestSubmit();
    };
    form.append(element('strong','',title),element('div','',local('为表选择新的数据区域(S)','Select the new data range for your table')),address,
      element('div','sheet-table-guidance',local('注意：标题必须保留在同一行，结果表区域必须与原始表区域重叠。','Keep headers in the same row. The new range must overlap the original table.')),footer);
    panel.append(form);
    form.onsubmit=event=>{
      event.preventDefault();
      if(submit.disabled||!current())return;
      const range=area();
      const invalid=!range||range.start.row!==old.start.row||range.end.column<old.start.column||range.start.column>old.end.column||
        range.end.row<range.start.row+numeric(table.headerRowCount)+numeric(table.totalsRowCount);
      if(invalid){
        prompt(local('您所指定的区域无效。标题必须保留在同一行，并且结果必须与原表重叠。表必须包含标题行以及至少一行数据。请指定一个有效的表。',
          'Invalid range. Keep the headers on the same row, overlap the original table and include at least one data row.'),undefined,()=>entry.select());
        return;
      }
      const target=tableAddress(entry.value,false);
      if(target===table.range){app.popups.close(true);return}
      submit.disabled=true;
      app.act(async()=>{
        try{
          await tools.dispatch(tableCommand('resize',{range:target}));
          if(panel.isConnected)app.popups.close();
        }finally{submit.disabled=false}
      });
    };
    app.popups.open(position(400,196),panel,true,false,'bottom',()=>restore?.());
    entry.select();
    show();
  });
  resize.classList.add('sheet-table-main');
  const tableConvert=tools.action(['转换为区域','Convert to range'],'table-2',()=>{
    if(current())prompt(local('是否将表转换为普通区域？','Convert the table to a normal range?'),()=>{
      app.act(()=>tools.dispatch(tableCommand('convert')));
    });
  });
  return {tableProperties:tools.group(['属性','Properties'],nameField,resize),tableConvert};
}
