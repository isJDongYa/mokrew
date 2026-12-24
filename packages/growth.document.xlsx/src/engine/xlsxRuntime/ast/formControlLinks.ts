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
import { sheetColumn, sheetRange } from '@mokrew/document/sheet-layout';
import type { XlsxReadAst } from './agentView.js';
import { formattedXlsxValue, scalarValue } from './cellDisplay.js';

type Control = {
  sourceState?:Readonly<{checked:boolean;mixed?:boolean}|{value?:number}>;
  id:string; kind:string; linkedCell?:string; inputRange?:string; checked:boolean; mixed?:boolean;
  value?:number; min?:number; max?:number; items?:string[]; readOnly?:boolean; radioIndex?:number; disabled?:boolean;
};

function area(ast:Omit<XlsxReadAst, "kind">, owner:string, address:string) {
  const range=typeof address==='string' && sheetRange(address);
  if (!range) return;
  const sheet=range.sheet===undefined ? ast.worksheets.get(owner) :
    [...ast.worksheets.values()].find(item=>item.name.toLowerCase()===range.sheet?.toLowerCase());
  if (!sheet || sheet.pages || sheet.opaqueSource) return;
  const {start,end}=range;
  const prefix=sheet.id===owner?'':"'" + sheet.name.replaceAll("'","''") + "'!";
  const absolute=(p:typeof start)=>'$'+sheetColumn(p.column)+'$'+p.row;
  const length=end.row-start.row+end.column-start.column+1;
  if ((start.row!==end.row && start.column!==end.column) || length<1 || length>256) return;
  return {sheet,start,end,length,reference:prefix+absolute(start)+(length===1 ? '' : ':'+absolute(end))};
}

function inputItems(ast:Omit<XlsxReadAst, "kind">, owner:string,address:string) {
  const range=area(ast,owner,address);
  if (!range) return;
  const {sheet,start,end,length}=range;
  const items=Array<string>(length).fill('');
  for (const cell of sheet.cells) {
    if (cell.row<start.row || cell.row>end.row || cell.column<start.column || cell.column>end.column) continue;
    items[cell.row-start.row+cell.column-start.column]=formattedXlsxValue(ast,sheet,cell);
  }
  return {inputRange:range.reference,items};
}

export function prepareXlsxFormControl(ast:XlsxReadAst,command:import('../spreadsheet/commandProtocol.js').FormEdit) {
  if (command.kind!=='sheet.setFormControlProperties' || command.inputRange===undefined || command.inputRange==='') return command;
  const list=inputItems(ast,String(command.sheetId),command.inputRange ?? '');
  if (!list) throw new Error('请选择本工作簿内连续的单行或单列作为控件输入范围，最多 256 项。');
  return {...command,...list};
}

function linkedValue(ast:Omit<XlsxReadAst, "kind">, owner:string, address:string) {
  const range=area(ast,owner,address);
  if (range?.length!==1) return;
  const {sheet,start}=range;
  const cell=sheet.cells.find(cell=>cell.row===start.row && cell.column===start.column);
  return cell ? scalarValue(cell,ast.sharedStrings) : null;
}

function state(control:Control,value:ReturnType<typeof linkedValue>) {
  if(control.kind==='radio') {
    if (!control.radioIndex || !Number.isInteger(value) && value!==null) return;
    const checked=control.radioIndex===value;
    if(checked!==control.checked || control.mixed) {
      return {checked};
    }
  } else if (control.kind==='checkbox') {
    if (value===null || typeof value==='boolean' || value===0 || value===1) {
      const checked=Boolean(value);
      if (checked!==control.checked || control.mixed) return {checked};
    }
  } else if (typeof value==='number' && Number.isInteger(value) && value!==control.value) {
    const valid=control.items ? value>=0 && value<=control.items.length :
      value>=(control.min??0) && value<=(control.max??100);
    if (valid) return {value};
  }
}

// Linked cells and list ranges are the live values. Preserve a conflicting
// source cache for the editor without changing the part on a read-only open.
export function bindXlsxControlState(ast:Omit<XlsxReadAst, "kind"> & {conditionalStyles?: readonly unknown[]},worksheets:Map<string,unknown>,options:{deferInputRanges?:boolean}={}) {
  for (const owner of ast.worksheets.values()) {
    if (!owner.drawings?.some(obj=>obj.control)) continue;
    let changed=false;
    const drawings=owner.drawings.map(drawing=>{
      const control=drawing.control as Control|undefined;
      if (!control) return drawing;
      const list=control.inputRange && !options.deferInputRanges ? inputItems(ast,owner.id,control.inputRange) : undefined;
      const newItems=list && JSON.stringify(list.items)!==JSON.stringify(control.items);
      const value=control.linkedCell && !control.readOnly ? linkedValue(ast,owner.id,control.linkedCell) : undefined;
      const {sourceState,...fields}=control;
      const stored=sourceState ? {...fields,...sourceState} : fields;
      if (newItems) stored.items=list.items;
      const live=value==null ? undefined : state(stored,value);
      if (!newItems && !sourceState && !live) return drawing;
      changed=true;
      if (!live) return Object.freeze({...drawing,control:Object.freeze(stored)});
      const flags='checked' in live;
      const source=flags ? {checked:stored.checked,mixed:stored.mixed} : {value:stored.value};
      const bound={...stored,...live,...(flags && {mixed:false}),sourceState:Object.freeze(source)};
      return Object.freeze({...drawing,control:Object.freeze(bound)});
    });
    if (changed) worksheets.set(owner.id,Object.freeze({...owner,drawings:Object.freeze(drawings)}));
  }
}

// This pass follows recalculation once for the whole transaction. It only refreshes
// cached control properties, never writes back to a source cell or evaluates a macro.
export function changedXlsxFormControls(before:XlsxReadAst,after:XlsxReadAst) {
  const changes: Array<{sheetId:string;controlId:string;checked?:boolean;value?:number;items?:string[]}>=[];
  for (const owner of after.worksheets.values()) {
    for (const drawing of owner.drawings??[]) {
      const control=drawing.control as Control | undefined;
      if (!control || control.readOnly) continue;
      const {linkedCell,inputRange}=control;
      let next: { checked: boolean; value?: undefined; } | { value: number; checked?: undefined; } | undefined,items: string[] | undefined;
      if (linkedCell) {
        const value=linkedValue(after,owner.id,linkedCell);
        if (value!==undefined && value!==linkedValue(before,owner.id,linkedCell)) {
          next=state(control.sourceState ? {...control,...control.sourceState} : control,value);
          if (next && control.kind==='radio' && control.disabled) throw Error('返回值会更改已禁用的选项按钮。');
        }
      }
      if (inputRange) {
        const list=inputItems(after,owner.id,inputRange);
        if (list && JSON.stringify(list.items)!==JSON.stringify(control.items)
          && JSON.stringify(list.items)!==JSON.stringify(inputItems(before,owner.id,inputRange)?.items)) items=list.items;
      }
      if (next || items) changes.push({sheetId:owner.id,controlId:control.id,...next,...(items?{items}:{})});
    }
  }
  return changes;
}
