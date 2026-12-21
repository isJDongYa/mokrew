import { sheetColumn, sheetRange } from '@mokrew/document/sheet-layout';
import type { XlsxReadAst } from './agentView.js';
import { formattedXlsxValue, scalarValue } from './cellDisplay.js';

type Control = {
  id:string; kind:string; linkedCell?:string; inputRange?:string; checked:boolean; mixed?:boolean;
  value?:number; min?:number; max?:number; items?:string[]; readOnly?:boolean; radioIndex?:number; disabled?:boolean;
};

function area(ast:XlsxReadAst, owner:string, address:string) {
  const range=typeof address==='string' && sheetRange(address);
  if (!range) return;
  const sheet=range.sheet===undefined ? ast.worksheets.get(owner) :
    [...ast.worksheets.values()].find(item=>item.name.toLowerCase()===range.sheet!.toLowerCase());
  if (!sheet || sheet.pages || sheet.opaqueSource) return;
  const {start,end}=range;
  const prefix=sheet.id===owner?'':"'" + sheet.name.replaceAll("'","''") + "'!";
  const absolute=(p:typeof start)=>'$'+sheetColumn(p.column)+'$'+p.row;
  const length=end.row-start.row+end.column-start.column+1;
  if ((start.row!==end.row && start.column!==end.column) || length<1 || length>256) return;
  return {sheet,start,end,length,reference:prefix+absolute(start)+(length===1 ? '' : ':'+absolute(end))};
}

function inputItems(ast:XlsxReadAst, owner:string,address:string) {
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

export function prepareXlsxFormControl(ast:XlsxReadAst,command:Record<string,unknown>) {
  if (command.kind!=='sheet.setFormControlProperties' || command.inputRange===undefined || command.inputRange==='') return command;
  const list=inputItems(ast,String(command.sheetId),command.inputRange as string);
  if (!list) throw new Error('请选择本工作簿内连续的单行或单列作为控件输入范围，最多 256 项。');
  return {...command,...list};
}

function linkedValue(ast:XlsxReadAst, owner:string, address:string) {
  const range=area(ast,owner,address);
  if (range?.length!==1) return;
  const {sheet,start}=range;
  const cell=sheet.cells.find(cell=>cell.row===start.row && cell.column===start.column);
  return cell ? scalarValue(cell,ast.sharedStrings) : null;
}

function state(control:Control,value:ReturnType<typeof linkedValue>) {
  if(control.kind==='radio') {
    const checked=control.radioIndex===value;
    if(checked!==control.checked || control.mixed) {
      if(control.disabled)throw Error('返回值会更改已禁用的选项按钮。');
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

// A producer can save a stale itemLst, or omit it entirely. A valid
// fmlaRange supplies the list in both cases without dirtying the package.
export function bindXlsxControlRanges(ast:XlsxReadAst,worksheets:Map<string,unknown>) {
  for (const owner of ast.worksheets.values()) {
    if (!owner.drawings?.some(obj=>(obj.control as Control|undefined)?.inputRange)) continue;
    let changed=false;
    const drawings=owner.drawings.map(drawing=>{
      const control=drawing.control as Control|undefined;
      if (!control?.inputRange) return drawing;
      const list=inputItems(ast,owner.id,control.inputRange);
      if (!list || JSON.stringify(list.items)===JSON.stringify(control.items)) return drawing;
      changed=true;
      return Object.freeze({...drawing,control:Object.freeze({...control,items:Object.freeze(list.items)})});
    });
    if (changed) worksheets.set(owner.id,Object.freeze({...owner,drawings:Object.freeze(drawings)}));
  }
}

// This pass follows recalculation once for the whole transaction. It only refreshes
// cached control properties, never writes back to a source cell or evaluates a macro.
export function changedXlsxFormControls(before:XlsxReadAst,after:XlsxReadAst) {
  const changes=[];
  for (const owner of after.worksheets.values()) {
    for (const drawing of owner.drawings??[]) {
      const control=drawing.control as Control | undefined;
      if (!control || control.readOnly) continue;
      const {linkedCell,inputRange}=control;
      let next,items;
      if (linkedCell) {
        const value=linkedValue(after,owner.id,linkedCell);
        if (value!==undefined && value!==linkedValue(before,owner.id,linkedCell)) next=state(control,value);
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
