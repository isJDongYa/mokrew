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
import { itemAt } from '@mokrew/contracts/field-values';
import { functionProfile } from '../compatibility/profiles.js';
import { documentTarget } from '@mokrew/contracts/document-review';
import { sheetAddress, sheetSplitPanes, type SheetView, type sheetAxes } from '@mokrew/document/sheet-layout';

type Mode={ mode?:string; referenceMode?:string; calculationCompleted?:boolean; calculateOnSave?:boolean };
type Bounds={top:number;bottom:number;left:number;right:number};
type Axes=ReturnType<typeof sheetAxes>;

function displayArea(axes:Axes,view:SheetView|undefined,bounds:Bounds) {
  const pane=view?.pane;
  const frozen=pane?.state?.startsWith('frozen');
  const origin=sheetAddress(pane?.topLeftCell??'');
  const row=frozen?Math.max(0,pane?.ySplit??0):0;
  const column=frozen?Math.max(0,pane?.xSplit??0):0;
  const split=sheetSplitPanes(view,axes);
  const windows=frozen
    ? (row?[0,1]:[0]).flatMap(y=>(column?[0,1]:[0]).map(x=>({
        name:y?(x?'bottomRight':'bottomLeft'):(x?'topRight':'topLeft'),
        row:row&&!y?1:origin?.row??row+1,column:column&&!x?1:origin?.column??column+1,
      })))
    : split.panes;
  const panes=windows.map(p=>({name:p.name,row:p.row,column:p.column,
    x:axes.columns.offset(p.column),y:axes.rows.offset(p.row)}));
  return {panes,active:panes.find(p=>p.name===pane?.activePane)?.name??itemAt(panes, 0).name,
    bounds:{...bounds,x:axes.columns.offset(bounds.left),y:axes.rows.offset(bounds.top),
      rightEdge:axes.columns.offset(bounds.right+1),bottomEdge:axes.rows.offset(bounds.bottom+1)}};
}

// Keep just the active window. Geometry depends on the resolved axes and
// environment, while values and formulas are always read from the live AST.
export class WorkbookDisplayWindow {
  private last?: {axes:Axes;key:string;area:ReturnType<typeof displayArea>};
  clear(){this.last=undefined}
  project(input:unknown,revision:readonly number[],axes:Axes,view:SheetView|undefined,bounds:Bounds,calc?:Mode) {
    if(input===undefined){this.clear();return}
    const target=documentTarget(input);
    if(target.purpose!=='display')throw new TypeError('网格读取需要显示目标');
    const key=JSON.stringify([target,revision,bounds]);
    const last=this.last;
    const cached=last?.axes===axes && last.key===key;
    const area=cached ? last.area : displayArea(axes,view,bounds);
    if(!cached)this.last={key,axes,area};
    return {target,cacheHit:cached,position:structuredClone(area),
      functions:functionProfile(target),
      references:calc?.referenceMode??'A1',calculation:calc?.mode??'auto',
      pending:calc?.calculationCompleted===false,calculateOnSave:calc?.calculateOnSave!==false};
  }
}
