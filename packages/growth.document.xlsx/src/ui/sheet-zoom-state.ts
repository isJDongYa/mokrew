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
import type { SpreadsheetEdit, SourceCommand } from './sheet-workbench.js';
import { omitUndefined, optionalField } from '@mokrew/contracts/field-values';
import {sheetAddress,type SheetView,type SheetPaneName} from '@mokrew/document/sheet-layout';

// Coalesce explicit view changes. Keep ordinary navigation local and submit
// one AST transaction only when the user elects to save the workbook.
type NativeView=SheetView & {
  workbookViewId?:number;view?:string;zoomScale?:number;
  zoomScaleNormal?:number;zoomScaleSheetLayoutView?:number;zoomScalePageLayoutView?:number;
};
type Target={id:string;kind?:string;view?:NativeView};
type Change={signature:string;value:number;storage?:string};
const zoomField=(view?:NativeView)=>view?.view==='pageBreakPreview'?'zoomScaleSheetLayoutView'
  :view?.view==='pageLayout'?'zoomScalePageLayoutView':'zoomScaleNormal';
const signature=(view?:NativeView)=>JSON.stringify([view?.workbookViewId??0,zoomField(view),
  view?.zoomScale??100,view?.[zoomField(view)]??null]);

type FrozenPosition={second:string;active:string;ranges:string[];activeCellId:number};
type SplitPosition=FrozenPosition & {topLeftCell:string;pane:SheetPaneName;visible:SheetPaneName[]};

function frozenPane(view:NativeView,position:FrozenPosition){
  const split=view.pane,cell=sheetAddress(position.active);
  if((split?.state!=='frozen'&&split?.state!=='frozenSplit')||!cell)return;
  const x=split.xSplit??0,y=split.ySplit??0;
  const right=x>0&&cell.column>x,below=y>0&&cell.row>y;
  const pane:SheetPaneName=below?(right?'bottomRight':'bottomLeft'):(right?'topRight':'topLeft');
  // A single scroller draws all frozen regions. Only the native quadrant
  // containing the active cell is replaced. Keep the other selections intact.
  const old=view.selections??[];
  const selections=old.filter(s=>(s.pane??'topLeft')!==pane);
  const target={pane,activeCell:position.active,activeCellId:position.activeCellId,ranges:position.ranges};
  const index=old.findIndex(s=>(s.pane??'topLeft')===pane);
  const prior=old[index];
  if(split.activePane===pane&&split.topLeftCell===position.second&&prior?.activeCell===target.activeCell
      &&(prior.activeCellId??0)===target.activeCellId&&JSON.stringify(prior.ranges)===JSON.stringify(target.ranges))return;
  selections.splice(index<0?selections.length:index,0,target);
  return {pane:{...split,state:split.state==='frozen'?'frozen' as const:'frozenSplit' as const,topLeftCell:position.second,activePane:pane},selections};
}
const splitKey=(view?:NativeView)=>JSON.stringify([view?.workbookViewId??0,view?.topLeftCell,
  view?.pane?.state,view?.pane?.xSplit,view?.pane?.ySplit,view?.pane?.activePane,
  view?.pane?.topLeftCell,view?.selections]);

export function worksheetZoomEdits(){
  const splits=new Map<string,{key:string;position:SplitPosition|FrozenPosition}>();
  function recordFrozen(sheet:Target,position:FrozenPosition){
    if(!sheet.view?.pane?.state?.startsWith('frozen')||position.activeCellId<0)return;
    splits.set(sheet.id,{key:splitKey(sheet.view),position});
  }
  function pendingFrozen(sheet:Target) {
    const edit=splits.get(sheet.id);
    if(!sheet.view?.pane||!edit||'visible' in edit.position||edit.key!==splitKey(sheet.view))return;
    const change=frozenPane(sheet.view,edit.position);
    if(change)return {kind:'sheet.setViewState' as const,sheetId:sheet.id,workbookViewId:sheet.view.workbookViewId??0,...change};
    return undefined;
  }
  function recordSplit(sheet:Target,position:SplitPosition){
    if(sheet.view?.pane?.state!=='split'||position.activeCellId<0)return;
    splits.set(sheet.id,{key:splitKey(sheet.view),position});
  }
  function trackingSplit(sheet:Target){
    const saved=splits.get(sheet.id);
    if(!saved)return false;
    if(saved.key===splitKey(sheet.view))return 'visible' in saved.position;
    splits.delete(sheet.id);
    return false;
  }
  const pending=new Map<string,Change>();
  function restore(sheet:Target,storage:string){
    // A normal reload keeps the local preference. A different native scale
    // (undo, redo or a concurrent AST edit) invalidates the preference.
    const current=signature(sheet.view);
    const saved=localStorage.getItem(storage+':native');
    if(saved!==null&&saved!==current)localStorage.setItem(storage,String(sheet.view?.zoomScale??100));
    localStorage.setItem(storage+':native',current);
    const edit=pending.get(sheet.id);
    if(edit&&edit.signature!==current)pending.delete(sheet.id);
  }
  function record(sheet:Target,value:number,storage?:string){
    if(sheet.kind&&sheet.kind!=='worksheet')return;
    if(!Number.isInteger(value)||value<10||value>400)return;
    if((sheet.view?.zoomScale??100)===value)pending.delete(sheet.id);
    else pending.set(sheet.id,{signature:signature(sheet.view),value,...optionalField('storage', storage)});
  }
  async function flush(sheets:readonly Target[],apply:(command:SpreadsheetEdit)=>Promise<void>){
    if(!pending.size&&!splits.size)return;
    const captured=[...pending];
    const live=new Map(sheets.map(sheet=>[sheet.id,sheet]));
    const commands:SourceCommand<'sheet.setViewState'>[]=captured.flatMap(([id,edit])=>{
      const sheet=live.get(id);
      if(!sheet||edit.signature!==signature(sheet.view))return [];
      const value=edit.value===100?null:edit.value;
      return [{kind:'sheet.setViewState',sheetId:id,workbookViewId:sheet.view?.workbookViewId??0,
        zoomScale:value,[zoomField(sheet.view)]:value}];
    });
    const positions=[...splits];
    for(const [id,edit] of positions){
      const view=live.get(id)?.view;
      if(!view?.pane||edit.key!==splitKey(view))continue;
      const p=edit.position;
      if(!('visible' in p)){
        const change=pendingFrozen({id,view});
        if(change)commands.push(change);
        continue;
      }
      if(view.pane.state!=='split')continue;
      const selections=p.visible.map(pane=>pane===p.pane
        ? {pane,activeCell:p.active,activeCellId:p.activeCellId,ranges:p.ranges}
        : view.selections?.find(s=>(s.pane??'topLeft')===pane)??{pane});
      commands.push({kind:'sheet.setViewState',sheetId:id,workbookViewId:view.workbookViewId??0,
        topLeftCell:p.topLeftCell,pane:{...view.pane,state:view.pane.state,topLeftCell:p.second,activePane:p.pane},selections});
    }
    if(commands.length)await apply({kind:'document.batch',commands});
    for(const [id,edit] of positions)if(splits.get(id)===edit)splits.delete(id);
    for(const [id,edit] of captured){
      if(pending.get(id)!==edit)continue;
      pending.delete(id);
      // Only the active sheet remounts during the transaction. Mark each
      // inactive sheet's new native scale too, so undo cannot revive the
      // pre-save local preference before the user next visits that sheet.
      const sheet=live.get(id);
      if(sheet&&edit.storage&&signature(sheet.view)===edit.signature){
        const value=edit.value===100?undefined:edit.value;
        const next=omitUndefined({...sheet.view,zoomScale:value,[zoomField(sheet.view)]:value});
        localStorage.setItem(edit.storage+':native',signature(next));
      }
    }
  }
  return {restore,record,recordSplit,recordFrozen,pendingFrozen,trackingSplit,flush};
}
