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
import { optionalField } from '@mokrew/contracts/field-values';
import type { SheetArrangement } from '@mokrew/contracts/workbook-window';
import type { SheetWorkbench } from './sheet-workbench.js';
import {sheetWindows,windowAction,windowZoom} from './sheet-window-state.js';

export function windowTools(view:SheetWorkbench){
  const {tools}=view;
  const invoke=window.mokrew?.sheetWindow;
  const act=(mode:SheetArrangement|'sync'|'reset')=>tools.app.act(async()=>{await invoke?.(mode)});
  const disabled=!view.openSheetWindow||!invoke;
  const t=(zh:string,en:string)=>tools.label([zh,en]);
  const pair=windowAction(tools.action(['并排比较','View side by side'],'columns-2',anchor=>{
    const list=sheetWindows(),other=list.filter(w=>!w.current);
    const start=(target?:number)=>tools.app.act(async()=>{await invoke?.('pair',{...optionalField('target', target),...optionalField('zoom', windowZoom())})});
    if(other.length>1&&!list.some(w=>w.current&&w.paired)){
      tools.app.popups.menu(anchor,other.map(w=>({label:w.title,run:()=>start(w.id)})));
    }else start(other[0]?.id);
  }), 'pair');
  const sync=windowAction(tools.action(['同步滚动','Synchronous scrolling'],'arrow-down-up',()=>act('sync')), 'sync');
  const reset=windowAction(tools.action(['重设位置','Reset window position'],'move',()=>act('reset')), 'reset');
  return [
    tools.action(['新建窗口','New window'],'app-window',()=>view.openSheetWindow && tools.app.act(view.openSheetWindow),{disabled}),
    tools.menu(['重排窗口','Arrange windows'],'panels-top-left',[
      ...([['horizontal','水平平铺','Tile horizontally'],['vertical','垂直平铺','Tile vertically'],['cascade','层叠','Cascade']] as const).map(
        ([mode,zh,en])=>({label:t(zh,en),run:()=>act(mode),disabled}))]),
    pair,sync,reset,
    ...(tools.app.sheetWindow?[tools.action(['关闭窗口','Close window'],'x',()=>window.close())]:[]),
    tools.action(['切换窗口','Switch window'],'panels-top-left',anchor=>tools.app.act(async()=>{
      const windows=await invoke?.('list').then(list=>list.filter(w=>w.ready));
      if(!windows?.length)return;
      tools.app.popups.menu(anchor,windows.map(w=>({label:w.title,checked:w.current,
        run:()=>tools.app.act(async()=>{await invoke?.('focus',w.id)})})));
    }),{disabled}),
  ];
}
