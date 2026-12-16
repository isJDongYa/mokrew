import {sheetWindows,windowAction,windowZoom} from './sheet-window-state.js';
import {type MenuAction} from './dom.js';
import {sheetCaptureAction} from './sheet-capture-tools.js';
import type {OfficeView,SheetSelection} from './office-workbench.js';

export function windowTools(view:OfficeView){
  const {tools}=view;
  const invoke=window.mokrew?.sheetWindow;
  const act=(mode:string)=>tools.app.act(async()=>{await invoke?.(mode)});
  const disabled=!view.openSheetWindow||!invoke;
  const t=(zh:string,en:string)=>tools.label([zh,en]);
  const pair=windowAction(tools.action(['并排比较','View side by side'],'columns-2',anchor=>{
    const list=sheetWindows(),other=list.filter(w=>!w.current);
    const start=(target?:number)=>tools.app.act(async()=>{await invoke?.('pair',{target,zoom:windowZoom()})});
    if(other.length>1&&!list.some(w=>w.current&&w.paired)){
      tools.app.popups.menu(anchor,other.map(w=>({label:w.title,run:()=>start(w.id)})));
    }else start(other[0]?.id);
  }), 'pair');
  const sync=windowAction(tools.action(['同步滚动','Synchronous scrolling'],'arrow-down-up',()=>act('sync')), 'sync');
  const reset=windowAction(tools.action(['重设位置','Reset window position'],'move',()=>act('reset')), 'reset');
  return [
    tools.action(['新建窗口','New window'],'app-window',()=>tools.app.act(view.openSheetWindow!),{disabled}),
    tools.menu(['重排窗口','Arrange windows'],'panels-top-left',[
      ...[['horizontal','水平平铺','Tile horizontally'],['vertical','垂直平铺','Tile vertically'],['cascade','层叠','Cascade']].map(
        ([mode,zh,en])=>({label:t(zh!,en!),run:()=>act(mode!),disabled}))]),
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

export function captureTool(view:OfficeView,selected:()=>SheetSelection|undefined,locked:boolean,extra:MenuAction[]=[]){
  const {tools}=view;
  const capture=window.mokrew?.sheetCapture;
  const t=(zh:string,en:string)=>tools.label([zh,en]);
  const pref='mokrew:sheet:capture-hide';
  const items=[sheetCaptureAction(view,selected,'rectangle'),sheetCaptureAction(view,selected,'ellipse'),
    ...extra,sheetCaptureAction(view,selected,'screen')];
  return tools.menu(['截屏','Screen capture'],'camera',[
    ...items.map(item=>({...item,disabled:locked||item.disabled})),
    {label:t('截屏时隐藏当前窗口','Hide window during capture'),get checked(){return localStorage.getItem(pref)==='1'},
      run:()=>localStorage.setItem(pref,localStorage.getItem(pref)==='1'?'0':'1')},
    {label:t('截屏工具窗口','Screen capture settings'),disabled:!capture,run:()=>tools.app.act(async()=>{await capture?.(false,true)})},
  ]);
}
