import {type MenuAction} from './dom.js';
import {sheetCaptureAction} from './sheet-capture-tools.js';
import type {OfficeView,SheetSelection} from './office-workbench.js';

export function windowTools(view:OfficeView){
  const {tools}=view;
  const invoke=window.mokrew?.sheetWindow;
  const act=(mode:string)=>tools.app.act(async()=>{await invoke?.(mode)});
  const disabled=!view.openSheetWindow||!invoke;
  const t=(zh:string,en:string)=>tools.label([zh,en]);
  return [
    tools.action(['新建窗口','New window'],'app-window',()=>tools.app.act(view.openSheetWindow!),{disabled}),
    tools.menu(['重排窗口','Arrange windows'],'panels-top-left',[
      ...[['vertical','垂直平铺','Tile vertically'],['horizontal','水平平铺','Tile horizontally'],['cascade','层叠','Cascade']].map(
        ([mode,zh,en])=>({label:t(zh!,en!),run:()=>act(mode!),disabled}))]),
    tools.action(['并排查看','View side by side'],'columns-2',()=>act('pair'),{disabled}),
    tools.action(['同步滚动','Synchronous scrolling'],'arrow-down-up',anchor=>tools.app.act(async()=>{
      const result=await invoke?.('sync');anchor.setAttribute('aria-pressed',String(!!result?.[0]?.linked));
    }),{disabled}),
    tools.action(['重设窗口位置','Reset window position'],'move',()=>act('reset'),{disabled}),
    ...(tools.app.sheetWindow?[tools.action(['关闭窗口','Close window'],'x',()=>window.close())]:[]),
    tools.action(['切换窗口','Switch window'],'panels-top-left',anchor=>tools.app.act(async()=>{
      const windows=await invoke?.('list');
      if(!windows?.length)return;
      tools.app.popups.menu(anchor,windows.map(w=>({label:w.title,checked:w.focused,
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
