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
import type { SheetWindowInfo } from '@mokrew/contracts/workbook-window';
import type { Tab } from '@mokrew/workbench/workbench';
import { canOpenDocument } from '@mokrew/workbench/ui/document-modules';

type Viewport={
  zoom():number|undefined; setZoom(value:number):void; move(x:number,y:number):void; link(value:boolean):void;
};
let frames:SheetWindowInfo[]=[];
let viewport:Viewport|undefined;
let current:AbortSignal|undefined;

export const sheetWindows=()=>frames.filter(w=>w.ready);
export const nativeSheetGroup=()=>frames.find(w=>w.current)?.windowGroup;
export const windowZoom=()=>viewport?.zoom();
export function windowAction(button:HTMLButtonElement,action:'pair'|'sync'|'reset'){
  button.dataset.sheetWindowAction=action;
  updateControl(button);
  return button;
}
function updateControl(button:HTMLButtonElement){
  const owner=frames.find(w=>w.current&&w.ready);
  const action=button.dataset.sheetWindowAction;
  button.disabled=!owner||(action==='pair'?sheetWindows().length<2:!owner.paired);
  if(action!=='reset')button.setAttribute('aria-pressed',String(!!(action==='pair'?owner?.paired:owner?.linked)));
}
function refresh(list:SheetWindowInfo[]){
  const linked=frames.find(w=>w.current)?.linked;
  frames=list;
  const owner=list.find(w=>w.current&&w.ready);
  if(owner)document.title=owner.title+' — Mokrew';
  if(owner?.linked!==linked)viewport?.link(!!owner?.linked);
  document.querySelectorAll<HTMLButtonElement>('button[data-sheet-window-action]').forEach(updateControl);
}
export function bindSheetWindow(tab:Tab,signal:AbortSignal,changed:(revision:number)=>void) {
  const bridge=window.mokrew;
  const resource=tab.resource;
  if(!bridge?.onSheetScroll||!bridge.sheetWindow||!resource||!canOpenDocument(tab.name, 'xlsx'))return;
  current=signal;
  document.title=tab.name+' — Mokrew';
  const release=bridge.onSheetScroll(message=>{
    if(signal!==current)return;
    if('revision' in message)changed(message.revision);
    else if('zoom' in message)viewport?.setZoom(message.zoom);
    else if(frames.some(w=>w.current&&w.linked))viewport?.move(message.x,message.y);
  },list=>{if(signal===current)refresh(list)});
  void bridge.sheetWindow('bind',tab);
  signal.addEventListener('abort',()=>{
    release();
    queueMicrotask(()=>{
      if(current!==signal)return;
      current=undefined;
      refresh([]);
      document.title='Mokrew';
      void bridge.sheetWindow?.('unbind',resource);
    });
  },{once:true});
}
export function bindSheetViewport(view:Viewport,signal:AbortSignal){
  viewport=view;
  view.link(frames.some(w=>w.current&&w.linked));
  signal.addEventListener('abort',()=>{if(viewport===view)viewport=undefined},{once:true});
}
export function notifySheetRevision(revision:number){
  if(sheetWindows().length>1)void window.mokrew?.sheetWindow?.('changed',revision);
}
