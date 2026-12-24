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
import type { MenuAction } from '@mokrew/workbench/ui/elements';

export type WordMenuEntry = MenuAction & { section:string; group?:string; subgroup?:string };
type CommandRow = [string,string,string,boolean,boolean|null,boolean?,string?];

// Keep the original commands and their selection-bound state. An application
// menu cannot click a popup whose tab may be hidden by the user.
type Activate=(control:HTMLButtonElement)=>void;
type Branch=(section:string,activate:Activate)=>WordMenuEntry[];
const branches=new WeakMap<HTMLButtonElement,Branch>();
export function wordMenuBranch(button:HTMLButtonElement,entries:Branch) {
  branches.set(button,entries);
  return button;
}
export function wordMenuChildren(button:HTMLButtonElement,section:string,activate:Activate) {
  const actions=branches.get(button)?.(section,activate);
  return actions?.map(entry=>({...entry,disabled:entry.disabled||button.disabled}));
}

// Selection-dependent commands are re-resolved on every publication, even if
// their captions and availability did not change. Only the current document
// may handle a click from the desktop menu.
export function wordNativeMenu(signal:AbortSignal,active:()=>boolean,
  entries:()=>WordMenuEntry[],before:()=>Promise<boolean>) {
  const publish=window.mokrew?.publishWordMenu;
  const subscribe=window.mokrew?.onWordMenu;
  if(!publish||!subscribe)return ()=>{};
  const token=crypto.randomUUID();
  let frame=0,version=0,last='',commands:WordMenuEntry[]=[];
  const allowed=()=>!signal.aborted&&active()&&!document.querySelector('dialog[open]')&&
    !document.activeElement?.matches('input,textarea,select,[contenteditable=true]:not([data-word-paper-editor],[data-word-paper-text])');
  function send(rows:CommandRow[]) {
    const next=rows.length?JSON.stringify(rows):'';
    if(next===last)return;
    last=next;
    const generation=++version;
    void publish?.(token,generation,rows).catch(()=>{if(version===generation)last=''});
  }
  function sync(){
    frame=0;
    if(!allowed()){commands=[];send([]);return}
    commands=entries();
    const rows=commands.map(({section,group,subgroup,label,disabled,checked,separated})=>{
      const row:CommandRow=[
        section,group??'',label.replace(/[\u0000-\u001f\u007f]/gu,' ').slice(0,160),!disabled,checked??null,!!separated,
      ];
      if(subgroup)row[6]=subgroup;
      return row;
    });
    send(rows);
  }
  const schedule=()=>{if(!frame&&!signal.aborted)frame=requestAnimationFrame(sync)};
  const release=subscribe((owner,generation,index)=>{
    if(owner!==token||generation!==version||!allowed())return;
    const command=commands[index];
    if(!command||command.disabled)return;
    void before().then(ready=>{
      if(!ready||!allowed()||signal.aborted)return;
      // Resolve the target by the menu path again after composing or reflow.
      const current=entries().find(action=>action.section===command.section&&
        action.group===command.group&&action.subgroup===command.subgroup&&action.label===command.label);
      if(current&&!current.disabled)current.run();
      schedule();
    });
  });
  // Copying does not edit the document or move the selection. Refresh the
  // desktop's format check after the clipboard commit and on returning to it.
  const republish=()=>{if (active() && last) last='!';schedule()};
  window.addEventListener('focus',republish,{signal});
  window.addEventListener('copy',republish,{signal});
  window.addEventListener('focusin',schedule,{signal});
  window.addEventListener('focusout',schedule,{signal});
  signal.addEventListener('abort',()=>{
    cancelAnimationFrame(frame);
    release();
    commands=[];
    send([]);
  },{once:true});
  return (clipboardChanged=false)=>clipboardChanged?republish():schedule();
}
