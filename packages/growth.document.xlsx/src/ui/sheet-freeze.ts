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
import { button, element } from '@mokrew/workbench/ui/elements';

// Keep cancellation local. Until the notice closes, no worksheet command has
// been sent and there is no history entry to undo.
const pending=new WeakMap<HTMLElement,()=>void>();
export function cancelHeaderFreeze(grid?:HTMLElement) {
  if(grid)pending.get(grid)?.();
}

export function queueHeaderFreeze(grid:HTMLElement, zh:boolean, isCurrent:()=>boolean, apply:()=>void) {
  cancelHeaderFreeze(grid);
  const revision=grid.dataset.documentRevision;
  const box=element('div','worksheet-freeze-progress');
  box.setAttribute('role','status');
  const text=element('span','',zh?'正在冻结表头':'Freezing header');
  const spinner=element('span','worksheet-freeze-spinner');
  spinner.setAttribute('aria-hidden','true');
  const cancel=button(zh?'取消':'Cancel',()=>stop(true),undefined,'flat-button');
  const dismiss=button(zh?'关闭':'Close',()=>stop(true),'x');
  box.append(spinner,text,cancel,dismiss);
  grid.append(box);
  const onEscape=(event:KeyboardEvent)=>{
    if(event.key!=='Escape')return;
    event.preventDefault();
    event.stopPropagation();
    stop(true);
  };
  const previousFocus=document.activeElement;
  function cleanup() {
    grid.ownerDocument.removeEventListener('keydown',onEscape,true);
    if(pending.get(grid)===abort)pending.delete(grid);
    box.remove();
  }
  function stop(notify=false) {
    window.clearTimeout(timer);
    if(!notify) {cleanup();return}
    if(box.contains(document.activeElement)) {
      if(previousFocus instanceof HTMLElement && previousFocus.isConnected) previousFocus.focus({preventScroll:true});
      else grid.querySelector<HTMLElement>('.worksheet-scroll')?.focus({preventScroll:true});
    }
    grid.ownerDocument.removeEventListener('keydown',onEscape,true);
    box.replaceChildren(element('span','',zh?'已取消':'Cancelled'));
    box.dataset.cancelled='';
    timer=window.setTimeout(cleanup,850);
  }
  const abort=()=>stop();
  pending.set(grid,abort);
  grid.ownerDocument.addEventListener('keydown',onEscape,true);
  // Give the user a chance to cancel even when the table header can be
  // resolved immediately from a local table definition.
  let timer=window.setTimeout(()=>{
    cleanup();
    if(grid.isConnected && !grid.hidden && grid.dataset.documentRevision===revision && isCurrent())apply();
  },1500);
}
