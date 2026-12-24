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
import type { Caption } from '@mokrew/workbench/ui/values';

type FreeTextDraft = {
  surface:HTMLElement;
  locate:(frame:HTMLElement)=>void;
  value:string;
  fontSize:number;
  anchor?:HTMLElement;
  placed?:HTMLElement;
  write:(value:string)=>Promise<void>;
};
type ActiveDraft = {
  source:FreeTextDraft;
  frame:HTMLElement;
  textarea:HTMLTextAreaElement;
  error:HTMLElement;
  accept:HTMLButtonElement;
  composition?:PromiseWithResolvers<void>;
  pending?:Promise<void>;
};

export function createPdfFreeTextEditor(viewport:HTMLElement,signal:AbortSignal,local:(caption:Caption)=>string,alert:(error:unknown)=>void,
  draftChanged?:(dirty:boolean)=>void) {
  let active:ActiveDraft|undefined;
  const close=(draft:ActiveDraft)=>{
    const restore=draft.frame.contains(document.activeElement);
    if (active===draft) {
      active=undefined;
      draftChanged?.(false);
    }
    draft.composition?.resolve();
    draft.frame.remove();
    draft.source.placed?.remove();
    if (restore && !signal.aborted) (draft.source.anchor?.isConnected ? draft.source.anchor : viewport).focus({preventScroll:true});
  };
  const cancel=()=>{
    if (active && !active.pending) close(active);
  };
  const commit=async():Promise<void>=>{
    const draft=active;
    if (!draft) return;
    if (draft.composition) await draft.composition.promise;
    if (active!==draft || signal.aborted) return;
    if (draft.pending) return draft.pending;
    const text=draft.textarea.value;
    if (text===draft.source.value) { close(draft); return }
    draft.accept.disabled=true;
    draft.pending=Promise.resolve().then(()=>draft.source.write(text)).then(()=>close(draft)).catch((error: unknown) =>{
      if (signal.aborted) return;
      draft.error.textContent=error instanceof Error ? error.message : String(error);
      draft.error.hidden=false;
      draft.textarea.setAttribute('aria-invalid','true');
      draft.textarea.focus({preventScroll:true});
      throw error;
    }).finally(()=>{
      draft.pending=undefined;
      draft.accept.disabled=false;
    });
    return draft.pending;
  };
  const open=async(source:FreeTextDraft):Promise<void>=>{
    try { await commit() } catch { source.placed?.remove(); return }
    if (signal.aborted) { source.placed?.remove(); return }
    const frame=element('div','pdf-free-text-editor');
    const caption=local(['文本框批注内容','Text box annotation contents']);
    frame.setAttribute('role','group');
    frame.setAttribute('aria-label',caption);
    const textarea=element('textarea','pdf-free-text-draft');
    textarea.value=source.value;
    textarea.spellcheck=false;
    textarea.setAttribute('aria-label',caption);
    textarea.style.fontSize=source.fontSize+'cqw';
    const actions=element('div','pdf-free-text-controls');
    const commitLocally=()=>void commit().catch(()=>{});
    const accept=button(local(['完成批注编辑','Finish annotation edit']),commitLocally,'check');
    const dismiss=button(local(['取消批注编辑','Cancel annotation edit']),cancel,'x');
    actions.append(accept,dismiss);
    const error=element('span','pdf-free-text-error');
    error.id='pdf-free-text-error-'+crypto.randomUUID();
    error.setAttribute('role','status');
    error.hidden=true;
    textarea.setAttribute('aria-describedby',error.id);
    const draft:ActiveDraft={source,frame,textarea,error,accept};
    active=draft;
    textarea.addEventListener('compositionstart',()=>{ draft.composition=Promise.withResolvers() });
    textarea.addEventListener('compositionend',()=>{
      const barrier=draft.composition;
      draft.composition=undefined;
      queueMicrotask(()=>barrier?.resolve());
    });
    textarea.addEventListener('input',()=>{
      draftChanged?.(textarea.value!==source.value);
      error.hidden=true;
      textarea.removeAttribute('aria-invalid');
    });
    frame.addEventListener('keydown',event=>{
      if (event.isComposing || draft.composition) return;
      if (event.key==='Escape') { event.preventDefault(); event.stopPropagation(); cancel(); }
      else if (event.key==='Enter' && (event.metaKey || event.ctrlKey)) {
        event.preventDefault(); event.stopPropagation(); commitLocally();
      }
    });
    frame.append(textarea,actions,error);
    source.surface.append(frame);
    source.locate(frame);
    textarea.focus({preventScroll:true});
    textarea.setSelectionRange(textarea.value.length,textarea.value.length);
  };
  viewport.addEventListener('pointerdown',event=>{
    if (active && event.target instanceof Node && !active.frame.contains(event.target)) void commit().catch(alert);
  },{capture:true,signal});
  signal.addEventListener('abort',()=>{ if (active) close(active) },{once:true});
  return {open,commit,cancel,owns:()=>Boolean(active)};
}
