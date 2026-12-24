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
import type { WordRibbonCommand, WordTools } from './word-tools.js';
import { button, element, input } from '@mokrew/workbench/ui/elements';
import { type Fields, records, stringValue, numeric } from '@mokrew/contracts/field-values';
import { wordStyleControls, type WordStyleSource } from './word-style-controls.js';
import { wordStyleShortcuts } from './word-paragraph-layout.js';

type State = {
  word:Fields; current:string;
  apply?:(id:string)=>void;
  hold?:()=> (()=>void) | undefined;
  preview?:(format?:Fields,paragraph?:boolean)=>void;
  clear?:WordRibbonCommand;
  source?:WordStyleSource;
  canEdit:boolean;
};

// Each document owns a pane. Keep the keyboard focus, filter and list position
// across ribbon rebuilds, but bind every click to the latest selection.
export function wordStylePane(tools:WordTools, workspace:HTMLElement, key:string) {
  const pane=element('aside','word-style-pane');
  const caption=tools.label(['样式','Styles']);
  pane.setAttribute('aria-label',caption);
  pane.hidden=true;
  let state:State|undefined;
  let launcher:HTMLButtonElement|undefined;
  let rendered:State|undefined;
  const head=element('header');
  const actions=element('div','word-style-actions');
  const label=element('label');
  const display=element('select');
  display.setAttribute('aria-label',tools.label(['显示','Show']));
  display.append(new Option(tools.label(['全部段落样式','All paragraph styles']),'all'),
    new Option(tools.label(['使用中的样式','Styles in use']),'used'));
  const sample=input(tools.label(['显示预览','Show preview']),'','checkbox');
  sample.checked=localStorage.getItem(key+':preview')!=='false';
  display.value=localStorage.getItem(key+':filter')==='used'?'used':'all';
  label.append(sample,element('span','',sample.placeholder));
  const list=element('div','word-style-options');
  const clear=button(tools.label(['清除格式','Clear formatting']),()=>{
    const command=state?.clear;
    if (command) tools.app.act(()=>tools.dispatch(command));
  });
  // A hover borrows the original paper range. Restore it before any command
  // or focus change, including Escape while keyboard focus stays on paper.
  let active:{release:()=>void; preview:NonNullable<State['preview']>}|undefined;
  function clearPreview() {
    if(!active)return;
    const previous=active;
    active=undefined;
    window.removeEventListener('keydown',cancelPreview,true);
    window.removeEventListener('blur',clearPreview);
    previous.preview();
    previous.release();
  }
  function cancelPreview(event:KeyboardEvent) {
    if(event.isComposing||event.key!=='Escape')return;
    if(pane.getClientRects().length){
      event.preventDefault();
      event.stopPropagation();
    }
    clearPreview();
  }
  const close=()=>{clearPreview();pane.hidden=true;launcher?.setAttribute('aria-expanded','false')};
  head.append(element('strong','',caption),button(tools.label(['关闭样式窗格','Close styles pane']),close,'x'));
  pane.append(head,actions,element('strong','',tools.label(['请选择要应用的格式','Select formatting to apply'])),list,display,label);
  pane.onkeydown=e=>{
    if(e.key==='Escape'&&!e.isComposing){e.stopPropagation();close();launcher?.focus({preventScroll:true})}
  };
  pane.addEventListener('pointerdown',event=>{
    if(event.target instanceof Element&&event.target.closest('button'))event.preventDefault();
  });
  sample.onchange=()=>{
    const y=list.scrollTop;
    list.toggleAttribute('data-preview',sample.checked);
    list.scrollTop=y;
    localStorage.setItem(key+':preview',String(sample.checked));
  };
  display.onchange=()=>{
    localStorage.setItem(key+':filter',display.value);
    paint(true);
  };
  function paint(force=false) {
    if(!state||pane.hidden)return;
    if(!pane.isConnected)workspace.append(pane);
    const {word,current,apply,canEdit}=state;
    const changed=force||rendered?.word!==word;
    if(changed||rendered?.canEdit!==canEdit||rendered?.current!==current)clearPreview();
    if(changed||rendered?.canEdit!==canEdit||rendered.current!==current) {
      const buttons=wordStyleControls(tools,word,current,()=>state?.source);
      actions.replaceChildren(...(canEdit?buttons:[]),clear);
    }
    clear.disabled=!state.clear;
    if(changed) {
      const items=wordStyleShortcuts(word);
      const used=new Set<string>();
      const scan=(blocks:Fields[])=>{
        for(const b of blocks) {
          if (b.type==='paragraph') used.add(stringValue(b.styleId)||'Normal');
          for(const row of records(b.rows)) for(const c of records(row.cells)) scan(records(c.blocks));
        }
      };
      if(display.value==='used')scan(records(word.blocks));
      const y=list.scrollTop;
      list.replaceChildren(...items.filter(i=>display.value!=='used'||used.has(i.id)).map(i=>{
        const text = i.id==='Normal' ? tools.label(['正文','Normal']) :
          /^heading\s*[1-9]$/i.test(i.name)&&i.level!==undefined ? tools.label(['标题 '+(i.level+1),'Heading '+(i.level+1)]) : i.name;
        const choice=button(text,()=>state?.apply?.(i.id));
        choice.dataset.wordPaneStyle=i.id;
        choice.addEventListener('pointerenter',()=>{
          if(!sample.checked||choice.disabled||!state?.canEdit||!state.preview)return;
          clearPreview();
          const release=state.hold?.();
          if(!release)return;
          active={release,preview:state.preview};
          window.addEventListener('keydown',cancelPreview,true);
          window.addEventListener('blur',clearPreview);
          state.preview(i.format,true);
        });
        choice.addEventListener('pointerleave',clearPreview);
        choice.addEventListener('pointerdown',clearPreview);
        choice.addEventListener('pointercancel',clearPreview);
        choice.style.setProperty('--sample-size',Math.max(11,Math.min(21,numeric(i.format.fontSize)||13))+'px');
        if(i.format.fontFamily) choice.style.setProperty('--sample-family',stringValue(i.format.fontFamily));
        if(i.format.bold)choice.style.setProperty('--sample-weight','700');
        if(i.format.italic)choice.style.setProperty('--sample-style','italic');
        return choice;
      }));
      list.scrollTop=y;
      list.toggleAttribute('data-preview',sample.checked);
    }
    if(changed||current!==rendered?.current||!!apply!==!!rendered?.apply) {
      for(const b of list.querySelectorAll('button')){
        b.disabled=!apply;
        b.setAttribute('aria-pressed',String(current===b.dataset.wordPaneStyle));
      }
    }
    rendered=state;
  }
  function toggle() {
    if (!pane.hidden) close();
    else {
      pane.hidden=false;
      launcher?.setAttribute('aria-expanded','true');
      paint(true);
    }
  }
  return {
    close,
    active:()=>!pane.hidden,
    toggle,
    bind(next:State) {
      state=next;
      launcher=tools.action(['样式窗格','Styles pane'],'square-arrow-out-down-right',toggle,{compact:true});
      launcher.classList.add('word-settings-launcher');
      launcher.setAttribute('aria-expanded',String(!pane.hidden));
      paint();
      return launcher;
    },
  };
}
