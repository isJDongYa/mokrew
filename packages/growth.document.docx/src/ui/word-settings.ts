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
import type { WordDocumentEditCommand } from '../engine/docxRuntime/wordTypes.js';
import type { WordRibbonCommand, WordTools } from './word-tools.js';
import { button, element, input } from '@mokrew/workbench/ui/elements';
import type { Caption } from '@mokrew/workbench/ui/values';
import { omitUndefined, optionalField, itemAt, stringValue } from '@mokrew/contracts/field-values';

export type Values = Record<string,string>;
export type WordSettingsDraft = { page:number; values:Values };
export type WordSettingsSwitch = {
  resume?:WordSettingsDraft;
  validate:()=>void;
  switchWindow:(take:()=>WordSettingsDraft | undefined)=>void;
};
export type Field = {
  key: string; title: Caption; value?: unknown; explicit?:boolean; type?: 'text' | 'number' | 'color' | 'check';
  options?: readonly (readonly [string,Caption])[];
  disabled?: (draft:Values) => boolean;
  visible?: (draft:Values) => boolean;
  link?: (draft:Values) => Values;
  // A derived value updates the display only. Explicit edits take precedence.
  derive?: (draft:Values, dirty:ReadonlySet<string>) => number | undefined;
  alternate?: string;
  // Show the parent draft while a child field is inherited. Keep its local draft for switching back.
  inheritFrom?: string;
  inheritedValue?: string;
  choices?: (draft:Values) => readonly (readonly [string,Caption])[];
  required?: boolean;
  min?:number; max?:number; step?:number;
};
export type Page = {
  name:Caption; fields:Field[]; initial?:boolean; footer?:boolean; submitName?:Caption; requireChanges?:boolean;
  insert?:{name:Caption; disabled?:boolean};
  footerAction?:{name:Caption; open:(owner:HTMLButtonElement)=>void};
  submitDisabled?:(values:Values)=>boolean;
  sequence?: { current:number; count:number; previous:Caption; next:Caption; fields:(index:number)=>Field[] };
  options?: { name:Caption; pages?:(fields:Field[])=>Page[]; title?:Caption; footer?:boolean; fields:Field[]; disabled?:(values:Values)=>boolean };
};
export const pts = (cm:number) => Math.round(cm*72/2.54*20)/20;
export const cm = (pt:number) => Number((pt*2.54/72).toFixed(2));
export const changes = (commands:WordDocumentEditCommand[]):WordDocumentEditCommand => commands.length === 1 ? itemAt(commands, 0) : {kind:'document.batch',commands};
export const opt = (...items: [string,string,string][]) => items.map(([value,zh,en]) => [value,[zh,en]] as const);
export const unit = (key:string, title:Caption, value:unknown, min = 0, max = 1584):Field =>
  ({key,title,value,type:'number',min,max});
export const flag = (key:string,title:Caption,value:unknown,disabled?:Field['disabled']):Field =>
  ({key,title,value,type:'check',...optionalField('disabled', disabled)});

// A Dock resize temporarily detaches the pane. Chromium leaves the dialogs
// open but removes them from the top layer, disabling their Escape handling.
export function preserveWordSettings(host:HTMLElement) {
  const stack = [...host.querySelectorAll<HTMLDialogElement>('dialog.word-settings:modal')];
  if (!stack.length) return;
  const saved = stack.map(dialog=>({dialog,top:dialog.scrollTop}));
  return () => {
    for (const {dialog,top} of saved) {
      if (!dialog.isConnected || !dialog.open || dialog.matches(':modal')) continue;
      dialog.removeAttribute('open');
      dialog.showModal();
      dialog.scrollTop = top;
    }
  };
}

// Only changed, enabled fields are written. Blank mixed selections and inherited values are not defaults.
export function openWordSettings(tools:WordTools, owner:HTMLElement, title:Caption, pages:Page[],
  submit:(values:Values, dirty:Set<string>) => WordRibbonCommand | Promise<WordRibbonCommand> | undefined,
  preview?:(node:HTMLElement, values:Values, dirty:ReadonlySet<string>) => void, restore?:()=>void, committed?: (values:Values)=>void,
  insert?:(values:Values,dirty:Set<string>,index:number)=>WordRibbonCommand|undefined, windows?:WordSettingsSwitch) {
  const text = (name:Caption) => tools.label(name);
  const dialog = element('dialog','word-settings');
  const form = element('form');
  const heading = element('h2','',text(title));
  dialog.setAttribute('aria-label',text(title));
  const tabs = element('div','word-settings-tabs');
  tabs.setAttribute('role','tablist');
  const fields = element('div','word-settings-fields');
  const sample = element('div','word-settings-preview');
  sample.hidden = !preview;
  const feedback = element('div','word-settings-error');
  feedback.setAttribute('role','alert');
  const footer = element('div','word-settings-footer');
  const cancel = button(text(['取消','Cancel']),()=>{if(!returnToParent(false))dialog.close()});
  const ok = button(text(pages[0]?.submitName??['确定','OK']),()=>{},undefined,'primary-button');
  ok.type = 'submit';
  const extra = insert && pages[0]?.insert ? button(text(pages[0].insert.name),()=>{}) : undefined;
  let currentPage = 0;
  footer.append(cancel,ok);
  if(extra){ extra.type='submit';extra.dataset.wordInsert='';footer.append(extra) }
  form.noValidate = true;
  form.append(heading,tabs,fields,sample,feedback,footer);
  dialog.append(form);
  const changes = new Set<string>();
  const draft:Values = {};
  const controls = new Map<string,{node:HTMLSelectElement | HTMLInputElement; spec:Field; page:number; reveal?:()=>void}>();
  if (windows) {
    const change = button(text(['切换窗口','Switch window']),()=>windows.switchWindow(()=>{
      if (!dialog.open || cancel.disabled) return;
      try { windows.validate() }
      catch (error) { feedback.textContent = String(error instanceof Error ? error.message : error); return }
      const values:Values = {};
      for (const key of changes) if (draft[key] !== undefined) values[key] = draft[key];
      dialog.close();
      return {page:currentPage,values};
    }));
    change.dataset.wordSettingsPage = '';
    footer.prepend(change);
  }
  const selectTab = (index:number) => {
    currentPage=index;
    const footerPage=pages[index]?.footer;
    tabs.hidden=!!footerPage;
    heading.textContent=dialog.ariaLabel=text(footerPage?itemAt(pages, index).name:title);
    for(const button of footer.querySelectorAll<HTMLElement>('[data-word-settings-page]'))button.hidden=!!footerPage;
    Array.from(tabs.children).forEach((tab,i) => {
      tab.setAttribute('aria-selected',String(i === index));
      if (tab instanceof HTMLElement) tab.tabIndex = i === index ? 0 : -1;
      const field = fields.children[i];
      if (field instanceof HTMLElement) field.hidden = i !== index;
    });
  };
  let parent:{page:number; draft:Values; changes:Set<string>; trigger:HTMLButtonElement}|undefined;
  function returnToParent(keep:boolean) {
    if (!parent) return false;
    if (!keep) {
      Object.assign(draft,parent.draft);
      changes.clear();
      for (const key of parent.changes) changes.add(key);
      for (const [key,{node,spec,page}] of controls) if (page===currentPage) {
        if (spec.type==='check' && node instanceof HTMLInputElement) node.checked=draft[key]==='true';
        else node.value=draft[key] ?? '';
      }
    }
    selectTab(parent.page);
    const trigger = parent.trigger;
    parent = undefined;
    refresh();
    trigger.focus();
    return true;
  }
  const submenus = new Map<HTMLButtonElement,NonNullable<Page['options']>>();
  function refresh() {
    for (const [trigger, options] of submenus) trigger.disabled = !!options.disabled?.(draft);
    feedback.textContent = '';
    for (const [key,{node,spec}] of controls) {
      const hidden = spec.visible?.(draft) === false;
      if (spec.visible && node.parentElement) node.parentElement.hidden = hidden;
      node.disabled = hidden || Boolean(spec.disabled?.(draft));
      if (spec.inheritedValue !== undefined) node.value = node.disabled ? spec.inheritedValue : draft[key] ?? '';
      if (!changes.has(key) && spec.derive) {
        const value = spec.derive(draft,changes);
        if (value !== undefined && Number.isFinite(value)) draft[key] = node.value = String(value);
      }
      if (node instanceof HTMLSelectElement && spec.choices) {
        const items = spec.choices(draft);
        const signature = JSON.stringify(items);
        if (node.dataset.choices !== signature) {
          node.dataset.choices = signature;
          node.replaceChildren(...items.map(([value,title])=>new Option(text(title),value)));
          if (items.some(([value])=>value===draft[key])) node.value = draft[key] ?? '';
          draft[key] = node.value;
        }
      }
    }
    const missing = [...controls.values()].some(({spec,node})=>spec.required && !node.disabled && !node.value);
    ok.disabled = missing || !!pages[0]?.submitDisabled?.(draft) || !!pages[0]?.requireChanges && ![...changes].some(key=>!controls.get(key)?.node.disabled);
    if(extra)extra.disabled = missing || !!pages[currentPage]?.insert?.disabled;
    preview?.(sample,draft,changes);
  }
  for (const [index,page] of pages.entries()) {
    const tab = button(text(page.name),()=>{selectTab(index); refresh()});
    if(page.footer) {
      tab.hidden=true;
      const open=button(text(page.name),()=>{
        parent = {page:currentPage,draft:{...draft},changes:new Set(changes),trigger:open};
        selectTab(index);
        refresh();
        panel.querySelector<HTMLInputElement>('input')?.focus();
      });
      open.dataset.wordSettingsPage=String(index);
      footer.prepend(open);
    }
    tab.setAttribute('role','tab');
    tabs.append(tab);
    const panel = element('div','word-settings-page');
    panel.setAttribute('role','tabpanel');
    panel.setAttribute('aria-label',text(page.name));
    fields.append(panel);
    function addFields(container: HTMLElement, fields: Field[], reveal?: () => void) {
      for (const spec of fields) {
        const {key,type,options} = spec;
        const label = text(spec.title);
        const node = options || spec.choices ? element('select') : input(label,'',type === 'check' ? 'checkbox' : type);
        node.name = key;
        node.setAttribute('aria-label',label);
        const original = stringValue(spec.value);
        if (node instanceof HTMLSelectElement && options) {
          if (!options.some(item=>item[0] === original)) node.append(new Option(original || '—', original));
          for (const [v,caption] of options) node.append(new Option(text(caption),v));
        }
        node.value = original;
        if (node instanceof HTMLInputElement) {
          if (type === 'number') {
            node.step = spec.step ? String(spec.step) : 'any';
            if (spec.min !== undefined) node.min = String(spec.min);
            if (spec.max !== undefined) node.max = String(spec.max);
          } else if (type === 'check') {
            node.checked = spec.value === true;
            node.indeterminate = spec.value === undefined;
          }
        }
        const wrapper = element('label');
        wrapper.append(element('span','',label), node);
        container.append(wrapper);
        controls.set(key,{node,spec,page:index,...optionalField('reveal', reveal)});
        draft[key] = original;
        const update = () => {
          draft[key] = node instanceof HTMLInputElement && type === 'check' ? String(node.checked) : node.value;
          const switched = spec.alternate && changes.delete(spec.alternate);
          if (draft[key] !== original || switched || spec.explicit) changes.add(key); else changes.delete(key);
          for (const [other,value] of Object.entries(spec.link?.(draft) ?? {})) {
            const linked = controls.get(other);
            if (!linked) continue;
            const field = linked.node;
            draft[other] = value;
            if (field instanceof HTMLInputElement && field.type === 'checkbox') {
              field.checked = value === 'true';
              field.indeterminate = false;
            }
            else field.value = value;
            if (value !== stringValue(linked.spec.value)) changes.add(other); else changes.delete(other);
          }
          refresh();
        };
        node.addEventListener('input',update);
        node.addEventListener('change',update);
      }
    }
    addFields(panel,page.fields);
    const sequence = page.sequence;
    if (sequence && sequence.count) {
      let current = sequence.current;
      const pager = element('div','word-settings-pager');
      const previous = button(text(sequence.previous),()=>show(current-1));
      const next = button(text(sequence.next),()=>show(current+1));
      const position = element('output');
      position.setAttribute('aria-live','polite');
      pager.append(previous,position,next);
      panel.append(pager);
      // Create an editor only for visited rows or columns, keeping their unsaved values on page changes.
      const visited = new Map<number, HTMLElement>();
      function show(at: number) {
        if (!sequence || at<0 || at>=sequence.count) return;
        current = at;
        position.textContent = (at+1)+' / '+sequence.count;
        previous.disabled = !at;
        next.disabled = at===sequence.count-1;
        if (!visited.has(at)) {
          const group = element('div','word-settings-entry');
          visited.set(at,group);
          panel.append(group);
          addFields(group,sequence.fields(at),()=>show(at));
        }
        for (const [i,group] of visited) group.hidden = i!==at;
        refresh();
      }
      show(current);
    }
    const action=page.footerAction;
    if(action){
      const trigger=button(text(action.name),()=>action.open(trigger));
      trigger.dataset.wordSettingsPage='';
      trigger.setAttribute('aria-haspopup','dialog');
      footer.prepend(trigger);
    }
    const options = page.options;
    if (options) {
      for (const spec of options.fields) draft[spec.key] = stringValue(spec.value);
      const trigger = button(text(options.name), () => {
        // The child edits a private copy. Only the parent may commit a document change.
        const inputs = options.fields.map(spec => omitUndefined({...spec,
          inheritedValue:spec.inheritFrom ? draft[spec.inheritFrom] : undefined,
          value:spec.type === 'check' ? draft[spec.key] === 'true' : draft[spec.key]}));
        openWordSettings(tools, trigger, options.title??options.name, options.pages?.(inputs)??[{name:options.title??options.name, fields:inputs}], (values, dirty) => {
          for (const spec of options.fields) {
            const key = spec.key;
            if (spec.disabled?.(values)) {
              draft[key] = stringValue(spec.value);
              changes.delete(key);
            } else if (dirty.has(key)) {
              draft[key] = values[key] ?? '';
              if (draft[key] === stringValue(spec.value)) changes.delete(key);
              else changes.add(key);
            }
          }
          refresh();
          return undefined;
        });
      });
      trigger.setAttribute('aria-haspopup','dialog');
      submenus.set(trigger,options);
      if(options.footer)footer.prepend(trigger);
      else panel.append(trigger);
    }
  }
  tabs.addEventListener('keydown',event => {
    if (event.key !== 'ArrowLeft' && event.key !== 'ArrowRight') return;
    event.preventDefault();
    const current = Array.from(tabs.children).findIndex(tab=>tab.getAttribute('aria-selected') === 'true');
    const count=pages.filter(p=>!p.footer).length;
    const index = (current + count + (event.key === 'ArrowRight' ? 1 : -1)) % count;
    selectTab(index);
    refresh();
    const tab = tabs.children[index];
    if (tab instanceof HTMLElement) tab.focus();
  });
  const resume = windows?.resume;
  if (resume) for (const [key,value] of Object.entries(resume.values)) {
    const control = controls.get(key);
    if (!control) continue;
    const {node,spec} = control;
    if (spec.type==='check' && node instanceof HTMLInputElement) {
      node.indeterminate=false;
      node.checked=value==='true';
    } else node.value=value;
    changes.add(key);
    draft[key]=value;
  }
  selectTab(resume?.page ?? Math.max(0,pages.findIndex(page=>page.initial)));
  refresh();
  form.addEventListener('submit',event => {
    event.preventDefault();
    const inserting = !!extra && event.submitter===extra;
    if (cancel.disabled || (inserting ? extra?.disabled : ok.disabled)) return;
    const touched = new Set([...changes].filter(key => !controls.get(key)?.node.disabled));
    for (const [key,{node,page,spec,reveal}] of controls) {
      if (node.disabled || !touched.has(key) || parent && page!==currentPage) continue;
      if (!node.checkValidity() || spec.type === 'number' && !node.value) {
        selectTab(page);
        reveal?.();
        node.focus();
        feedback.textContent = text(spec.title) + ' · ' + text(['请输入有效数值','Enter a valid number']);
        return;
      }
    }
    try {
      if (returnToParent(true)) return;
      windows?.validate();
      const command = inserting ? insert?.(draft,touched,currentPage) : submit(draft,touched);
      if (!command) { dialog.close(); return }
      ok.disabled = cancel.disabled = true;
      if(extra)extra.disabled=true;
      Promise.resolve(command).then(value=>tools.dispatch(value)).then(()=>{dialog.close();committed?.(draft)},(error: unknown)=>{
        cancel.disabled = false;
        refresh();
        feedback.textContent = String(error instanceof Error ? error.message : error);
      });
    } catch (error) { feedback.textContent = String(error instanceof Error ? error.message : error) }
  });
  dialog.addEventListener('cancel',event => {
    if (cancel.disabled || returnToParent(false)) event.preventDefault();
  });
  const parentDialog = owner.closest('dialog[open]');
  const returnFocus = parentDialog || owner.matches(':focus-visible');
  dialog.addEventListener('close',()=>{
    dialog.remove();
    restore?.();
    if (returnFocus && (parentDialog || !cancel.disabled)) queueMicrotask(()=>{
      if (owner.isConnected && owner.getClientRects().length) owner.focus();
    });
  },{once:true});
  tools.app.popups.close();
  (owner.closest('.document-pane') ?? document.body).append(dialog);
  dialog.showModal();
  return dialog;
}

export function wordLauncher(tools:WordTools, caption:Caption, open:(anchor:HTMLElement)=>void, enabled:boolean) {
  const trigger = tools.action(caption,'square-arrow-out-down-right',open,{compact:true,disabled:!enabled});
  trigger.classList.add('word-settings-launcher');
  trigger.setAttribute('aria-haspopup','dialog');
  return trigger;
}

export function wordCentimeters(tools:WordTools, items:readonly { name:Caption; value?:number; disabled?:boolean; wheel?:boolean; update:(pt:number)=>WordDocumentEditCommand }[],
  enabled:boolean, increment=.01) {
  const rows = element('div','word-centimeters');
  for (const item of items) {
    const label = tools.label(item.name);
    const saved = item.value === undefined ? '' : String(cm(item.value));
    const control = input(label,saved,'number');
    control.min = '0'; control.max = '352'; control.step = '.01';
    control.disabled = !enabled || !!item.disabled;
    if (!control.disabled && item.value === undefined) control.placeholder = tools.label(['混合','Mixed']);
    control.dataset.officeCommand = label;
    const step = (direction:number) => {
      const value = control.valueAsNumber || 0;
      control.value = String(Number(Math.min(352,Math.max(0,value+direction*increment)).toFixed(2)));
      control.dispatchEvent(new Event('change',{bubbles:true}));
    };
    if (item.wheel) control.addEventListener('wheel',event => {
      if (document.activeElement !== control || event.ctrlKey || event.metaKey || event.altKey || event.shiftKey ||
          Math.abs(event.deltaY) <= Math.abs(event.deltaX)) return;
      event.preventDefault();
      if (control.value && control.validity.valid) step(-Math.sign(event.deltaY));
    },{passive:false});
    control.addEventListener('keydown',event => {
      if(event.isComposing)return;
      if(increment!==.01 && (event.key==='ArrowUp'||event.key==='ArrowDown')) {
        event.preventDefault();
        event.stopPropagation();
        step(event.key==='ArrowUp'?1:-1);
        return;
      }
      if (event.key === 'Escape') { event.preventDefault(); event.stopPropagation(); control.value = saved; control.blur() }
      if (event.key === 'Enter') { event.preventDefault(); control.blur() }
    });
    control.addEventListener('change',() => {
      if (control.validity.rangeUnderflow) {
        control.value = saved;
        tools.app.alert(tools.label(saved
          ? [label + '不能为负数，已恢复为 ' + saved + ' 厘米。', label + ' cannot be negative. Restored ' + saved + ' cm.']
          : [label + '不能为负数，请重新输入。', label + ' cannot be negative. Enter a new value.']));
        return;
      }
      if (!control.value || !control.reportValidity()) { control.value = saved; return }
      if (saved === '' || control.valueAsNumber !== Number(saved)) tools.app.act(async()=>{
        try {await tools.dispatch(item.update(pts(control.valueAsNumber)))}
        catch (error) {control.value=saved; throw error}
      });
    });
    // Native spinners normally snap to the nearest valid step. Use a
    // separate increment so that a 1.98 cm source can step to 2.08 cm.
    if(increment!==.01) {
      let spinner=false,last=0;
      control.addEventListener('pointerdown',()=>{spinner=true;last=control.valueAsNumber});
      control.addEventListener('pointerup',()=>{spinner=false});
      control.addEventListener('pointercancel',()=>{spinner=false});
      control.addEventListener('input',()=>{
        if(!spinner || !saved)return;
        const direction=Math.sign(control.valueAsNumber-last);
        if(direction) {
          last=Number(Math.min(352,Math.max(0,last+direction*increment)).toFixed(2));
          control.value=String(last);
        }
      });
    }
    const row = element('label');
    row.append(element('span','',label.replace(/（厘米）| \(cm\)/gu,'')),control,element('small','','cm'));
    rows.append(row);
  }
  return rows;
}
