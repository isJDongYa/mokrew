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
import type { WordCommand } from '../engine/docxRuntime/wordTypes.js';
import { button, element, textButton } from '@mokrew/workbench/ui/elements';
import { itemAt, object, records, stringValue, type Fields } from '@mokrew/contracts/field-values';
import type { WordWorkbench } from './word-workbench.js';

export const wordFillControlTypes = new Set(['plain-text', 'text', 'rich-text', 'date', 'checkbox', 'dropdown', 'combo-box']);
const bindingTypes = new Set(['plain-text', 'text', 'date', 'checkbox', 'dropdown', 'combo-box']);

// Block controls use one story with a separator between paragraphs. Paper
// selections are local to one paragraph, including when it spans two pages.
export function wordTextControlOwner(word:Fields,control:Fields|undefined,source:Fields) {
  if (!control || !['text','plain-text','rich-text'].includes(stringValue(control.type))) return;
  if (stringValue(control.text)===stringValue(source.text)) return control;
  if (control.type!=='rich-text' || control.dataBinding) return;
  const blocks=records(word.blocks).filter(block=>block.parentContentControlId===control.contentControlId);
  const index=blocks.findIndex(block=>block.id===source.id);
  if (index<0 || blocks.some(block=>block.type!=='paragraph') || blocks.map(block=>stringValue(block.text)).join('\n')!==control.text) return;
  return {...control,storyOffset:blocks.slice(0,index).reduce((n,block)=>n+stringValue(block.text).length+1,0)};
}

export function wordTextControlEdit(control:Fields,range:NonNullable<WordCommand<'word.updateContentControl'>['range']>): WordCommand<'word.updateContentControl'> {
  if (typeof control.contentControlId !== 'string') throw new Error('Missing DOCX content control identifier');
  const base=Number(control.storyOffset??0);
  return {kind:'word.updateContentControl',contentControlId:stringValue(control.contentControlId),
    range:{...range,startOffset:base+Number(range.startOffset),endOffset:base+Number(range.endOffset)}};
}

export function isWordFillControl(control: Fields) {
  return wordFillControlTypes.has(stringValue(control.type)) && !['content', 'both'].includes(stringValue(control.lock));
}

export function isFormatOnlyControl(control:Fields) {
  return control.type==='rich-text' && control.formattingAllowed===true && ['content','both'].includes(stringValue(control.lock));
}

export function wordControlValue(control?:Fields):string {
  if (!control || control.showingPlaceholder) return '';
  if (control.type==='checkbox') return String(control.checked===true);
  if (control.type==='date') return stringValue(object(control.date).fullDate).slice(0,10);
  const match=records(control.listItems).find(item=>item.displayText===control.text);
  return stringValue(control.selectedValue ?? match?.value ?? control.text);
}

export function activateWordPaperControl(view: WordWorkbench, anchor: HTMLElement, control: Fields) {
  const { tools } = view;
  const write = (fields: Fields) => {
    const paper=anchor.closest('.document-body');
    if (anchor.isConnected) tools.app.act(async ()=>{
      await tools.dispatch({kind:'word.updateContentControl',contentControlId:stringValue(control.contentControlId),...fields});
      // Reflow replaces the inline span. Space must continue to target the same checkbox.
      if (control.type==='checkbox' && paper?.isConnected) {
        const owner=CSS.escape(stringValue(control.contentControlId));
        paper.querySelector<HTMLElement>('[data-word-fill-control="'+owner+'"]')?.focus({preventScroll:true});
      }
    });
  };
  if (control.type === 'checkbox') {
    write({ checked: control.checked !== true });
  } else if (control.type === 'dropdown' || control.type === 'combo-box') {
    tools.app.popups.menu(anchor, records(control.listItems).map(item => ({
      label: stringValue(item.displayText ?? item.value),
      checked: !control.showingPlaceholder && wordControlValue(control) === stringValue(item.value),
      run: () => write({ value: stringValue(item.value) }),
    })));
  } else if (control.type === 'date') {
    const picker = element('div', 'menu word-date-picker');
    const date = element('input');
    date.type = 'date';
    date.value = stringValue(object(control.date).fullDate).slice(0, 10);
    date.setAttribute('aria-label', stringValue(control.title) || tools.label(['日期', 'Date']));
    const existing=date.value;
    const commit=(value:string)=>{
      tools.app.popups.close();
      if (value!==existing) write(value ? {value} : {value:'',emptyPrompt:tools.label(['请选择日期','Choose a date'])});
    };
    date.addEventListener('change', () => { if (date.validity.valid) commit(date.value) });
    const clear=textButton(tools.label(['清空日期','Clear date']),()=>commit(''),'x');
    clear.disabled=!existing;
    const cancel = button(tools.label(['取消','Cancel']), () => tools.app.popups.close());
    const footer = element('div','word-date-actions');
    footer.append(clear,cancel);
    picker.append(date,wordDateCalendar(view,existing,commit),footer);
    tools.app.popups.open(anchor, picker);
    date.focus({preventScroll:true});
  }
}

// Month navigation is transient. Only choosing a day or editing the date
// field commits a value. Calendar arithmetic must not depend on DST.
function wordDateCalendar({tools}:WordWorkbench, selected:string, commit:(date:string)=>void) {
  const grid=element('div','word-date-calendar');
  const caption=element('strong');
  caption.setAttribute('aria-live','polite');
  const locale=tools.label(['zh-CN','en-US']);
  const monthName=new Intl.DateTimeFormat(locale,{year:'numeric',month:'long',timeZone:'UTC'});
  const dayName=new Intl.DateTimeFormat(locale,{weekday:'short',timeZone:'UTC'});
  const now=new Date();
  const current=selected ? new Date(selected+'T00:00:00Z') : new Date(Date.UTC(now.getFullYear(),now.getMonth(),now.getDate()));
  const shown=new Date(current);
  shown.setUTCDate(1);
  const prev=button(tools.label(['上个月','Previous month']),()=>changeMonth(-1),'chevron-left');
  const next=button(tools.label(['下个月','Next month']),()=>changeMonth(1),'chevron-right');
  grid.append(prev,caption,next);
  for(let i=0;i<7;i++) grid.append(element('span','',dayName.format(Date.UTC(2024,0,1+i))));
  const days=element('div','word-date-days');
  grid.append(days);
  function changeMonth(delta:number) {
    shown.setUTCMonth(shown.getUTCMonth()+delta);
    draw();
  }
  function draw(focus?:Date) {
    caption.textContent=monthName.format(shown);
    prev.disabled=shown.getUTCFullYear()===1 && shown.getUTCMonth()===0;
    next.disabled=shown.getUTCFullYear()===9999 && shown.getUTCMonth()===11;
    days.replaceChildren();
    const day=new Date(shown);
    const active=focus ?? (current.getUTCFullYear()===shown.getUTCFullYear() && current.getUTCMonth()===shown.getUTCMonth() ? current : shown);
    while(day.getUTCMonth()===shown.getUTCMonth()) {
      const iso=day.toISOString().slice(0,10);
      const pick=button(String(day.getUTCDate()),()=>commit(iso));
      pick.setAttribute('aria-label',iso);
      pick.setAttribute('aria-pressed',String(iso===selected));
      pick.tabIndex=day.getTime()===active.getTime()?0:-1;
      if(day.getUTCDate()===1) pick.style.gridColumnStart=String((day.getUTCDay()+6)%7+1);
      days.append(pick);
      day.setUTCDate(day.getUTCDate()+1);
    }
    if(focus) days.querySelector<HTMLButtonElement>('button[tabindex="0"]')?.focus({preventScroll:true});
  }
  days.addEventListener('keydown',event=>{
    const delta:Record<string,number>={ArrowLeft:-1,ArrowRight:1,ArrowUp:-7,ArrowDown:7};
    const target=event.target;
    const shift=delta[event.key];
    if(!(target instanceof HTMLButtonElement) || !shift) return;
    event.preventDefault();
    event.stopPropagation();
    const date=new Date(target.getAttribute('aria-label')+'T00:00:00Z');
    date.setUTCDate(date.getUTCDate()+shift);
    if(date.getUTCFullYear()<1 || date.getUTCFullYear()>9999) return;
    shown.setUTCFullYear(date.getUTCFullYear(),date.getUTCMonth(),1);
    draw(date);
  });
  draw();
  return grid;
}

export type WordControlSelection = {
  active:boolean;
  toggle:()=>void;
  selectedControl:()=>string|undefined;
  selectedControls:()=>string[];
  selectedGroup:()=>string|undefined;
};

export function renderWordControlProperties(view:WordWorkbench,word:Fields,selection:WordControlSelection) {
  const {tools}=view;
  const controls=records(word.contentControls);
  const find=(id?:string)=>controls.find(item=>item.contentControlId===id);
  const enabled=!word.trackChanges && !object(object(word.settings).documentProtection).enforcement;
  const current=find(selection.selectedControl());
  const allowed=(item?:Fields)=>Boolean(enabled && item?.id && !item.parentContentControlId &&
    controls.filter(other=>other.id===item.id).length===1);
  const title=stringValue(current?.title),tag=stringValue(current?.tag);
  const fixed=current?.lock==='control' || current?.lock==='both';
  const sealed=current?.lock==='content' || current?.lock==='both';
  const options=[['false',['允许','Allow']],['true',['禁止','Prevent']]] as const;
  const properties=tools.form(['控件属性','Content control properties'],'sliders-horizontal',[
    {id:'title',label:['标题','Title'],value:title},
    {id:'tag',label:['标记','Tag'],value:tag},
    {id:'control',label:['删除控件','Remove control'],value:String(fixed),options},
    {id:'content',label:['编辑内容','Edit contents'],value:String(sealed),options},
  ],allowed(current)?values=>({
    kind:'word.updateContentControlOptions',contentControlId:stringValue(current?.contentControlId),
    ...(values.title!==title?{title:values.title}:{}),
    ...(values.tag!==tag?{tag:values.tag}:{}),
    contentLocked:values.content==='true',controlLocked:values.control==='true',
  }):undefined,'position',form=>{
    for(const field of form.querySelectorAll('input'))field.maxLength=255;
    return undefined;
  });
  const remove=(item?:Fields)=>allowed(item)&&!['control','both'].includes(stringValue(item?.lock))
    && !['repeating-section','repeating-section-item'].includes(stringValue(item?.type))
    ? {kind:'word.removeContentControl' as const,contentControlId:stringValue(item?.contentControlId)} : undefined;
  const ungroup=find(selection.selectedGroup()??stringValue(current?.parentContentControlId));
  const group=tools.menu(['控件组合','Group controls'],'group',()=>{
    const targets=selection.selectedControls();
    const canGroup=enabled && targets.length>=2 && targets.every(id=>{
      const item=find(id);
      return item && allowed(item) && item.sourcePartPath===word.documentPart && !item.lock && !item.dataBinding && isWordFillControl(item);
    });
    return [
      tools.item(['组合','Group'],canGroup?{kind:'word.insertContentControl',controlType:'group',title:tools.label(['控件组','Control group']),
        value:'',firstControlId:itemAt(targets,0),lastControlId:itemAt(targets,targets.length-1)}:undefined,'group'),
      tools.item(['取消组合','Ungroup'],ungroup?.type==='group'?remove(ungroup):undefined,'ungroup')
    ];
  });
  const unwrap=tools.command(['移除内容控件','Remove content control'],'unlink',
    current?.type==='group'?undefined:remove(current));
  return tools.group(['控件属性与组合','Control properties and grouping'],properties,group,unwrap);
}

export function renderWordControlDesigner(view: WordWorkbench, word: Fields, active: boolean, toggle: () => void, selectedControl: () => string | undefined) {
  const tools = view.tools;
  const stores = records(word.customXmlParts).filter(store => store.storeItemId && records(object(store.bindingTargets).targets).length);
  const controls = records(word.contentControls).filter(control => isWordFillControl(control) && bindingTypes.has(stringValue(control.type)));
  const mode = tools.action(['控件设计模式', 'Control design mode'], 'drafting-compass', toggle, { pressed: active });
  const mapping = tools.action(['XML 映射窗格', 'XML mapping pane'], 'list-tree', anchor => {
    openMapping(view, anchor, stores, controls, selectedControl(), word.trackChanges === true
      || object(object(word.settings).documentProtection).enforcement === true);
  }, { disabled: !stores.length });
  if (!stores.length) {
    const why=tools.label(['当前文档没有可映射的自定义 XML 部件。','This document has no mappable custom XML parts.']);
    mapping.dataset.hint=mapping.title=why;
    mapping.setAttribute('aria-description',why);
  }
  const available=records(word.contentControls).filter(c=>isWordFillControl(c) &&
    ['plain-text','text','rich-text','date'].includes(stringValue(c.type)));
  const prompt=active && tools.form(['编辑占位文字','Edit placeholder text'],'text-cursor-input',[
    {id:'id',label:['内容控件','Control'],options:available.map(c=>{
      const title=stringValue(c.title||c.tag||c.contentControlId);
      return [stringValue(c.contentControlId),[title,title]] as const;
    })},
    {id:'prompt',label:['占位文字','Placeholder text']},
  ], !available.length || word.trackChanges || object(object(word.settings).documentProtection).enforcement
      ? undefined : values=>({kind:'word.updateContentControl',contentControlId:values.id,newPlaceholder:values.prompt}),
  'element',(form,read)=>{
    const choice=form.querySelector('select');
    if (!choice) return;
    const field=form.querySelector('input');
    if (!field) return;
    const submit=form.querySelector<HTMLButtonElement>('button[type=submit]');
    if (!submit) return;
    const current=selectedControl();
    if (current && available.some(c=>c.contentControlId===current)) choice.value=current;
    field.maxLength=255;
    const sync=()=>{submit.disabled=!read().prompt?.trim()};
    const load=()=>{
      const c=available.find(c=>c.contentControlId===choice.value);
      field.value=c?.showingPlaceholder ? stringValue(c.text) : '';
      sync();
    };
    choice.onchange=load;
    field.oninput=field.onchange=sync;
    load();
    return undefined;
  });
  return tools.group(['控件设计', 'Control design'], mode, prompt || undefined, mapping);
}

function openMapping(view: WordWorkbench, anchor: HTMLElement, stores: Fields[], controls: Fields[], current: string | undefined, locked: boolean) {
  const tools = view.tools;
  const local = tools.label.bind(tools);
  const panel = element('div', 'menu word-xml-mapping');
  panel.setAttribute('aria-label', local(['XML 映射窗格', 'XML mapping pane']));
  const header = element('div', 'word-xml-mapping-header');
  header.append(element('strong', '', local(['XML 映射', 'XML mapping'])), button(local(['关闭', 'Close']), () => tools.app.popups.close(), 'x'));
  const field = (label: string, select: HTMLElement) => {
    const wrapper = element('label', 'field');
    wrapper.append(element('span', '', label), select);
    select.setAttribute('aria-label', label);
    return wrapper;
  };
  const control = element('select');
  control.append(...controls.map(item => {
    const label = stringValue(item.title) || stringValue(item.tag) || stringValue(item.contentControlId);
    return new Option(label, stringValue(item.contentControlId));
  }));
  if (current && controls.some(c=>c.contentControlId===current)) control.value=current;
  const store = element('select');
  store.append(...stores.map(item => {
    const label = [item.rootName, item.rootNamespaceUri].map(stringValue).filter(Boolean).join(' · ');
    return new Option(label || stringValue(item.partPath), stringValue(item.storeItemId));
  }));
  const targets = element('select');
  targets.size = 7;
  const selected = element('output', 'word-xml-current-binding');
  selected.setAttribute('aria-live', 'polite');
  selected.dataset.wordXmlBoundPath = '';
  const preview = element('output', 'word-xml-target-preview');
  preview.dataset.wordXmlTargetPreview = '';
  const bind = textButton(local(['绑定到控件', 'Bind to control']), () => tools.app.act(async () => {
    const value = stores.find(item => item.storeItemId === store.value);
    const mappings = object(value?.bindingTargets);
    await tools.dispatch({ kind: 'word.setContentControlBinding', contentControlId: control.value,
      storeItemId: store.value, xpath: targets.value, prefixMappings: stringValue(mappings.prefixMappings) });
    if (panel.isConnected) tools.app.popups.close();
  }), 'link', 'primary-button');

  function refreshTarget() {
    const chosen = stores.find(item => item.storeItemId === store.value);
    const target = records(object(chosen?.bindingTargets).targets).find(item => item.xpath === targets.value);
    preview.textContent = stringValue(target?.value);
    bind.disabled = locked || !control.value || !target;
  }

  function refreshStore(preferred?: string) {
    const chosen = stores.find(item => item.storeItemId === store.value);
    targets.replaceChildren(...records(object(chosen?.bindingTargets).targets).map(target =>
      new Option(stringValue(target.xpath), stringValue(target.xpath))));
    if (preferred && [...targets.options].some(option => option.value === preferred)) targets.value = preferred;
    else if (preferred) targets.selectedIndex = -1;
    else if (targets.options.length) targets.selectedIndex = 0;
    refreshTarget();
  }

  function refreshControl() {
    const model = controls.find(item => item.contentControlId === control.value);
    const existing = object(model?.dataBinding);
    const path = stringValue(existing.xpath);
    selected.textContent = path || local(['尚未绑定', 'Unbound']);
    const boundStore = stringValue(existing.storeItemId);
    if ([...store.options].some(option => option.value === boundStore)) store.value = boundStore;
    // Preserve the authored XPath in the status text. Highlight only a
    // target resolved by the document model, never an unrelated first row.
    refreshStore(stringValue(existing.targetPath) || path);
  }
  control.addEventListener('change', refreshControl);
  store.addEventListener('change', () => refreshStore());
  targets.addEventListener('change', refreshTarget);
  panel.append(header, field(local(['内容控件', 'Control']), control), selected,
    field(local(['XML 部件', 'XML part']), store), field(local(['绑定目标', 'Binding target']), targets), preview, bind);
  refreshControl();
  tools.app.popups.open(anchor.getBoundingClientRect(), panel);
}

export function openWordProtectedControl(view: WordWorkbench, anchor: HTMLElement, control: Fields) {
  if (!isWordFillControl(control)) return;
  const tools = view.tools;
  const name = stringValue(control.title) || tools.label(['控件内容', 'Control value']);
  const type = control.type;
  const current = stringValue(control.selectedValue ?? control.text);
  const field = { id: 'value', label: name, value: current };
  const choice = type === 'checkbox' ? [
    { value: 'true', label: tools.label(['已选中', 'Checked']) },
    { value: 'false', label: tools.label(['未选中', 'Unchecked']) },
  ] : type === 'dropdown' ? records(control.listItems).map(item => ({
    value: stringValue(item.value), label: stringValue(item.displayText ?? item.value),
  })) : undefined;
  if (type === 'checkbox') field.value = control.checked === true ? 'true' : 'false';
  tools.app.form(anchor.getBoundingClientRect(), [{
    ...field,
    ...(choice ? { options: choice } : {}),
    ...(type === 'date' ? { type: 'date', value: stringValue(object(control.date).fullDate).slice(0, 10) } : {}),
    ...(type === 'rich-text' || control.multiline ? { type: 'textarea' } : {}),
  }], values => tools.dispatch({ kind: 'word.updateContentControl', contentControlId:stringValue(control.contentControlId),
    ...(type === 'checkbox' ? { checked: values.value === 'true' } : { value: stringValue(values.value) }) }));
}

type WordControlButtons = Record<'plain'|'rich'|'date'|'combo'|'dropdown'|'check'|'picture'|'buildingBlock'|'repeat',HTMLButtonElement>;

export function renderWordControlIcons({tools}:WordWorkbench, controls:WordControlButtons) {
  const {plain,rich,date,combo,dropdown,check,picture,buildingBlock,repeat}=controls;
  const modern=tools.rows([rich,plain,picture,buildingBlock,check],[combo,dropdown,date,repeat]);
  modern.dataset.wordControlSet='content';
  for (const button of Object.values(controls)) {
    button.classList.add('office-compact');
    button.querySelector('.office-action-label')?.remove();
    const name=button.getAttribute('aria-label');
    const description=button.getAttribute('aria-description');
    if(name)button.dataset.hint=description ? name+' · '+description : name;
  }
  // Legacy embedded controls are document data. Never start an external
  // control host or invoke document callbacks from the insertion palette.
  const legacy=(zh:string,en:string,glyph:string)=>{
    const button=tools.action(['旧式'+zh,'Legacy '+en],glyph,()=>{}, {disabled:true,compact:true});
    const reason=tools.label(['不新建旧式控件或运行其事件。可使用内容控件。','Legacy control creation and events are unavailable. Use a content control.']);
    button.dataset.hint=button.getAttribute('aria-label')+' · '+reason;
    button.setAttribute('aria-description',reason);
    return button;
  };
  const embedded=tools.rows([
    legacy('命令按钮','command button','square-mouse-pointer'),legacy('复选框','check box','square-check'),
    legacy('列表框','list box','list'),legacy('组合框','combo box','list-collapse'),legacy('选项按钮','option button','circle-dot'),
  ],[
    legacy('文本框','text box','text-cursor-input'),legacy('标签','label','tag'),legacy('切换按钮','toggle button','toggle-left'),
    legacy('滚动条','scroll bar','move-vertical'),legacy('数值调节按钮','spin button','chevrons-up-down'),
  ]);
  embedded.dataset.wordControlSet='legacy';
  // Disabled commands do not receive hover events. Give the hint its own
  // non-interactive anchor while leaving the actual button unavailable.
  for (const panel of [modern,embedded]) {
    panel.dataset.hintGroup = '';
    for (const button of panel.querySelectorAll<HTMLButtonElement>('button:disabled')) {
      const anchor=element('span','word-control-limit');
      anchor.dataset.hint=button.dataset.hint;
      button.replaceWith(anchor);
      anchor.append(button);
    }
  }
  return [tools.group(['内容控件','Content controls'],modern),tools.group(['旧式控件','Legacy controls'],embedded)];
}
