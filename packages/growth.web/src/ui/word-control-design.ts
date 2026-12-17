import { button, element, textButton } from './dom.js';
import { object, records, stringValue, type Fields } from './office-ribbon.js';
import type { OfficeView } from './office-workbench.js';

export const wordFillControlTypes = new Set(['plain-text', 'text', 'rich-text', 'date', 'checkbox', 'dropdown', 'combo-box']);
const bindingTypes = new Set(['plain-text', 'text', 'date', 'checkbox', 'dropdown', 'combo-box']);

export function isWordFillControl(control: Fields) {
  return wordFillControlTypes.has(stringValue(control.type)) && !['content', 'both'].includes(stringValue(control.lock));
}

export function wordControlValue(control?:Fields):string {
  if (!control || control.showingPlaceholder) return '';
  if (control.type==='checkbox') return String(control.checked===true);
  if (control.type==='date') return stringValue(object(control.date).fullDate).slice(0,10);
  const match=records(control.listItems).find(item=>item.displayText===control.text);
  return stringValue(control.selectedValue ?? match?.value ?? control.text);
}

export function activateWordPaperControl(view: OfficeView, anchor: HTMLElement, control: Fields) {
  const { tools } = view;
  const write = (fields: Fields) => {
    const paper=anchor.closest('.document-body');
    if (anchor.isConnected) tools.app.act(async ()=>{
      await tools.dispatch({kind:'word.updateContentControl',contentControlId:control.contentControlId,...fields});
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
function wordDateCalendar({tools}:OfficeView, selected:string, commit:(date:string)=>void) {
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
    if(!(target instanceof HTMLButtonElement) || !delta[event.key]) return;
    event.preventDefault();
    event.stopPropagation();
    const date=new Date(target.getAttribute('aria-label')+'T00:00:00Z');
    date.setUTCDate(date.getUTCDate()+delta[event.key]!);
    if(date.getUTCFullYear()<1 || date.getUTCFullYear()>9999) return;
    shown.setUTCFullYear(date.getUTCFullYear(),date.getUTCMonth(),1);
    draw(date);
  });
  draw();
  return grid;
}

export function renderWordControlDesigner(view: OfficeView, word: Fields, active: boolean, toggle: () => void, selectedControl: () => string | undefined) {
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
    const choice=form.querySelector('select')!;
    const field=form.querySelector('input')!;
    const submit=form.querySelector<HTMLButtonElement>('button[type=submit]')!;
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

function openMapping(view: OfficeView, anchor: HTMLElement, stores: Fields[], controls: Fields[], current: string | undefined, locked: boolean) {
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

export function openWordProtectedControl(view: OfficeView, anchor: HTMLElement, control: Fields) {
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
  }], values => tools.dispatch({ kind: 'word.updateContentControl', contentControlId: control.contentControlId,
    ...(type === 'checkbox' ? { checked: values.value === 'true' } : { value: values.value }) }));
}
