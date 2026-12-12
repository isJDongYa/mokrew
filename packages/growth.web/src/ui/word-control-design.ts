import { button, element, textButton } from './dom.js';
import { object, records, stringValue, type Fields } from './office-ribbon.js';
import type { OfficeView } from './office-workbench.js';

export const wordFillControlTypes = new Set(['plain-text', 'text', 'rich-text', 'date', 'checkbox', 'dropdown', 'combo-box']);
const bindingTypes = new Set(['plain-text', 'text', 'date', 'checkbox', 'dropdown', 'combo-box']);

export function isWordFillControl(control: Fields) {
  return wordFillControlTypes.has(stringValue(control.type)) && !['content', 'both'].includes(stringValue(control.lock));
}

export function activateWordPaperControl(view: OfficeView, anchor: HTMLElement, control: Fields) {
  const { tools } = view;
  const write = (fields: Fields) => {
    if (anchor.isConnected) tools.app.act(() => tools.dispatch({
      kind: 'word.updateContentControl', contentControlId: control.contentControlId, ...fields,
    }));
  };
  if (control.type === 'checkbox') {
    write({ checked: control.checked !== true });
  } else if (control.type === 'dropdown' || control.type === 'combo-box') {
    tools.app.popups.menu(anchor, records(control.listItems).map(item => ({
      label: stringValue(item.displayText ?? item.value),
      checked: stringValue(control.selectedValue ?? control.text) === stringValue(item.value),
      run: () => write({ value: stringValue(item.value) }),
    })));
  } else if (control.type === 'date') {
    const picker = element('div', 'menu word-date-picker');
    const date = element('input');
    date.type = 'date';
    date.value = stringValue(object(control.date).fullDate).slice(0, 10);
    date.setAttribute('aria-label', stringValue(control.title) || tools.label(['日期', 'Date']));
    date.addEventListener('change', () => {
      if (!date.value) return;
      tools.app.popups.close();
      write({ value: date.value });
    });
    picker.append(date);
    tools.app.popups.open(anchor, picker);
    date.focus();
  }
}

export function renderWordControlDesigner(view: OfficeView, word: Fields, active: boolean, toggle: () => void) {
  const tools = view.tools;
  const stores = records(word.customXmlParts).filter(store => store.storeItemId && records(object(store.bindingTargets).targets).length);
  const controls = records(word.contentControls).filter(control => isWordFillControl(control) && bindingTypes.has(stringValue(control.type)));
  const mode = tools.action(['控件设计模式', 'Control design mode'], 'drafting-compass', toggle, { pressed: active });
  const mapping = tools.action(['XML 映射窗格', 'XML mapping pane'], 'list-tree', anchor => {
    openMapping(view, anchor, stores, controls, word.trackChanges === true
      || object(object(word.settings).documentProtection).enforcement === true);
  }, { disabled: !stores.length });
  return tools.group(['控件设计', 'Control design'], mode, mapping);
}

function openMapping(view: OfficeView, anchor: HTMLElement, stores: Fields[], controls: Fields[], locked: boolean) {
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
    refreshStore(path);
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
