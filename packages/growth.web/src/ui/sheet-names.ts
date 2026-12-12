import { button,element,field,input } from './dom.js';
import { stringValue } from './office-ribbon.js';
import type { Fields } from './office-ribbon.js';
import type { Workbench } from './web.js';

export function openSheetNames(app: Workbench, anchor: HTMLElement, sheets: Fields[], preferredReference: string,
  readNames: () => Fields[], dispatch: (command: Fields) => Promise<void>): void {
  const local = (zh:string,en:string) => app.language.startsWith('zh') ? zh : en;
  const workbook = local('工作簿','Workbook');
  const scopes = new Map(sheets.filter(item=>item.kind==='worksheet' || item.kind===undefined)
    .map(item=>[stringValue(item.id),stringValue(item.name)]));
  const panel = element('div','menu form-popover sheet-name-manager');
  panel.setAttribute('role','dialog');
  panel.setAttribute('aria-label',local('名称管理器','Name manager'));
  const sourceName = input(local('名称','Name'),'', 'text');
  sourceName.required = true;
  const formulaField = input(local('引用位置','Refers to'),preferredReference,'text');
  formulaField.required = true;
  const scopeField = scope('',local('新名称作用域','New name scope'));
  const creation = element('form','sheet-name-create');
  const create = element('button','primary-button',local('新建名称','Create name'));
  create.type = 'submit';
  create.setAttribute('aria-label',local('新建名称','Create name'));
  creation.append(field(local('名称','Name'),sourceName),field(local('引用位置','Refers to'),formulaField),
    field(local('作用域','Scope'),scopeField),create);
  const list = element('div','sheet-name-list');
  list.setAttribute('aria-label',local('定义名称','Defined names'));
  const status = element('p','muted');
  status.setAttribute('role','status');
  const close = button(local('关闭','Close'),() => app.popups.close(true),undefined,'flat-button');
  const footer = element('div','actions');
  footer.append(close);
  const contents = element('div','sheet-name-manager-content');
  contents.append(creation,list,status,footer);
  panel.append(contents);

  function scope(active:string,caption:string) {
    const control = element('select');
    control.setAttribute('aria-label',caption);
    control.append(new Option(workbook,''),...Array.from(scopes,([id,name])=>new Option(name,id)));
    control.value = active;
    return control;
  }
  let busy = false;
  const run = async (command: Fields, after?: () => void) => {
    if (busy) return;
    busy = true;
    panel.setAttribute('aria-busy','true');
    status.textContent = '';
    try {
      await dispatch(command);
      after?.();
      if (panel.isConnected) render();
    } catch (error) {
      status.textContent = error instanceof Error ? error.message : String(error);
    } finally {
      busy = false;
      panel.removeAttribute('aria-busy');
    }
  };

  function render() {
    const names = readNames();
    list.replaceChildren(...names.map(record => {
      const name = stringValue(record.name);
      const current = stringValue(record.scopeSheetId);
      const row = element('div','sheet-name-row');
      row.dataset.name = name;
      row.dataset.scope = current;
      const caption = element('div','sheet-name-target');
      const expression=stringValue(record.formula);
      const reference = input(local('引用位置','Refers to')+' · '+name,expression);
      const referenceControls = element('div','sheet-name-reference');
      const newReference = () => reference.value.trim().replace(/^=/u,'');
      const applyReference = button(local('更新引用','Update reference'),() => void run({
        kind:'workbook.upsertDefinedName',name,scopeSheetId:current || undefined,formula:newReference(),
      }),'check','flat-button');
      const updateReferenceState = () => { applyReference.disabled = !newReference() || newReference()===expression };
      reference.addEventListener('input',updateReferenceState);
      reference.addEventListener('change',updateReferenceState);
      reference.addEventListener('keydown',event=>{
        if (event.isComposing) return;
        if (event.key==='Enter') {
          event.preventDefault();
          applyReference.click();
        } else if (event.key==='Escape' && reference.value!==expression) {
          event.preventDefault();
          event.stopPropagation();
          reference.value = expression;
          updateReferenceState();
        }
      });
      updateReferenceState();
      referenceControls.append(reference,applyReference);
      caption.append(element('strong','',name),referenceControls);
      caption.title=expression;
      const next = scope(current,local('作用域','Scope')+' · '+name);
      const update = button(local('更改作用域','Change scope'),() => void run({
        kind:'workbook.moveDefinedNameScope',name,scopeSheetId:current || undefined,destinationScopeSheetId:next.value || undefined,
      }),undefined,'flat-button');
      update.disabled = true;
      next.addEventListener('change',() => {update.disabled = next.value === current});
      const remove = button(local('删除名称','Delete name'),() => void run({
        kind:'workbook.deleteDefinedName',name,scopeSheetId:current || undefined,
      }),'trash-2');
      row.append(caption,next,update,remove);
      return row;
    }));
    if (!names.length) list.append(element('p','muted',local('暂无自定义名称','No defined names')));
  }

  creation.addEventListener('submit',event=>{
    event.preventDefault();
    const name = sourceName.value.trim();
    const scopeSheetId = scopeField.value;
    if (readNames().some(record => stringValue(record.name).toLocaleLowerCase('und') === name.toLocaleLowerCase('und')
        && stringValue(record.scopeSheetId) === scopeSheetId)) {
      status.textContent=local('此作用域中已有同名名称。','A name in this scope already uses that spelling.');
      return;
    }
    void run({kind:'workbook.upsertDefinedName',name,formula:formulaField.value.trim().replace(/^=/u,''),
      scopeSheetId:scopeSheetId || undefined},() => {sourceName.value=''});
  });
  render();
  app.popups.open(anchor.getBoundingClientRect(),panel);
  sourceName.focus();
}
