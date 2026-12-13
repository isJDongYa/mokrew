import { sheetColumn, sheetRange } from '@mokrew/document/sheet-layout';
import { button,element,field,input } from './dom.js';
import type { Anchor } from './dom.js';
import type { Fields } from './office-ribbon.js';
import type { Workbench } from './web.js';

export function openSheetSort(app: Workbench, anchor: Anchor, sheetId: string, selected: string,
  current: Fields, dispatch: (command: Fields) => Promise<unknown>, activeColumn?: number, headers:string[]=[]): void {
  const local = (zh: string, en: string) => app.language.startsWith('zh') ? zh : en;
  const panel = element('div','menu form-popover sheet-multilevel-sort');
  panel.setAttribute('role','dialog');
  panel.setAttribute('aria-label',local('多列排序','Multilevel sort'));
  const form = element('form');
  const rangeField = input(local('排序区域','Sort range'),selected);
  rangeField.required = true;
  const header = element('input');
  header.type = 'checkbox';
  const stored = Array.isArray(current.conditions) ? current.conditions as Fields[] : [];
  const bounds = sheetRange(selected);
  header.checked = stored.length
    ? sheetRange(String(stored[0]?.reference))?.start.row === (bounds?.start.row ?? 0) + 1
    : Boolean(bounds && bounds.end.row > bounds.start.row);
  const priority = element('ol','sheet-sort-priority');
  const add = button(local('添加排序层级','Add sort level'),() => append(), 'plus','flat-button');
  const submit = element('button','primary-button',local('排序','Sort'));
  submit.type = 'submit';
  const cancel = button(local('取消','Cancel'),() => app.popups.close(),undefined,'flat-button');
  const controls = element('div','actions');
  controls.append(add,cancel,submit);
  form.append(field(local('排序区域','Sort range'),rangeField),field(local('首行为标题','Header row'),header),priority,controls);
  panel.append(form);

  function append(saved?: Fields) {
    const row = element('li','sheet-sort-level');
    const column = element('select');
    const direction = element('select');
    const removal = button(local('删除排序层级','Remove sort level'),()=> { row.remove(); update() },'trash-2');
    column.setAttribute('aria-label',local('排序列','Sort column'));
    direction.setAttribute('aria-label',local('顺序','Order'));
    direction.append(new Option(local('升序','Ascending'),'ascending'),new Option(local('降序','Descending'),'descending'));
    direction.value = saved?.descending === true ? 'descending' : 'ascending';
    const up=button(local('上移一级','Move level up'),()=>{if(row.previousElementSibling)priority.insertBefore(row,row.previousElementSibling);update()},'arrow-up');
    const down=button(local('下移一级','Move level down'),()=>{if(row.nextElementSibling)priority.insertBefore(row.nextElementSibling,row);update()},'arrow-down');
    row.append(column,direction,removal,up,down);
    priority.append(row);
    const bound = saved ? sheetRange(String(saved.reference)) : undefined;
    update();
    if (bound) column.value = String(bound.start.column);
  }

  function update() {
    const range = sheetRange(rangeField.value);
    const levels = [...priority.querySelectorAll('.sheet-sort-level')];
    for (const [index,row] of levels.entries()) {
      const column = row.querySelector('select')!;
      const previous = Number(column.value);
      const width = range ? range.end.column - range.start.column + 1 : 0;
      column.replaceChildren(...Array.from({ length:width },(_,offset) => {
        const n = range!.start.column+offset;
        const name=header.checked && selected===rangeField.value && headers[offset];
        return new Option(name ? sheetColumn(n)+' · '+name : sheetColumn(n),String(n));
      }));
      if (range && previous >= range.start.column && previous <= range.end.column) column.value = String(previous);
      else if (index < column.options.length) column.selectedIndex = index;
      const buttons=row.querySelectorAll('button');
      buttons[0]!.disabled = levels.length === 1;
      buttons[1]!.disabled = index===0;
      buttons[2]!.disabled = index===levels.length-1;
    }
    submit.disabled = !range;
    add.disabled = !range || levels.length >= Math.min(64,range.end.column-range.start.column+1);
  }

  if (stored.length) for (const saved of stored) append(saved);
  else {
    append();
    if (activeColumn !== undefined) {
      const column = priority.querySelector('select')!;
      if ([...column.options].some(option => option.value === String(activeColumn))) column.value = String(activeColumn);
    }
  }
  header.onchange=update;
  rangeField.addEventListener('input',update);
  form.addEventListener('submit', event => {
    event.preventDefault();
    const range = sheetRange(rangeField.value);
    if (!range) return;
    const keys = [...priority.querySelectorAll('.sheet-sort-level')].map(row => {
      const [column,direction] = row.querySelectorAll('select');
      return { column:Number(column?.value)-range.start.column+1,order:direction?.value };
    });
    app.act(async () => {
      submit.disabled = true;
      try {
        await dispatch({kind:'sheet.sortRange',sheetId,range:rangeField.value.trim(),hasHeader:header.checked,keys});
        if (panel.isConnected) app.popups.close();
      } finally { submit.disabled = false }
    });
  });
  app.popups.open(anchor,panel);
  rangeField.focus();
}
