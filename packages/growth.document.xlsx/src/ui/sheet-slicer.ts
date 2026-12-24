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
import { isList } from '@mokrew/contracts/field-values';
import { button, element } from '@mokrew/workbench/ui/elements';
import { numeric, records, stringValue } from '@mokrew/contracts/field-values';

type Fields = Record<string, unknown>;

type SelectionMode = { multiple:boolean; set:(multiple:boolean)=>void };
export function paintSavedSlicer(source: Fields,local:(zh:string,en:string)=>string,
  apply?:(items:number[])=>void,mode?:SelectionMode):HTMLElement {
  const figure = element('div', 'worksheet-slicer');
  const title = stringValue(source.caption) || stringValue(source.field) || stringValue(source.name);
  const connected=isList(source.connectedReports)?source.connectedReports.map(String):[];
  if(connected.length){
    figure.title=local('同步筛选','Filters')+' · '+connected.join('、');
    figure.dataset.reportCount=String(connected.length);
  }
  const items=records(source.items);
  const options = items.filter(item=>!source.hideEmpty||!item.noData);
  figure.dataset.slicerStyle=stringValue(source.style);
  const heading=element('div','worksheet-slicer-header');
  if(source.showCaption!==false) heading.append(element('strong','worksheet-slicer-caption',title));
  if (apply) {
    const multi=button(local('切片器多选','Slicer multiselect'),()=>{
      if (!mode) return;
      mode.multiple=!mode.multiple;
      mode.set(mode.multiple);
      multi.setAttribute('aria-pressed',String(mode.multiple));
    },'list-checks','worksheet-slicer-multi');
    if (mode) {
      multi.setAttribute('aria-pressed',String(mode.multiple));
      heading.append(multi);
    }
    const clear=button(local('清除切片筛选','Clear slicer filter'),()=>apply(items.map(item=>numeric(item.index))),
      'filter-x','worksheet-slicer-clear');
    clear.disabled=items.every(item=>item.selected===true);
    heading.append(clear);
  }
  if(heading.childElementCount) figure.append(heading);
  const list = element('div', 'worksheet-slicer-items');
  list.setAttribute('role', 'listbox');
  list.setAttribute('aria-label', title);
  list.setAttribute('aria-readonly',String(!apply));
  list.setAttribute('aria-multiselectable', 'true');
  list.tabIndex = 0;
  const columns = Math.max(1, Math.min(12, numeric(source.columnCount) || 1));
  const rowHeight = Math.max(19, Math.min(80, numeric(source.rowHeight) / 9525 || 23));
  const width=numeric(source.buttonWidth)/9525;
  list.style.gridTemplateColumns='repeat('+columns+', '+(width?width+'px':'minmax(0, 1fr)')+')';
  list.style.gridAutoRows = rowHeight + 'px';
  const first = Math.min(Math.floor(Math.max(0, numeric(source.startItem)) / columns), Math.max(0, Math.ceil(options.length / columns) - 1));
  const limit = 1000;
  const offset = Math.max(0, first * columns - limit / 2);
  for (const item of options.slice(offset, offset + limit)) {
    const label = item.value === null ? local('空白', 'Blank') : String(item.value ?? item.index);
    const choice = element(apply?'button':'div','worksheet-slicer-item',label);
    choice.setAttribute('role','option');
    const index=numeric(item.index);
    choice.dataset.slicerItem=String(index);
    if(apply) {
      choice.setAttribute('type','button');
      choice.addEventListener('click',event=>{
        if(!(event instanceof MouseEvent))return;
        const chosen=new Set(items.filter(entry=>entry.selected===true).map(entry=>numeric(entry.index)));
        if(mode?.multiple || event.ctrlKey || event.metaKey){
          if(chosen.has(index))chosen.delete(index);else chosen.add(index);
          if(!chosen.size)return;
          apply([...chosen]);
        }else apply([index]);
      });
    }
    choice.setAttribute('aria-selected', String(item.selected === true));
    choice.dataset.noData = String(item.noData === true&&source.missingMode!=='none');
    choice.title = label;
    list.append(choice);
  }
  if (options.length > limit) figure.append(element('small', 'worksheet-slicer-more', String(options.length) + local(' 项', ' values')));
  figure.append(list);
  if (first > 0) requestAnimationFrame(() => { list.scrollTop = (first - Math.floor(offset / columns)) * rowHeight });
  return figure;
}
