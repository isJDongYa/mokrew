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
import { optionalField, omitUndefined, itemAt, isList } from '@mokrew/contracts/field-values';
import { readSheetSettings, isSheetRecord } from './sheet-inputs.js';
import { sheetInstalledFonts, sheetFontMatch, sheetThemeFonts, sheetPinnedFonts } from './sheet-font-catalog.js';
import { splitTool } from './sheet-style-actions.js';
import { button, element, icon, input } from '@mokrew/workbench/ui/elements';
import { object, records, solidColor, stringValue } from '@mokrew/contracts/field-values';
import type { Caption } from '@mokrew/workbench/ui/values';
import type { Fields } from '@mokrew/contracts/field-values';
import type { OfficeTools } from '@mokrew/document/ui/office-ribbon';
import { sheetTextFamily } from '@mokrew/xlsx-shared/text-layout';
import type { Cell } from './sheet-cell.js';

type Paint = NonNullable<Cell['style']>;
export type SheetFormatPreview = (paint?: Paint) => void;
export type SheetPalette = { theme:Fields; storage:string; preview:SheetFormatPreview };
type FormatChoice = { value:string; label:string; paint?:Paint; scheme?:'major'|'minor'; group?:string };
type FormatPicker = {
  caption:Caption; value:string; mixed:boolean; choices:FormatChoice[];
  apply?:(value:string,scheme?:'major'|'minor')=>void; fontCatalog?:SheetPalette; requireInput?:boolean; preview?:SheetFormatPreview;
  parse?:(value:string)=>FormatChoice|undefined; invalid?:Caption; gallery?:boolean;
  familyStyle?:(name:string,bold:boolean,italic:boolean)=>void;
};
let pickerSequence = 0;

export function sheetFormatPicker(tools:OfficeTools, spec:FormatPicker): HTMLButtonElement {
  const label = tools.label(spec.caption);
  const current = spec.choices.find(choice=>choice.value===spec.value);
  const summary = spec.mixed ? tools.label(['混合','Mixed']) : current?.label || spec.value || label;
  const control = button(label,open,undefined,'office-select sheet-format-picker');
  control.replaceChildren(element('span','',summary),icon('chevron-down'));
  control.dataset.hint = label + ' · ' + summary;
  control.dataset.officeCommand = label;
  control.setAttribute('aria-haspopup','dialog');
  control.setAttribute('aria-expanded','false');
  control.setAttribute('aria-description',summary);
  control.disabled = !spec.apply;
  control.addEventListener('keydown',event=>{
    if (event.key!=='ArrowDown' && event.key!=='ArrowUp') return;
    event.preventDefault();
    open();
  });
  function open(): void {
    if (!spec.apply || control.getAttribute('aria-expanded')==='true') return;
    control.focus({preventScroll:true});
    const panel = pickerPanel(label,spec.gallery ? 'sheet-style-gallery' : 'sheet-format-list');
    if (spec.familyStyle) panel.classList.add('sheet-font-list');
    const entry = input(tools.label(spec.fontCatalog?['输入字体名称、首字母或拼音','Search by name, initials or pinyin']:['搜索或输入','Search or type']));
    const pins=spec.fontCatalog && sheetPinnedFonts(spec.fontCatalog.storage+':pinned-fonts');
    const themed=spec.fontCatalog?sheetThemeFonts(spec.fontCatalog.theme,tools):[];
    const all=[...spec.choices];
    entry.placeholder = summary;
    const list = element('div','sheet-format-options');
    list.id = 'sheet-format-items-' + ++pickerSequence;
    list.setAttribute('role','listbox');
    list.setAttribute('aria-label',label);
    entry.setAttribute('role','combobox');
    entry.setAttribute('aria-expanded','true');
    entry.setAttribute('aria-controls',list.id);
    entry.setAttribute('aria-autocomplete','list');
    const status = element('div','sheet-picker-status');
    status.setAttribute('role','status');
    const more = button(tools.label(['更多样式','More styles']),()=>{
      expanded = true;
      paintChoices();
      entry.focus({preventScroll:true});
    },undefined,'flat-button sheet-gallery-more');
    panel.append(entry,list,status,more);
    let choices:FormatChoice[] = [];
    let cursor = -1;
    let expanded = false;
    const commit = (choice:FormatChoice) => {
      close();
      control.focus({preventScroll:true});
      spec.apply?.(choice.value,choice.scheme);
    };
    function track(index:number): void {
      cursor = index;
      const options=list.querySelectorAll<HTMLElement>('[role=option]');
      const active=options[index];
      for (const node of options) node.toggleAttribute('data-active',node===active);
      if (!active) {
        entry.removeAttribute('aria-activedescendant');
        spec.preview?.();
        return;
      }
      entry.setAttribute('aria-activedescendant',active.id);
      active.scrollIntoView({block:'nearest'});
      spec.preview?.(choices[index]?.paint);
    }
    function openFamily(anchor:HTMLElement, choice:FormatChoice): void {
      if (!spec.familyStyle || anchor.getAttribute('aria-expanded')==='true') return;
      const styles = [
        [['常规','Regular'],false,false], [['粗体','Bold'],true,false],
        [['斜体','Italic'],false,true], [['粗斜体','Bold Italic'],true,true],
      ] as const;
      anchor.setAttribute('aria-expanded','true');
      tools.app.popups.menu(anchor,styles.map(([caption,bold,italic])=>({
        label:choice.value+' · '+tools.label(caption),
        run:()=>{control.focus({preventScroll:true});spec.familyStyle?.(choice.value,bold,italic)},
      })),{nested:true,restoreFocus:entry,onClose:()=>anchor.setAttribute('aria-expanded','false')});
    }
    function paintChoices(): void {
      entry.removeAttribute('aria-invalid');
      const query = entry.value.trim().toLocaleLowerCase();
      const matches = all.filter(choice=>!query || choice.label.toLocaleLowerCase().includes(query)
        || (spec.fontCatalog && sheetFontMatch(choice.value,query)));
      const custom = query && spec.parse?.(entry.value);
      if (custom && !matches.some(choice=>choice.value===custom.value)) matches.push(custom);
      choices = spec.gallery && !expanded && !query ? matches.slice(0,12) : matches;
      more.hidden = choices.length===matches.length;
      if (pins && !query) {
        const fixed=pins.get();
        choices=[...themed.map(option=>({...option,group:tools.label(['主题字体','Theme fonts'])})),
          ...fixed.map(value=>({value,label:value,paint:{fontFamily:value},group:tools.label(['已固定字体','Pinned fonts'])})),
          ...choices.filter(entry=>!fixed.includes(entry.value)).map(entry=>({...entry,group:tools.label(['所有字体','All fonts'])}))];
      }
      list.replaceChildren(...choices.map((choice,index)=>{
        const pick = button(choice.label,()=>commit(choice),undefined,'sheet-format-choice');
        pick.id = list.id + '-' + index;
        pick.dataset.styleChoice = choice.value;
        pick.setAttribute('role','option');
        pick.setAttribute('aria-selected',String(!spec.mixed && !choice.scheme && choice.value===spec.value));
        pick.tabIndex = -1;
        pick.addEventListener('pointerdown',event=>event.preventDefault());
        pick.addEventListener('pointerenter',()=>spec.preview?.(choice.paint));
        pick.addEventListener('pointerleave',()=>spec.preview?.(choices[cursor]?.paint));
        if (spec.gallery) {
          const sample = element('span','sheet-gallery-sample','Aa 123');
          renderSample(sample,choice.paint);
          pick.prepend(sample);
        }
        if (pick.getAttribute('aria-selected')==='true') pick.append(icon('check'));
        if (spec.familyStyle) {
          const arrow = icon('chevron-right');
          arrow.classList.add('sheet-family-arrow');
          pick.setAttribute('aria-haspopup','menu');
          pick.style.fontFamily = sheetTextFamily(choice.value);
          arrow.addEventListener('click',event=>{ event.stopPropagation(); openFamily(pick,choice) });
          pick.append(arrow);
        }
        if (!pins) return pick;
        const row=element('div','sheet-font-row');
        if (choice.group && choice.group!==choices[index-1]?.group) row.append(element('div','sheet-font-heading',choice.group));
        if (choice.scheme) pick.dataset.fontScheme=choice.scheme;
        else {
          const pinned=pins.get().includes(choice.value);
          const pin=button(tools.label(pinned?['取消固定','Unpin']:['固定','Pin'])+' '+choice.value,()=>{
            pins.toggle(choice.value);
            paintChoices();
            entry.focus({preventScroll:true});
            list.scrollTop=0;
          },'pin','sheet-font-pin');
          pin.setAttribute('aria-pressed',String(pinned));
          pin.dataset.fontPin=choice.value;
          row.append(pin);
        }
        row.append(pick);
        return row;
      }));
      status.textContent = choices.length ? '' : tools.label(['没有匹配项','No matches']);
      track(-1);
      if (query && pins && choices.length) {
        const exact=choices.findIndex(choice=>choice.value.toLocaleLowerCase()===query);
        track(Math.max(exact,0));
      }
    }
    entry.addEventListener('input',paintChoices);
    entry.addEventListener('keydown',event=>{
      if (event.isComposing) return;
      if (event.key==='ArrowRight' && spec.familyStyle && cursor>=0) {
        event.preventDefault();
        openFamily(itemAt(list.querySelectorAll<HTMLElement>('[role=option]'), cursor), itemAt(choices, cursor));
      } else if (event.key==='ArrowDown' || event.key==='ArrowUp') {
        event.preventDefault();
        if (!choices.length) return;
        const selected=spec.requireInput && cursor<0 && !spec.mixed ? choices.findIndex(item=>item.value===spec.value) : cursor;
        const next = selected<0 ? event.key==='ArrowDown' ? 0 : choices.length-1 : selected+(event.key==='ArrowDown' ? 1 : -1);
        track((next+choices.length)%choices.length);
      } else if (event.key==='Enter') {
        event.preventDefault();
        const exact = entry.value.trim().toLocaleLowerCase();
        const chosen = choices[cursor] ?? (exact ? choices.find(choice=>choice.label.toLocaleLowerCase()===exact)
          ?? spec.parse?.(entry.value) ?? (!spec.requireInput && choices.length===1 ? choices[0] : undefined) : spec.requireInput?undefined:current);
        if (chosen) commit(chosen);
        else {
          status.setAttribute('aria-live','assertive');
          entry.setAttribute('aria-invalid','true');
          status.textContent = tools.label(spec.invalid ?? ['请选择一项','Choose an option']);
          entry.select();
          if (spec.requireInput && (!exact || !Number.isFinite(Number(exact.replace(',','.'))))) {
            const warning=element('div','menu form-popover sheet-invalid-number');
            warning.setAttribute('role','alertdialog');
            warning.setAttribute('aria-modal','true');
            warning.setAttribute('aria-label',label);
            const message=element('p','',status.textContent);
            message.id='sheet-size-warning-'+(++pickerSequence);
            warning.setAttribute('aria-describedby',message.id);
            const confirm=button(tools.label(['确定','OK']),()=>tools.app.popups.close(true));
            warning.onkeydown=e=>{if(e.key==='Tab'){e.preventDefault();confirm.focus()}};
            warning.append(message,confirm);
            tools.app.popups.open(new DOMRect(Math.max(0,innerWidth/2-146),Math.max(0,innerHeight/2-60),0,0),
              warning,false,true,'bottom',()=>{if(entry.isConnected){entry.focus();entry.select()}});
          }
        }
      }
    });
    paintChoices();
    if (spec.fontCatalog) void sheetInstalledFonts().then(families=>{
      if (!panel.isConnected) return;
      const known=new Set(all.map(choice=>choice.value.toLowerCase()));
      for (const value of families) if (!known.has(value.toLowerCase())) {
        all.push({value,label:value,paint:{fontFamily:value}});
        known.add(value.toLowerCase());
      }
      panel.dataset.installedFonts=String(families.length);
      if (families.length && !entry.value) paintChoices();
    });
    if (spec.parse) {
      const box=control.getBoundingClientRect();
      entry.classList.add('sheet-in-place');
      Object.assign(entry.style,{left:box.left+'px',top:box.top+'px',width:box.width+'px',height:box.height+'px'});
      entry.value=spec.mixed?'':spec.value;
      entry.addEventListener('focus',()=>entry.select());
    }
    control.setAttribute('aria-expanded','true');
    const close = tools.app.popups.open(spec.gallery?control.getBoundingClientRect():control,panel,false,false,'bottom',()=>{
      spec.preview?.();
      control.setAttribute('aria-expanded','false');
    });
    if (spec.fontCatalog) {
      entry.placeholder=entry.getAttribute('aria-label')??summary;
      entry.focus({preventScroll:true});
    }
    if (spec.parse) {
      entry.select();
      list.querySelector('[aria-selected=true]')?.scrollIntoView({block:'nearest'});
    }
  }
  return control;
}

function pickerPanel(label:string, variant:string): HTMLElement {
  const panel = element('div','menu sheet-picker '+variant);
  panel.setAttribute('role','dialog');
  panel.setAttribute('aria-label',label);
  return panel;
}

function renderSample(sample:HTMLElement,paint:Paint|undefined): void {
  if (!paint) return;
  if (paint.color) sample.style.color = paint.color;
  if (paint.backgroundColor) sample.style.backgroundColor = paint.backgroundColor;
  if (paint.backgroundImage) sample.style.backgroundImage = paint.backgroundImage;
  if (paint.fontFamily) sample.style.fontFamily = sheetTextFamily(paint.fontFamily);
  if (paint.fontSize) sample.style.fontSize = Math.min(18,Math.max(10,paint.fontSize))+'px';
  if (paint.fontWeight) sample.style.fontWeight = String(paint.fontWeight);
  if (paint.fontStyle) sample.style.fontStyle = paint.fontStyle;
  if (paint.textDecoration) sample.style.textDecoration = paint.textDecoration;
  for (const side of ['borderTop','borderRight','borderBottom','borderLeft'] as const) {
    if (paint[side]) sample.style[side] = paint[side];
  }
}

type Color = { key:string; label:string; swatch?:string; source?:Fields };
export const standardColors = ['C00000','FF0000','FFC000','FFFF00','92D050','00B050','00B0F0','0070C0','002060','7030A0'];
const themeLabels: Readonly<Record<string,Caption>> = {
  lt1:['浅色 1','Light 1'],dk1:['深色 1','Dark 1'],lt2:['浅色 2','Light 2'],dk2:['深色 2','Dark 2'],
  accent1:['强调色 1','Accent 1'],accent2:['强调色 2','Accent 2'],accent3:['强调色 3','Accent 3'],
  accent4:['强调色 4','Accent 4'],accent5:['强调色 5','Accent 5'],accent6:['强调色 6','Accent 6'],
  hlink:['超链接','Hyperlink'],folHlink:['已访问的超链接','Followed hyperlink'],
};
const cssHex = (rgb:string) => '#' + rgb.slice(2) + (rgb.startsWith('FF') ? '' : rgb.slice(0,2));

function explicitColor(value:string): Color | undefined {
  const hex = value.trim().replace(/^#/u,'').toUpperCase();
  if (!/^(?:[0-9A-F]{6}|[0-9A-F]{8})$/u.test(hex)) return;
  const rgb = (hex.length===8 ? hex.slice(6) : 'FF') + hex.slice(0,6);
  const swatch = cssHex(rgb);
  return { key:'rgb:'+rgb,label:swatch,swatch,source:{kind:'rgb',rgb} };
}

function addSwatch(node:HTMLElement,swatch:string|undefined): void {
  const chip = element('span','sheet-picker-swatch');
  if (swatch) chip.style.setProperty('--sheet-picker-color',swatch);
  node.prepend(chip);
}

export function sheetColorPicker(tools:OfficeTools, role:'fill'|'font', style:Fields, mixed:boolean,
  palette:SheetPalette, apply?: (source?:Fields)=>void): HTMLElement {
  const fill = role==='fill';
  const label = tools.label(fill ? ['填充颜色','Fill color'] : ['字体颜色','Font color']);
  const source = object(style[fill ? 'fillColorSource' : 'fontColorSource']);
  const visible = solidColor(style[fill ? 'backgroundColor' : 'color']);
  const current = source.kind==='theme' ? 'theme:'+source.index+(source.tint?':'+source.tint:'') : source.kind==='rgb' && !source.tint ? 'rgb:'+source.rgb
    : source.kind==='auto' ? 'auto' : !visible && !style.backgroundImage && fill ? 'none' : '';
  const control = button(label,open,fill?'paint-bucket':'type','office-color sheet-color-picker');
  control.disabled = !apply;
  control.dataset.officeCommand = label;
  control.setAttribute('aria-haspopup','dialog');
  control.setAttribute('aria-expanded','false');
  if (mixed) {
    control.setAttribute('data-sheet-mixed','');
    control.setAttribute('aria-description',tools.label(['选区内颜色混合','Mixed colors in selection']));
  }
  if (visible) control.style.setProperty('--office-swatch',visible);
  const special:Color = fill ? {key:'none',label:tools.label(['无填充','No fill'])} :
    {key:'auto',label:tools.label(['自动','Automatic']),swatch:'#000000',source:{kind:'auto'}};
  const lastKey=palette.storage+':last-'+role+'-color';
  let last=explicitColor(fill?'#FFFF00':'#FF0000');
  if (!last) throw new Error('Invalid XLSX color');
  try {
    const saved = readSheetSettings(localStorage.getItem(lastKey));
    const {key, label, swatch, source} = saved;
    if (typeof key === 'string' && key && typeof label === 'string'
      && (swatch === undefined || typeof swatch === 'string') && (source === undefined || isSheetRecord(source)))
      last = omitUndefined({key, label, swatch, source});
  } catch { /* Invalid saved colors use the standard swatch. */ }
  const repeat=tools.action(fill?['应用上次填充颜色','Apply last fill']:['应用上次字体颜色','Apply last font color'],
    fill?'paint-bucket':'type',()=>apply?.(last.source),{compact:true,disabled:!apply});
  repeat.classList.add('office-color');
  repeat.dataset.hint=label+' · '+last.label;
  repeat.style.setProperty('--office-swatch',last.swatch??'transparent');
  repeat.dataset.swatch=last.key;
  control.replaceChildren(icon('chevron-down'));
  const paletteKey = palette.storage + ':recent-format-colors';
  const recent = ():Color[] => {
    try {
      const value:unknown = JSON.parse(localStorage.getItem(paletteKey) ?? '[]');
      return isList(value) ? value.filter((hex):hex is string=>typeof hex==='string').flatMap(hex=>explicitColor(hex) ?? []).slice(0,10) : [];
    } catch { return [] }
  };
  function open(): void {
    if (!apply || control.getAttribute('aria-expanded')==='true') return;
    control.focus({preventScroll:true});
    const panel = pickerPanel(label,'sheet-color-palette');
    const preview = (choice?:Color) => palette.preview(choice ? fill
      ? {backgroundColor:choice.swatch ?? '',backgroundImage:''} : optionalField('color', choice.swatch) : undefined);
    const choose = (choice:Color) => {
      close();
      control.focus({preventScroll:true});
      if (choice.source?.kind==='rgb' && choice.swatch) {
        localStorage.setItem(paletteKey,JSON.stringify([choice.swatch,...recent().flatMap(item=>
          item.swatch && item.key!==choice.key ? [item.swatch] : [])].slice(0,10)));
      }
      localStorage.setItem(lastKey,JSON.stringify(choice));
      apply(choice.source);
    };
    const option = (choice:Color,compact:boolean) => {
      const item = button(choice.label,()=>choose(choice),undefined,compact?'sheet-color-chip':'sheet-color-action');
      if (compact) item.replaceChildren();
      addSwatch(item,choice.swatch);
      item.dataset.colorChoice = choice.key;
      item.title = choice.label;
      item.setAttribute('aria-pressed',String(!mixed && current===choice.key));
      if (item.getAttribute('aria-pressed')==='true') item.append(icon('check'));
      item.addEventListener('pointerenter',()=>preview(choice));
      item.addEventListener('pointerleave',()=>preview());
      item.addEventListener('focus',()=>{ if (item.matches(':focus-visible')) preview(choice) });
      item.addEventListener('blur',()=>preview());
      return item;
    };
    const colorGroup = (caption:Caption,choices:Color[])=>{
      if (!choices.length) return;
      const group = element('div','sheet-color-group');
      group.setAttribute('role','group');
      group.setAttribute('aria-label',tools.label(caption));
      group.append(element('span','sheet-color-heading',tools.label(caption)),...choices.map(choice=>option(choice,true)));
      panel.append(group);
    };
    panel.append(option(special,false));
    const bases=records(palette.theme.palette).flatMap(item=>{
      const color = solidColor(item.color),role = stringValue(item.role);
      return color && typeof item.index==='number' ? [{key:'theme:'+item.index,
        label:tools.label(themeLabels[role] ?? [role,role])+' · '+color,swatch:color,source:{kind:'theme',index:item.index}}] : [];
    });
    const theme=records(palette.theme.palette);
    const variants=Array.from({length:5},(_,i)=>theme.flatMap(item=>{
      const shade=records(item.variants)[i],role=stringValue(item.role);
      if(!shade||typeof shade.tint!=='number'||typeof item.index!=='number')return [];
      const color=solidColor(shade.color);
      const percent=Math.round(Math.abs(shade.tint)*100);
      const name=tools.label(themeLabels[role]??[role,role])+' · '+
        tools.label(shade.tint>0?['浅色','Lighter']:['深色','Darker'])+' '+percent+'%';
      return [{key:'theme:'+item.index+':'+shade.tint,label:name,swatch:color,
        source:{kind:'theme',index:item.index,tint:shade.tint}}];
    })).flat();
    const colors=[...bases,...variants];
    const link=(color:Color)=>Number(color.source?.index)>=10;
    colorGroup(['工作簿主题','Workbook theme'],colors.filter(color=>!link(color)));
    colorGroup(['标准色','Standard colors'],standardColors.flatMap(hex=>explicitColor(hex) ?? []));
    colorGroup(['最近使用的颜色','Recent colors'],recent());
    colorGroup(['链接颜色','Link colors'],colors.filter(link));
    const other=button(tools.label(['其他颜色…','More colors…']),()=>{
      const child=pickerPanel(tools.label(['其他颜色','More colors']),'sheet-color-dialog');
      const sample=element('span','sheet-color-sample');
      const form=element('form','sheet-color-custom');
      const value=input(tools.label(['颜色值','Color value']),visible);
      value.maxLength=9;
      const update=()=>{
        const next=explicitColor(value.value);
        sample.style.backgroundColor=next?.swatch??'transparent';
        value.setAttribute('aria-invalid',String(!next));
        preview(next);
      };
      const ok=button(tools.label(['确定','OK']),()=>{},undefined,'flat-button');
      ok.type='submit';
      const cancel=button(tools.label(['取消','Cancel']),()=>leave(),undefined,'flat-button');
      form.append(value,ok,cancel);
      child.append(sample,form);
      const leave=tools.app.popups.open(other,child,false,false,'right',()=>{preview();other.focus({preventScroll:true})});
      value.addEventListener('input',update);
      form.addEventListener('submit',event=>{
        event.preventDefault();
        const color=explicitColor(value.value);
        if(!color){update();value.select();return}
        leave();
        choose(color);
      });
      update();value.focus({preventScroll:true});value.select();
    },undefined,'sheet-color-action');
    other.setAttribute('aria-haspopup','dialog');
    panel.append(other);
    const custom = element('form','sheet-color-custom');
    const field = input(tools.label(['自定义颜色','Custom color']),visible);
    field.placeholder = '#RRGGBB';
    field.maxLength = 9;
    field.spellcheck = false;
    const accept = button(tools.label(['应用自定义颜色','Apply custom color']),()=>{},'check','flat-button');
    accept.type = 'submit';
    field.addEventListener('input',()=>{
      field.setCustomValidity('');
      preview(explicitColor(field.value));
    });
    field.addEventListener('blur',()=>preview());
    custom.addEventListener('submit',event=>{
      event.preventDefault();
      const selected = explicitColor(field.value);
      if (selected) choose(selected);
      else {
        field.setCustomValidity(tools.label(['请输入 6 位 RGB 或 8 位 RGBA 色值。','Enter 6 RGB digits or 8 RGBA digits.']));
        field.reportValidity();
      }
    });
    custom.append(field,accept);
    panel.append(custom);
    control.setAttribute('aria-expanded','true');
    const close = tools.app.popups.open(control,panel,false,false,'bottom',()=>{
      preview();
      control.setAttribute('aria-expanded','false');
    });
  }
  return splitTool(repeat,control);
}
