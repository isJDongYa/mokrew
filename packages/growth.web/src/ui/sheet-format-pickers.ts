import { splitTool } from './sheet-style-actions.js';
import { button, element, icon, input } from './dom.js';
import { object, records, solidColor, stringValue } from './office-ribbon.js';
import type { Caption, Fields, OfficeTools } from './office-ribbon.js';
import { sheetTextFamily } from '@mokrew/document/xlsx/text-layout';
import type { Cell } from './sheet-cell.js';

type Paint = NonNullable<Cell['style']>;
export type SheetFormatPreview = (paint?: Paint) => void;
export type SheetPalette = { theme:Fields; storage:string; preview:SheetFormatPreview };
type FormatChoice = { value:string; label:string; paint?:Paint };
type FormatPicker = {
  caption:Caption; value:string; mixed:boolean; choices:FormatChoice[];
  apply?:(value:string)=>void; preview?:SheetFormatPreview;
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
    const entry = input(tools.label(['搜索或输入','Search or type']));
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
      spec.apply?.(choice.value);
    };
    function track(index:number): void {
      cursor = index;
      const active = list.children[index] as HTMLElement | undefined;
      for (const node of list.children) node.toggleAttribute('data-active',node===active);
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
      const query = entry.value.trim().toLocaleLowerCase();
      const matches = spec.choices.filter(choice=>!query || choice.label.toLocaleLowerCase().includes(query));
      const custom = query && spec.parse?.(entry.value);
      if (custom && !matches.some(choice=>choice.value===custom.value)) matches.push(custom);
      choices = spec.gallery && !expanded && !query ? matches.slice(0,12) : matches;
      more.hidden = choices.length===matches.length;
      list.replaceChildren(...choices.map((choice,index)=>{
        const pick = button(choice.label,()=>commit(choice),undefined,'sheet-format-choice');
        pick.id = list.id + '-' + index;
        pick.dataset.styleChoice = choice.value;
        pick.setAttribute('role','option');
        pick.setAttribute('aria-selected',String(!spec.mixed && choice.value===spec.value));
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
        return pick;
      }));
      status.textContent = choices.length ? '' : tools.label(['没有匹配项','No matches']);
      track(-1);
    }
    entry.addEventListener('input',paintChoices);
    entry.addEventListener('keydown',event=>{
      if (event.isComposing) return;
      if (event.key==='ArrowRight' && spec.familyStyle && cursor>=0) {
        event.preventDefault();
        openFamily(list.children[cursor] as HTMLElement, choices[cursor]!);
      } else if (event.key==='ArrowDown' || event.key==='ArrowUp') {
        event.preventDefault();
        if (!choices.length) return;
        const next = cursor<0 ? event.key==='ArrowDown' ? 0 : choices.length-1 : cursor+(event.key==='ArrowDown' ? 1 : -1);
        track((next+choices.length)%choices.length);
      } else if (event.key==='Enter') {
        event.preventDefault();
        const exact = entry.value.trim().toLocaleLowerCase();
        const chosen = choices[cursor] ?? (exact ? choices.find(choice=>choice.label.toLocaleLowerCase()===exact)
          ?? spec.parse?.(entry.value) ?? (choices.length===1 ? choices[0] : undefined) : current);
        if (chosen) commit(chosen);
        else status.textContent = tools.label(spec.invalid ?? ['请选择一项','Choose an option']);
      }
    });
    paintChoices();
    if (spec.parse) {
      const box=control.getBoundingClientRect();
      entry.classList.add('sheet-in-place');
      Object.assign(entry.style,{left:box.left+'px',top:box.top+'px',width:box.width+'px',height:box.height+'px'});
      entry.value=spec.mixed?'':spec.value;
      entry.addEventListener('focus',()=>entry.select());
    }
    control.setAttribute('aria-expanded','true');
    const close = tools.app.popups.open(control,panel,false,false,'bottom',()=>{
      spec.preview?.();
      control.setAttribute('aria-expanded','false');
    });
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
  let last=explicitColor(fill?'#FFFF00':'#FF0000')!;
  try {
    const saved=JSON.parse(localStorage.getItem(lastKey)??'null');
    if (saved?.key && typeof saved.label==='string') last=saved;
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
      return Array.isArray(value) ? value.filter((hex):hex is string=>typeof hex==='string').flatMap(hex=>explicitColor(hex) ?? []).slice(0,10) : [];
    } catch { return [] }
  };
  function open(): void {
    if (!apply || control.getAttribute('aria-expanded')==='true') return;
    control.focus({preventScroll:true});
    const panel = pickerPanel(label,'sheet-color-palette');
    const preview = (choice?:Color) => palette.preview(choice ? fill
      ? {backgroundColor:choice.swatch ?? '',backgroundImage:''} : {color:choice.swatch} : undefined);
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
    colorGroup(['工作簿主题','Workbook theme'],records(palette.theme.palette).flatMap(item=>{
      const color = solidColor(item.color),role = stringValue(item.role);
      return color && typeof item.index==='number' ? [{key:'theme:'+item.index,
        label:tools.label(themeLabels[role] ?? [role,role])+' · '+color,swatch:color,source:{kind:'theme',index:item.index}}] : [];
    }));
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
    colorGroup(['主题变体','Theme variants'],variants);
    colorGroup(['标准色','Standard colors'],standardColors.flatMap(hex=>explicitColor(hex) ?? []));
    colorGroup(['最近使用的颜色','Recent colors'],recent());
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
