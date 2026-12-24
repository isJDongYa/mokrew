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
import type { SingleEdit, SpreadsheetEdit, SheetTools, SheetSelection } from './sheet-workbench.js';
import { sheetColumn, sheetRange, sheetRangeAxis } from '@mokrew/document/sheet-layout';
import { borderControl, splitTool, styleRanges, sheetFontSizes } from './sheet-style-actions.js';
import { element, button } from '@mokrew/workbench/ui/elements';
import type { Anchor, MenuAction } from '@mokrew/workbench/ui/elements';
import { optionalField, itemAt, numeric, stringValue, type Fields } from '@mokrew/contracts/field-values';
import type { Caption } from '@mokrew/workbench/ui/values';
import type { OfficeOption } from '@mokrew/document/ui/office-ribbon';
import { typefaces } from '@mokrew/document/ui/office-workbench';
import type { createSheetClipboard, SheetPasteMode } from './sheet-clipboard.js';
import type { Cell } from './sheet-cell.js';
import { sheetColorPicker, sheetFormatPicker } from './sheet-format-pickers.js';
import type { SheetPalette } from './sheet-format-pickers.js';

type StyleCommand = (changes: Fields | null) => SpreadsheetEdit | undefined;
type Clipboard = ReturnType<typeof createSheetClipboard>;

export function sheetFontFlags(style: Fields = {}) {
  return {bold:Boolean(style.bold || numeric(style.fontWeight)>=600),italic:style.fontStyle==='italic',
    strike:stringValue(style.textDecoration).includes('line-through'),
    underline:stringValue(style.textDecoration).includes('underline')};
}

type FontToggle = keyof ReturnType<typeof sheetFontFlags>;
export function sheetFontToggle(style: Fields|undefined,mixed:SheetSelection['mixedStyles'],property:FontToggle) {
  const uncertain = mixed?.includes(property) === true;
  const pressed = sheetFontFlags(style)[property] && !uncertain;
  const value = property==='underline' ? pressed ? 'none' : 'single' : !pressed;
  return {pressed,uncertain,format:{font:{[property]:value}}};
}

export function sheetStyleSelect(tools:SheetTools,caption:Caption,value:string,options:readonly OfficeOption[],mixed:boolean,
  change?: (value:string)=>void): HTMLSelectElement {
  const control = tools.select(caption,mixed?'':value,options,change);
  if (mixed) {
    const placeholder = [...control.options].find(option=>option.value==='');
    if (placeholder) {
      placeholder.text = tools.label(['混合','Mixed']);
      placeholder.disabled = true;
    }
  }
  return control;
}

export function sheetStyleButton(tools:SheetTools,caption:Caption,glyph:string,styleCommand:StyleCommand,style:Fields,
  options:{compact?:boolean;pressed?:boolean} = {}): HTMLButtonElement {
  return tools.action(caption,glyph,()=>{
    const command = styleCommand(style);
    if (command) tools.app.act(()=>tools.dispatch(command));
  },{...options,disabled:!styleCommand(style)});
}

export function sheetFontControls(tools: SheetTools, style: Fields, styleCommand: StyleCommand, palette:SheetPalette,
  mixed: SheetSelection['mixedStyles'] = [],borderItems:()=>MenuAction[]=()=>[]) {
  const dispatch = (fields: SpreadsheetEdit | undefined) => { if (fields) tools.app.act(() => tools.dispatch(fields)) };
  const allowed = Boolean(styleCommand({}));
  const lineKey=palette.storage+':underline';
  const remembered=localStorage.getItem(lineKey);
  const toggle = (property: FontToggle, caption: Caption, icon: string) => {
    const {pressed,uncertain,format} = sheetFontToggle(style,mixed,property);
    const apply=property==='underline'&&!pressed&&['double','doubleAccounting'].includes(remembered??'')
      ? {font:{underline:remembered}} : format;
    const control = sheetStyleButton(tools,caption,icon,styleCommand,apply,{pressed,compact:true});
    if (property==='underline') control.dataset.underline=remembered??'single';
    if (uncertain) control.setAttribute('aria-pressed','mixed');
    if(property==='strike')return control;
    const key = itemAt(property, 0).toUpperCase();
    const mac = /Mac/u.test(navigator.platform);
    control.setAttribute('aria-keyshortcuts',(mac ? 'Meta+' : 'Control+')+key);
    control.dataset.hint = tools.label(caption)+' · '+(mac?'⌘':'Ctrl+')+key;
    return control;
  };
  const borders=borderControl(tools,styleCommand,palette.storage,mixed.includes('border'),borderItems());
  const line=mixed.includes('underline')?'':stringValue(style.underlineStyle)||(!sheetFontFlags(style).underline?'none':style.textDecorationStyle==='double'?'double':'single');
  const options=tools.menu(['下划线样式','Underline style'],'chevron-down',([
    ['single','下划线','Single underline'],['double','双下划线','Double underline'],['doubleAccounting','会计用双下划线','Double accounting underline'],
  ] as const).map(([value,zh,en])=>({
    label:tools.label([zh,en]),checked:value===line,
    run:()=>{localStorage.setItem(lineKey,value);dispatch(styleCommand({font:{underline:value}}))},
  })),true,'position');
  options.disabled=!allowed;
  const fill = sheetColorPicker(tools,'fill',style,mixed.includes('fill'),palette,allowed
    ? color=>dispatch(styleCommand({fill:color ? {pattern:'solid',foreground:color} : {pattern:'none'}})) : undefined);
  const fontColor = sheetColorPicker(tools,'font',style,mixed.includes('color'),palette,allowed
    ? color=>dispatch(styleCommand({font:{color}})) : undefined);
  const fontChoice = (value:string)=>({value,label:value,paint:{fontFamily:value}});
  const sizeChoice = (value:string)=>({value,label:value,paint:{fontSize:Number(value)}});
  const size = (raw:string)=>{
    const value=raw.trim().replace(',','.');
    if (!/^\d+(?:\.\d{1,2})?$/u.test(value) || Number(value)<1 || Number(value)>409) return;
    return sizeChoice(String(Number(value)));
  };
  const names = typefaces.map(([value])=>fontChoice(value));
  const family = stringValue(style.fontFamily), points = stringValue(style.fontSize);
  if (family && !names.some(choice=>choice.value===family)) names.unshift(fontChoice(family));
  return [
    sheetFormatPicker(tools,{caption:['字体','Font family'],value:family,mixed:mixed.includes('fontFamily'),choices:names,
      fontCatalog:palette,preview:palette.preview,
      ...optionalField('familyStyle', allowed ? (name,bold,italic)=>dispatch(styleCommand({font:{name,bold,italic,scheme:'none'}})) : undefined),
      ...optionalField('apply', allowed ? (value:string,scheme?:'major'|'minor')=>dispatch(styleCommand({font:{name:value,scheme:scheme??'none'}})) : undefined)}),
    sheetFormatPicker(tools,{caption:['字号','Font size'],value:points,mixed:mixed.includes('fontSize'),
      choices:sheetFontSizes.map(points=>sizeChoice(String(points))),requireInput:true,
      parse:size,invalid:['字号无效，请输入 1 到 409 之间的数值','Font size must be between 1 and 409 pt'],preview:palette.preview,
      ...optionalField('apply', allowed ? (value:string)=>dispatch(styleCommand({font:{size:Number(value)}})) : undefined)}),
    toggle('bold',['加粗','Bold'],'bold'),
    toggle('italic',['斜体','Italic'],'italic'),
    splitTool(toggle('underline',['下划线','Underline'],'underline'),options),
    toggle('strike',['删除线','Strikethrough'],'strikethrough'),borders,fill,fontColor,
  ] as const;
}

const pasteModes: readonly [SheetPasteMode, Caption, string,boolean?][] = [
  ['values', ['仅数值', 'Values only'], 'hash'],
  ['formulas', ['仅公式', 'Formulas only'], 'function-square'],
  ['except-borders',['无边框','All except borders'],'square-dashed'],
  ['transpose', ['转置', 'Transpose'], 'arrow-down-up'],
  ['all', ['带格式粘贴','Paste with formatting'], 'clipboard-paste',true],
  ['picture',['粘贴为图片','Paste picture'],'image'],
  ['text',['只粘贴文本','Text only'],'type'],
  ['all', ['全部', 'All'], 'clipboard-paste'],
  ['formats', ['仅格式', 'Formats only'], 'paintbrush'],
  ['validation', ['仅数据验证', 'Validation only'], 'list-checks'],
  ['column-widths', ['仅列宽', 'Column widths only'], 'columns-2'],
  ['visible-values', ['仅向可见格粘贴值', 'Paste values into visible cells'], 'eye'],
];
type Formats=Awaited<ReturnType<Clipboard['formats']>>;
export function sheetPasteItems(tools: SheetTools, clipboard: Clipboard, formats?:Formats, selection?:SheetSelection): MenuAction[] {
  const disjoint = (selection?.ranges?.length ?? 1)>1;
  const source = formats ? formats.range : clipboard.source();
  const cutting = source?.cut === true;
  const axis = source && sheetRangeAxis(source.range);
  const permits = (mode: SheetPasteMode) => {
    if (disjoint && !(mode==='visible-values' && selection?.visibleRange)) return false;
    if (cutting) return mode==='all' && (!formats || formats.sameBook);
    if (axis && (['except-borders','text','picture','transpose','visible-values'].includes(mode)
        || mode==='column-widths' && axis!=='column')) return false;
    if (!formats) return true;
    if (mode==='picture') return formats.picture;
    if (mode==='text') return formats.text;
    if (mode==='all') return !!source || formats.text || formats.chart;
    if (mode==='visible-values') return !!formats.range?.portable || formats.text;
    if (mode==='except-borders') return !!formats.range?.portable;
    if (mode==='column-widths') return !!source && formats.sameBook;
    return !!source && (formats.sameBook || !!formats.range?.portable);
  };
  const items: MenuAction[] = pasteModes.map(([mode,caption,icon,keep]) => {
    const disabled=!permits(mode);
    const shortcut=!disabled ? undefined : cutting ? tools.label(['剪切仅支持完整粘贴','Cut requires Paste all'])
      : disjoint ? tools.label(['请选择连续区域','Select a single range'])
      : axis ? tools.label(['整行或整列不适用','Not for whole rows or columns']) : undefined;
    return {label:tools.label(caption),icon,disabled,...optionalField('shortcut', shortcut),separated:mode==='all',run:()=>tools.app.act(()=>clipboard.paste(mode,keep))};
  });
  items.splice(7,0,{label:tools.label(['选择性粘贴设置…','Paste special settings…']),icon:'sliders-horizontal',
    disabled:disjoint || cutting || !!formats && !formats.range && !formats.text,separated:true,
    run:()=>tools.app.act(clipboard.openSpecial)});
  return items;
}

export function sheetPasteControl(tools: SheetTools, clipboard: Clipboard, selection: SheetSelection | undefined, copyTools:MenuAction[]=[]): HTMLElement {
  const split = element('div','sheet-paste-split');
  split.setAttribute('role','group');
  split.setAttribute('aria-label',tools.label(['粘贴','Paste']));
  const disjoint = (selection?.ranges?.length ?? 1)>1;
  const primary = tools.primary(tools.action(['粘贴','Paste'],'clipboard-paste',()=>tools.app.act(()=>clipboard.paste('all')),
    {disabled:!selection || disjoint}));
  const options = tools.action(['选择性粘贴','Paste special'],'chevron-down',anchor=>tools.app.act(async()=>{
    const position=anchor.getBoundingClientRect();
    const formats=await clipboard.formats();
    if (!anchor.isConnected && !document.querySelector('.sheet-ribbon')) return;
    const items = sheetPasteItems(tools,clipboard,formats,selection);
    items.push({label:tools.label(['复制活动格','Copy active cell']),icon:'copy',separated:true,
      run:()=>tools.app.act(()=>navigator.clipboard.writeText(selection?.value??''))},...copyTools);
    options.setAttribute('aria-expanded','true');
    tools.app.popups.menu(position,items,{
      restoreFocus:anchor, onClose:()=>options.setAttribute('aria-expanded','false'),
    });
  }),{disabled:!selection,compact:true});
  options.setAttribute('aria-haspopup','menu');
  options.setAttribute('aria-expanded','false');
  split.append(primary,options);
  return split;
}
export function sheetCopyControl(tools:SheetTools, clipboard:Clipboard, selection:SheetSelection|undefined):HTMLElement {
  const disabled=!selection || (selection.ranges?.length??1)>1&&!selection.visibleRange;
  const copy=()=>tools.app.act(clipboard.copy);
  const primary=tools.action(['复制选区','Copy range'],'copy',copy,{disabled,compact:true});
  const shortcut=navigator.platform.startsWith('Mac')?'⌘C':'Ctrl+C';
  primary.setAttribute('aria-keyshortcuts',navigator.platform.startsWith('Mac')?'Meta+C':'Control+C');
  const arrow=tools.action(['复制选项','Copy options'],'chevron-down',anchor=>{
    arrow.setAttribute('aria-expanded','true');
    tools.app.popups.menu(anchor,[
      {label:tools.label(['复制','Copy']),icon:'copy',shortcut,run:copy},
      {label:tools.label(['复制为图片','Copy as picture']),icon:'image',disabled:!!selection?.visibleRange,run:()=>tools.app.act(clipboard.copyPicture)},
    ],{restoreFocus:anchor,onClose:()=>arrow.setAttribute('aria-expanded','false')});
  },{compact:true,disabled});
  arrow.setAttribute('aria-haspopup','menu');
  arrow.setAttribute('aria-expanded','false');
  return splitTool(primary,arrow);
}

export function sheetSelectionStyle(selection: SheetSelection | undefined, protection: Fields, changes: Fields | null): SpreadsheetEdit | undefined {
  if (!selection || protection.readOnly || protection.sheet === true && (protection.formatCells !== false || changes?.protection)) return;
  return styleRanges(selection,changes);
}

export function clearSheetSelection(tools: SheetTools, selection: SheetSelection): Promise<void> {
  let total = 0;
  const commands = (selection.ranges ?? [selection.range]).map<SingleEdit>(reference => {
    const range = sheetRange(reference);
    if (!range) throw new Error('Invalid XLSX edit range');
    const rows = range.end.row - range.start.row + 1;
    const columns = range.end.column - range.start.column + 1;
    total += rows * columns;
    if (total > 20_000) throw new Error(tools.label(['请缩小清除范围', 'Select a smaller range to clear']));
    return { kind: 'sheet.setRange', sheet: selection.sheet, startCell: sheetColumn(range.start.column) + range.start.row,
      values: Array.from({ length: rows }, () => Array<null>(columns).fill(null)) };
  });
  return tools.dispatch(commands.length === 1 ? itemAt(commands, 0) : { kind: 'document.batch', commands });
}

export function editSheetHyperlink(tools:SheetTools,anchor:Anchor,sheetId:string,range:string,source?:Cell['hyperlink'],selection?:SheetSelection,sheets:Fields[]=[]) {
  const current=selection?.value??'';
  const formula=current.startsWith('=');
  const editable=selection&&!formula&&range===selection.cell;
  const text=source?.display??(formula?'':current);
  const destination=source?.target??source?.location??(/^(?:https?:\/\/|mailto:|file:)/iu.test(current)?current:'');
  const locations=sheets.map(s=>({value:String(s.name),label:String(s.name)}));
  tools.app.form(anchor,[
    ...(editable?[{id:'display',label:tools.label(['显示文字','Text to display']),value:text}]:[]),
    {id:'kind',label:tools.label(['链接类型','Link type']),value:source?.kind==='internal'?'internal':source?.localPath?'file':/^mailto:/iu.test(destination)?'email':'external',options:[
      {value:'external',label:tools.label(['网址','Web address'])},
      {value:'file',label:tools.label(['本地文件','Local file'])},
      {value:'internal',label:tools.label(['当前工作簿位置','Place in this workbook'])},
      {value:'email',label:tools.label(['电子邮件地址','Email address'])},
    ]},
    ...(locations.length?[{id:'sheet',label:tools.label(['工作表','Worksheet']),value:'',options:[
      {value:'',label:tools.label(['使用目标中的工作表','From link target'])},...locations]}]:[]),
    {id:'destination',label:tools.label(['链接目标','Link target']),value:destination},
    {id:'tooltip',label:tools.label(['提示文字','Screen tip']),...optionalField('value', source?.tooltip)},
  ],values=>{
    const value=values.destination?.trim()??'';
    if(!value)throw new Error(tools.label(['请输入链接目标','Enter a link target']));
    const internal=values.kind==='internal';
    const location=(values.sheet?"'"+values.sheet.replaceAll("'","''")+"'!":'')+value.replace(/^#/u,'');
    const email=values.kind==='email'?value.replace(/^mailto:/iu,''):'';
    if(values.kind==='email'&&!/^[^@?\s]+@[^@?\s]+(?:\?.*)?$/u.test(email))
      throw new Error(tools.label(['请输入有效的电子邮件地址','Enter a valid email address']));
    const target=email?'mailto:'+email:values.kind==='file'&&value.startsWith('/')?'file://'+value.split('/').map(encodeURIComponent).join('/'):value;
    const display=editable?values.display?.trim()||value:source?.display;
    const edit={kind:'sheet.setHyperlink' as const,sheetId,range,...(internal?{location}:{target,
      ...(source?.kind==='external'&&source.location?{location:source.location}:{})}),
      ...(values.tooltip?{tooltip:values.tooltip}:{}),...(display?{display}:{})};
    return tools.dispatch(editable&&display!==current?{kind:'document.batch',commands:[
      {kind:'sheet.setCell',sheet:sheetId,cell:range,value:display??''},edit,
    ]}:edit);
  },undefined,form=>{
    const nav=element('div','sheet-link-destinations');
    nav.setAttribute('role','group');nav.ariaLabel=tools.label(['链接到','Link to']);
    const fields=element('div','sheet-link-fields');
    const kind=form.querySelector('select');
    if (!kind) throw new Error('Missing XLSX control selector');
    const location=form.querySelectorAll('select')[1]?.closest<HTMLElement>('.field');
    const target=itemAt(form.querySelectorAll('input'), editable?1:0);
    const refresh=()=>{
      const active=kind.value==='file'?'external':kind.value;
      for(const item of nav.querySelectorAll('button'))item.ariaPressed=String(item.dataset.location===active);
      if(location)location.hidden=active!=='internal';
      target.placeholder=kind.value==='email'?'name@example.org':kind.value==='internal'?'A1':kind.value==='file'?'/…':'https://';
    };
    for(const [mode,zh,en,glyph] of [
      ['external','原有文件或网页','Existing file or web page','link'],
      ['internal','本文档中的位置','Place in this document','file-text'],
      ['email','电子邮件地址','Email address','mail'],
    ] as const){
      const item=button(tools.label([zh,en]),()=>{
        if(!(mode==='external'&&kind.value==='file'))kind.value=mode;
        refresh();target.focus();target.select();
      },glyph,'flat-button');
      item.dataset.location=mode;
      nav.append(item);
    }
    fields.append(...form.children);
    form.append(nav,fields);form.parentElement?.classList.add('sheet-link-dialog');
    kind.onchange=refresh;refresh();
    return undefined;
  });
}

export function sheetQuickFormat(tools: SheetTools, selection: SheetSelection, protection: Fields, palette:SheetPalette): HTMLElement | undefined {
  const styleCommand = (style: Fields | null) => sheetSelectionStyle(selection, protection, style);
  if (!styleCommand({})) return;
  const panel = element('div', 'worksheet-quick-format');
  panel.setAttribute('role', 'toolbar');
  panel.setAttribute('aria-label', tools.label(['单元格快捷格式', 'Quick cell formatting']));
  const [family, size, ...formatting] = sheetFontControls(tools, selection.style ?? {}, styleCommand,palette,selection.mixedStyles);
  family.classList.add('office-font-family');
  size.classList.add('office-font-size');
  panel.append(family, size, ...formatting);
  return panel;
}

export type SheetMenuExtras = (cell:HTMLElement, selection:SheetSelection, pickText:()=>void) => {
  table?: MenuAction[]; ordinary?: MenuAction[]; choose:MenuAction; commands:MenuAction[];
};
export function sheetCellMenu(tools: SheetTools, anchor: Anchor, selection: SheetSelection, protection: Fields,
  clipboard: Clipboard, format: () => void, palette:SheetPalette, reference?: MenuAction, picture?:MenuAction,
  extra?:ReturnType<SheetMenuExtras>): void {
  const single = (selection.ranges?.length ?? 1) === 1;
  const writable = !protection.readOnly && selection.writable!==false;
  const permits = (kind:string) => single && !protection.readOnly && (protection.sheet !== true || protection[kind]===false);
  const area=sheetRange(selection.range);
    if(!area)return;
    const {start,end}=area;
  const command = <K extends string, const Payload extends object>(kind: K, properties: Payload) => permits(kind) ? { kind: `sheet.${kind}` as const, sheetId: selection.sheet, ...properties } : undefined;
  const cells = (...[kind, direction]: ['insertCells', 'right'|'down'] | ['deleteCells', 'left'|'up']) => kind==='insertCells' ? command(kind, { range: selection.range, direction }) : command(kind, { range: selection.range, direction });
  const label = (zh: string, en: string) => tools.label([zh, en]);
  const scope = (selection.ranges ?? [selection.range]).join(', ');
  const limit = protection.readOnly ? label('只读工作表','Read-only worksheet')
    : protection.sheet === true ? writable ? label('允许编辑区域','Editable range') : label('工作表受保护','Worksheet is protected')
    : !single ? label('插入和删除需要连续选区','Insert and delete require a contiguous selection') : '';
  const shortcut = navigator.platform.startsWith('Mac') ? '⌘' : 'Ctrl+';
  const clipboardIcon=()=>element('span','worksheet-clipboard-item');
  tools.app.popups.menu(anchor, [
    { leadingSample:clipboardIcon,label: label('复制', 'Copy'), icon: 'copy', shortcut:shortcut+'C', disabled: !single&&!selection.visibleRange, run: () => tools.app.act(clipboard.copy) },
    { leadingSample:clipboardIcon,label: label('剪切', 'Cut'), icon: 'scissors', shortcut:shortcut+'X', disabled: !single || !writable, run: () => tools.app.act(clipboard.cut) },
    { leadingSample:clipboardIcon,label: label('粘贴', 'Paste'), icon: 'clipboard-paste', shortcut:shortcut+'V', disabled: !single || !writable, run: () => tools.app.act(() => clipboard.paste('all')) },
    { leadingSample:clipboardIcon,label: label('选择性粘贴', 'Paste special'), icon: 'clipboard-list', disabled: !single || !writable,
      children: sheetPasteItems(tools,clipboard), run: () => {} },
    { label: label('插入', 'Insert'), icon: 'plus', disabled: !permits('insertRows') && !permits('insertColumns'), separated: true, run: () => {}, children: [
      tools.item(['插入行', 'Insert rows'], command('insertRows', { beforeRow:start.row,count:end.row-start.row+1 })),
      tools.item(['插入列', 'Insert columns'], command('insertColumns', { beforeColumn:start.column,count:end.column-start.column+1 })),
      tools.item(['插入单元格，右移','Insert cells, shift right'], cells('insertCells','right')),
      tools.item(['插入单元格，下移','Insert cells, shift down'], cells('insertCells','down')),
    ] },
    { label: label('删除', 'Delete'), icon: 'trash-2', disabled: !permits('deleteRows') && !permits('deleteColumns'), run: () => {}, children: [
      tools.item(['删除行', 'Delete rows'], command('deleteRows', { startRow:start.row,count:end.row-start.row+1 })),
      tools.item(['删除列', 'Delete columns'], command('deleteColumns', { startColumn:start.column,count:end.column-start.column+1 })),
      tools.item(['删除单元格，左移','Delete cells, shift left'], cells('deleteCells','left')),
      tools.item(['删除单元格，上移','Delete cells, shift up'], cells('deleteCells','up')),
    ] },
    ...(extra?.table??[]),
    { label: label('清除内容', 'Clear contents'), icon: 'eraser', disabled: !writable, run: () => tools.app.act(() => clearSheetSelection(tools,selection)) },
    ...(extra?[extra.choose,...(extra.ordinary??[]),...extra.commands]:[]),
    tools.item(['清除格式', 'Clear formatting'], sheetSelectionStyle(selection,protection,null)),
    { label: label('设置单元格格式', 'Format cells'), icon: 'sliders-horizontal', separated: true,
      shortcut:shortcut+'1', disabled: !sheetSelectionStyle(selection,protection,{}), run:format },
    ...(picture ? [picture] : []),
    ...(reference ? [{ ...reference, separated:true }] : []),
  ], { caption: [scope,limit].filter(Boolean).join(' · '), ...optionalField('toolbar', sheetQuickFormat(tools,selection,protection,palette)) });
}
