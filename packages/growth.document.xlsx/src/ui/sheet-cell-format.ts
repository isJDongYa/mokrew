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
import type { SheetSelection } from './sheet-workbench.js';
import {borderStyles, borderLineGrid} from './sheet-border-styles.js';
import { angleDial, borderDiagram, numberCategories } from './sheet-format-widgets.js';
import { fontSizes, typefaces } from '@mokrew/document/ui/office-workbench';
import { button, element, field, input } from '@mokrew/workbench/ui/elements';
import { itemAt, numeric, solidColor, stringValue } from '@mokrew/contracts/field-values';
import { officeLabel } from '@mokrew/workbench/ui/values';
import type { Caption } from '@mokrew/workbench/ui/values';
import type { Fields } from '@mokrew/contracts/field-values';
import type { Workbench } from '@mokrew/growth.web/ui/web';

type Preview = { text: string; color?: string; sample?: boolean };

const fontStyles: readonly [string, Caption][] = [
  ['none',['无','None']], ['single',['单下划线','Single']], ['double',['双下划线','Double']],
];
const colors = (value: string) => ({ kind: 'rgb', rgb: 'FF' + value.slice(1).toUpperCase() });

export function openSheetCellFormat(app: Workbench, selection: SheetSelection,
  preview: (code: string, signal: AbortSignal) => Promise<Preview>, apply: (style: Fields) => Promise<void>,
  signal?: AbortSignal, restoreFocus?: () => void, initialTab = 'number', mergeState?: {merged:boolean; reason:string},
  readEdges?:()=>Promise<Fields[]>): void {
  if (signal?.aborted || document.querySelector('.sheet-cell-format[open]')) return;
  const local = (caption: Caption) => officeLabel(app, caption);
  const title = local(['设置单元格格式', 'Format cells']);
  const style = selection.style ?? {};
  const dialog = element('dialog', 'sheet-cell-format');
  dialog.setAttribute('aria-label', title);
  const header = element('header');
  header.append(element('strong', '', title), element('small', '', (selection.ranges ?? [selection.range]).join(', ')));
  header.append(button(app.tr('close'), () => dialog.close(), 'x'));
  const form = element('form');
  const tabs = element('div', 'sheet-cell-format-tabs');
  tabs.setAttribute('role','tablist');
  tabs.setAttribute('aria-label', title);
  const pane = element('div', 'sheet-cell-format-panes');
  const commands: { tab: HTMLButtonElement; surface: HTMLElement }[] = [];
  const pending: (() => void)[] = [];
  const change: Fields = {};
  const section = (id: string, caption: Caption, ...controls: HTMLElement[]) => {
    const label = local(caption);
    const surface = element('section', 'sheet-cell-format-pane');
    const tab = button(label, () => visit(commands.findIndex(entry => entry.tab === tab)));
    surface.id = 'sheet-cell-format-pane-' + id;
    surface.setAttribute('role','tabpanel');
    surface.setAttribute('aria-label',label);
    tab.setAttribute('role','tab');
    tab.setAttribute('aria-controls',surface.id);
    tab.dataset.formatTab = id;
    surface.append(...controls);
    tabs.append(tab);
    pane.append(surface);
    commands.push({tab,surface});
  };
  function visit(index: number, focus = false): void {
    commands.forEach(({tab,surface},position) => {
      const selected = index === position;
      tab.setAttribute('aria-selected',String(selected));
      tab.tabIndex = selected ? 0 : -1;
      surface.hidden = !selected;
      if (selected && tab.dataset.formatTab==='border') surface.querySelector('.sheet-border-editor')?.dispatchEvent(new Event('preview'));
    });
    if (focus) commands[index]?.tab.focus();
  }
  tabs.addEventListener('keydown',event => {
    const active = commands.findIndex(entry => entry.tab === event.target);
    if (active < 0) return;
    const index = event.key === 'Home' ? 0
      : event.key === 'End' ? commands.length - 1
      : event.key === 'ArrowLeft' ? (active + commands.length - 1) % commands.length
      : event.key === 'ArrowRight' ? (active + 1) % commands.length : -1;
    if (index < 0) return;
    event.preventDefault();
    visit(index,true);
  });
  function controls(label: Caption, choices: readonly [string, Caption][], value: string) {
    const select = element('select');
    for (const [key, name] of choices) select.append(new Option(local(name),key));
    select.value = value;
    select.setAttribute('aria-label',local(label));
    return { control: select, view: field(local(label),select) };
  }
  function fieldFrom(label: Caption, value: string, kind = 'text') {
    const control = input('',value,kind);
    control.setAttribute('aria-label',local(label));
    return {control,view:field(local(label),control)};
  }
  function check(label: Caption, checked: boolean, group: Fields, key: string): HTMLElement {
    const control = input('',undefined,'checkbox');
    control.checked = checked;
    const mixedKey=key==='wrapText'?'wrap':key;
    control.indeterminate=Boolean(selection.mixedStyles?.includes(mixedKey));
    const mixed=control.indeterminate;
    pending.push(() => { if (!control.indeterminate && (mixed || control.checked !== checked)) group[key] = control.checked });
    return field(local(label),control);
  }
  function take(group: Fields, key: string, control: HTMLInputElement | HTMLSelectElement,
    convert: (value: string) => unknown = value => value) {
    const old = control.value;
    pending.push(() => { if (control.value !== old) group[key] = convert(control.value) });
  }

  const code = fieldFrom(['格式代码','Format code'],stringValue(style.numberFormat) || 'General');
  code.control.maxLength = 255;
  const sample = element('output','sheet-format-preview');
  sample.setAttribute('aria-label',local(['格式预览','Format preview']));
  sample.setAttribute('aria-live','polite');
  const note = element('p','muted');
  note.setAttribute('role','status');
  const example = element('div','field');
  example.append(element('span','',local(['格式预览','Format preview'])),sample);
  const categories=numberCategories(local,code.control);
  section('number',['数字','Number'],code.view,example,categories,note);

  const alignment: Fields = {};
  const horizontal = controls(['水平对齐','Horizontal alignment'],[
    ['general',['常规','General']], ['left',['靠左','Left']], ['center',['居中','Center']],
    ['right',['靠右','Right']], ['justify',['两端对齐','Justify']], ['distributed',['分散对齐','Distributed']],
    ['centerContinuous',['跨列居中','Center across selection']],['fill',['填充','Fill']],
  ], stringValue(style.horizontalMode??style.textAlign) || 'general');
  const vertical = controls(['垂直对齐','Vertical alignment'],[
    ['bottom',['靠下','Bottom']], ['center',['居中','Center']], ['top',['靠上','Top']],
    ['justify',['两端对齐','Justify']], ['distributed',['分散对齐','Distributed']],
  ],style.verticalAlign === 'middle' ? 'center' : stringValue(style.verticalAlign) || 'bottom');
  take(alignment,'horizontal',horizontal.control);
  take(alignment,'vertical',vertical.control);
  const indent=fieldFrom(['缩进','Indent'],String(numeric(style.indent)),'number');
  indent.control.min='0'; indent.control.max='250';
  const enableIndent=()=>{indent.control.disabled=!['left','right','distributed'].includes(horizontal.control.value)};
  horizontal.control.onchange=enableIndent;
  enableIndent();
  pending.push(()=>{if (!indent.control.disabled && Number(indent.control.value)!==numeric(style.indent)) alignment.indent=Number(indent.control.value)});
  const wrap=check(['自动换行','Wrap text'],style.whiteSpace==='pre-wrap',alignment,'wrapText');
  const shrink=check(['缩小字体填充','Shrink to fit'],style.shrinkToFit===true,alignment,'shrinkToFit');
  const box=(node:HTMLElement)=>{
    const input=node.querySelector('input');
    if(!input)throw new Error('Missing worksheet format checkbox');
    return input;
  };
  for (const [one,two] of [[wrap,shrink],[shrink,wrap]] as const) box(one).onchange=()=>{
    if (box(one).checked) { box(two).indeterminate=false; box(two).checked=false }
  };
  const merge=check(['合并单元格','Merge cells'],Boolean(mergeState?.merged),change,'mergeCells');
  box(merge).disabled=!mergeState||Boolean(mergeState.reason);
  section('alignment',['对齐','Alignment'],horizontal.view,vertical.view,indent.view,
    angleDial(local,style,read=>pending.push(read),alignment),wrap,shrink,merge,element('small','muted',mergeState?.reason));

  const font: Fields = {};
  const name = fieldFrom(['字体','Font family'],stringValue(style.fontFamily) || 'Calibri');
  name.control.maxLength = 127;
  const size = fieldFrom(['字号（磅）','Font size (points)'],String(numeric(style.fontSize) || 11),'number');
  size.control.min = '1';
  size.control.max = '409';
  size.control.step = '0.01';
  size.control.required = true;
  const fontColor = fieldFrom(['字体颜色','Font color'],solidColor(style.color) || '#202126','color');
  const underline = controls(['下划线','Underline'],fontStyles,stringValue(style.textDecoration).includes('underline')
    ? style.textDecorationStyle === 'double' ? 'double' : 'single' : 'none');
  take(font,'name',name.control);
  take(font,'size',size.control,Number);
  take(font,'color',fontColor.control,colors);
  take(font,'underline',underline.control);
  const bold=check(['加粗','Bold'],numeric(style.fontWeight)>=600,font,'bold');
  const italic=check(['斜体','Italic'],style.fontStyle==='italic',font,'italic');
  const strike=check(['删除线','Strikethrough'],stringValue(style.textDecoration).includes('line-through'),font,'strike');
  const scripts=controls(['特殊效果','Effects'],[['baseline',['正常','Normal']],['superscript',['上标','Superscript']],
    ['subscript',['下标','Subscript']]],stringValue(style.fontVerticalAlign)||'baseline');
  take(font,'verticalAlignment',scripts.control);
  const styles=[local(['常规','Regular']),local(['加粗','Bold']),local(['倾斜','Italic']),local(['加粗倾斜','Bold italic'])];
  const weight=fieldFrom(['字形','Font style'],'');
  function suggest(node:typeof name,values:string[],id:string) {
    const list=element('datalist');
    list.id='sheet-format-'+id;
    list.append(...values.map(value=>new Option(value,value)));
    node.control.setAttribute('list',list.id);
    node.view.append(list);
  }
  suggest(name,typefaces.map(([value])=>value),'family');
  suggest(weight,styles,'style');
  suggest(size,fontSizes.map(([value])=>value),'size');
  const line=element('div','sheet-font-preview');
  const exampleText=element('span','','中文 AaBb 123');
  line.append(exampleText);
  const previewFont=()=>{
    const b=box(bold).checked,i=box(italic).checked;
    if (document.activeElement!==weight.control) weight.control.value=itemAt(styles, Number(b)+2*Number(i));
    const script=scripts.control.value;
    Object.assign(exampleText.style,{fontFamily:name.control.value,fontSize:Math.min(56,Number(size.control.value)*(script==='baseline'?1:.7))+'pt',
      fontWeight:b?'bold':'normal',fontStyle:i?'italic':'normal',color:fontColor.control.value,
      verticalAlign:script==='baseline'?'baseline':script==='superscript'?'super':'sub',
      textDecoration:[box(strike).checked?'line-through':'',underline.control.value==='none'?'':'underline',
        underline.control.value==='double'?'double':''].join(' ').trim()||'none'});
  };
  weight.control.oninput=()=>{
    const index=styles.indexOf(weight.control.value);
    if (index<0) return;
    box(bold).indeterminate=box(italic).indeterminate=false;
    box(bold).checked=Boolean(index%2);
    box(italic).checked=index>1;
  };
  weight.control.onblur=previewFont;
  form.addEventListener('input',previewFont);
  previewFont();
  section('font',['字体','Font'],name.view,weight.view,size.view,fontColor.view,underline.view,scripts.view,bold,italic,strike,line);

  const border = controls(['线条样式','Line style'],borderStyles,'thin');
  const stroke = fieldFrom(['边框颜色','Border color'],'#687785','color');
  section('border',['边框','Border'],border.view,stroke.view,borderLineGrid(local,border.control),
    borderDiagram(local,selection,border.control,stroke.control,change,read=>pending.push(read),readEdges));

  const fill = controls(['填充方式','Fill pattern'],[
    ['', ['保留原填充','Keep current fill']], ['none',['无填充','No fill']], ['solid',['纯色','Solid color']],
    ['lightHorizontal',['横线','Horizontal']],['lightVertical',['竖线','Vertical']],['lightDown',['斜线','Diagonal']],
    ['lightGrid',['网格','Grid']],['gray125',['浅灰点阵','Dotted']],
  ],'');
  const fillColor = fieldFrom(['填充颜色','Fill color'],solidColor(style.backgroundColor) || '#e2ece8','color');
  const pattern=fieldFrom(['图案颜色','Pattern color'],solidColor(style.patternColor)||'#525c71','color');
  const texture=element('div','sheet-font-preview');
  const paintFill=()=>{
    const type=fill.control.value;
    pattern.control.disabled=!type||type==='none'||type==='solid';
    const fg=pattern.control.value;
    const stripe=(angle:number)=>'repeating-linear-gradient('+angle+'deg,'+fg+' 0 1px,transparent 1px 5px)';
    texture.style.backgroundColor=type==='none'?'transparent':type?fillColor.control.value:stringValue(style.backgroundColor);
    texture.style.backgroundImage=!type?stringValue(style.backgroundImage):pattern.control.disabled?'none':type==='gray125'?
      'radial-gradient('+fg+' 1px,transparent 1px)':type==='lightGrid'?stripe(0)+','+stripe(90):
      stripe(type==='lightVertical'?90:type==='lightDown'?135:0);
    texture.style.backgroundSize=type==='gray125'?'5px 5px':'auto';
  };
  fillColor.control.oninput=()=>{ if (!fill.control.value||fill.control.value==='none') fill.control.value='solid';paintFill() };
  pattern.control.oninput=fill.control.onchange=paintFill;
  paintFill();
  section('fill',['图案','Patterns'],fill.view,fillColor.view,pattern.view,texture);

  const protection: Fields = {};
  section('protection',['保护','Protection'],
    check(['锁定单元格','Locked'],style.locked !== false,protection,'locked'),
    check(['隐藏公式','Hidden formula'],style.formulaHidden === true,protection,'hidden'),
    element('p','muted',local(['锁定和隐藏公式将在保护工作表后生效。','Locking and hiding formulas take effect when the sheet is protected.'])));

  const footer = element('div','actions');
  const cancel = button(app.tr('cancel'),() => dialog.close(),undefined,'flat-button');
  const submit = element('button','primary-button',app.tr('confirm'));
  submit.type = 'submit';
  footer.append(cancel,submit);
  form.append(tabs,pane,footer);
  dialog.append(header,form);
  let activeRequest: AbortController | undefined;
  let formatted: string | undefined;
  const reflect = () => {
    activeRequest?.abort();
    const request = new AbortController();
    activeRequest = request;
    const value = code.control.value;
    formatted = undefined;
    submit.disabled = true;
    void preview(value,request.signal).then(result => {
      if (request.signal.aborted) return;
      sample.value = result.text;
      if(example.firstElementChild)example.firstElementChild.textContent=local(['格式预览','Format preview'])+' · '+selection.cell;
      sample.style.color = result.color ?? '';
      note.textContent = result.sample ? local(['预览使用示例数值','Preview uses a sample value']) : '';
      formatted = value;
      submit.disabled = false;
    }).catch(() => {
      if (request.signal.aborted) return;
      sample.value = '';
      note.textContent = local(['格式代码无效','Invalid format code']);
    });
  };
  const initialCode = code.control.value;
  code.control.addEventListener('input',reflect);
  form.addEventListener('submit',event => {
    event.preventDefault();
    if (submit.disabled || formatted !== code.control.value) return;
    for (const group of [change, alignment, font, protection]) for (const key of Object.keys(group)) delete group[key];
    for (const commit of pending) commit();
    if (formatted !== initialCode) change.numberFormat = formatted;
    if (Object.keys(alignment).length) change.alignment = alignment;
    if (Object.keys(font).length) change.font = font;
    if (Object.keys(protection).length) change.protection = protection;
    if (fill.control.value) change.fill = {pattern:fill.control.value,
      ...(fill.control.value === 'solid' ? {foreground:colors(fillColor.control.value)} :
        fill.control.value==='none'?{}:{foreground:colors(pattern.control.value),background:colors(fillColor.control.value)})};
    if (!Object.keys(change).length) { dialog.close(); return }
    app.act(async () => {
      submit.disabled = true;
      try { await apply(change); if (dialog.open) dialog.close() }
      finally { submit.disabled = false }
    });
  });
  const close = () => { if (dialog.open) dialog.close() };
  dialog.addEventListener('close',() => {
    activeRequest?.abort();
    signal?.removeEventListener('abort',close);
    dialog.remove();
    restoreFocus?.();
  },{once:true});
  signal?.addEventListener('abort',close,{once:true});
  document.body.append(dialog);
  const index = Math.max(0,commands.findIndex(({tab})=>tab.dataset.formatTab === initialTab));
  visit(index);
  dialog.showModal();
  if (!index) { code.control.focus(); code.control.select() }
  else commands[index]?.tab.focus();
  reflect();
}
