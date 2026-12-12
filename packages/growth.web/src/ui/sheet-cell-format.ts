import { button, element, field, input } from './dom.js';
import { numeric, officeLabel, solidColor, stringValue } from './office-ribbon.js';
import type { Caption, Fields } from './office-ribbon.js';
import type { SheetSelection } from './office-workbench.js';
import type { Workbench } from './web.js';

type Preview = { text: string; color?: string; sample?: boolean };

const fontStyles: readonly [string, Caption][] = [
  ['none',['无','None']], ['single',['单下划线','Single']], ['double',['双下划线','Double']],
];
const borderStyles: readonly [string, Caption][] = [
  ['', ['保留原边框','Keep current borders']], ['none',['无边框','No borders']], ['thin',['细实线','Thin']],
  ['medium',['中实线','Medium']], ['thick',['粗实线','Thick']], ['dashed',['虚线','Dashed']],
  ['dotted',['点线','Dotted']], ['double',['双线','Double']],
];
const colors = (value: string) => ({ kind: 'rgb', rgb: 'FF' + value.slice(1).toUpperCase() });
const edges = ['left','right','top','bottom'] as const;

export function openSheetCellFormat(app: Workbench, selection: SheetSelection,
  preview: (code: string, signal: AbortSignal) => Promise<Preview>, apply: (style: Fields) => Promise<void>,
  signal?: AbortSignal, restoreFocus?: () => void): void {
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
    return { control: select, view: field(local(label),select) };
  }
  function fieldFrom(label: Caption, value: string, kind = 'text') {
    const control = input('',value,kind);
    return {control,view:field(local(label),control)};
  }
  function check(label: Caption, checked: boolean, group: Fields, key: string): HTMLElement {
    const control = input('',undefined,'checkbox');
    control.checked = checked;
    pending.push(() => { if (control.checked !== checked) group[key] = control.checked });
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
  section('number',['数字','Number'],code.view,example,note);

  const alignment: Fields = {};
  const horizontal = controls(['水平对齐','Horizontal alignment'],[
    ['general',['常规','General']], ['left',['靠左','Left']], ['center',['居中','Center']],
    ['right',['靠右','Right']], ['justify',['两端对齐','Justify']], ['distributed',['分散对齐','Distributed']],
  ], stringValue(style.textAlign) || 'general');
  const vertical = controls(['垂直对齐','Vertical alignment'],[
    ['bottom',['靠下','Bottom']], ['center',['居中','Center']], ['top',['靠上','Top']],
    ['justify',['两端对齐','Justify']], ['distributed',['分散对齐','Distributed']],
  ],style.verticalAlign === 'middle' ? 'center' : stringValue(style.verticalAlign) || 'bottom');
  take(alignment,'horizontal',horizontal.control);
  take(alignment,'vertical',vertical.control);
  section('alignment',['对齐','Alignment'],horizontal.view,vertical.view,
    check(['自动换行','Wrap text'],style.whiteSpace === 'pre-wrap',alignment,'wrapText'),
    check(['缩小字体填充','Shrink to fit'],style.shrinkToFit === true,alignment,'shrinkToFit'));

  const font: Fields = {};
  const name = fieldFrom(['字体','Font family'],stringValue(style.fontFamily) || 'Calibri');
  name.control.maxLength = 127;
  const size = fieldFrom(['字号（磅）','Font size (points)'],String(numeric(style.fontSize) || 11),'number');
  size.control.min = '1';
  size.control.max = '409';
  size.control.step = '0.5';
  size.control.required = true;
  const fontColor = fieldFrom(['字体颜色','Font color'],solidColor(style.color) || '#202126','color');
  const underline = controls(['下划线','Underline'],fontStyles,stringValue(style.textDecoration).includes('underline')
    ? style.textDecorationStyle === 'double' ? 'double' : 'single' : 'none');
  take(font,'name',name.control);
  take(font,'size',size.control,Number);
  take(font,'color',fontColor.control,colors);
  take(font,'underline',underline.control);
  section('font',['字体','Font'],name.view,size.view,fontColor.view,underline.view,
    check(['加粗','Bold'],numeric(style.fontWeight) >= 600,font,'bold'),
    check(['斜体','Italic'],style.fontStyle === 'italic',font,'italic'),
    check(['删除线','Strikethrough'],stringValue(style.textDecoration).includes('line-through'),font,'strike'));

  const border = controls(['外侧边框','Outside borders'],borderStyles,'');
  const stroke = fieldFrom(['边框颜色','Border color'],'#687785','color');
  section('border',['边框','Border'],border.view,stroke.view);

  const fill = controls(['填充方式','Fill pattern'],[
    ['', ['保留原填充','Keep current fill']], ['none',['无填充','No fill']], ['solid',['纯色','Solid color']],
  ],'');
  const fillColor = fieldFrom(['填充颜色','Fill color'],solidColor(style.backgroundColor) || '#e2ece8','color');
  fillColor.control.addEventListener('input',() => { fill.control.value = 'solid' });
  section('fill',['填充','Fill'],fill.view,fillColor.view);

  const protection: Fields = {};
  section('protection',['保护','Protection'],
    check(['锁定单元格','Locked'],style.locked !== false,protection,'locked'),
    check(['隐藏公式','Hidden formula'],style.formulaHidden === true,protection,'hidden'));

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
    if (border.control.value) change.border = Object.fromEntries(edges.map(edge => [edge,{
      style:border.control.value, ...(border.control.value === 'none' ? {} : {color:colors(stroke.control.value)}),
    }]));
    if (fill.control.value) change.fill = {pattern:fill.control.value,
      ...(fill.control.value === 'solid' ? {foreground:colors(fillColor.control.value)} : {})};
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
  visit(0);
  dialog.showModal();
  code.control.focus();
  code.control.select();
  reflect();
}
