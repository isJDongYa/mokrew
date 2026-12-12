import { button, element, input } from './dom.js';
import { exportPdfPrintLayout, printOfficePages, printPdfPagesWithDevice } from './office-print.js';
import type { PrintablePage } from './office-print.js';
import { officeLabel } from './office-ribbon.js';
import type { Caption } from './office-ribbon.js';
import { pdfPageRange } from './pdf-ocr-panel.js';
import type { Workbench } from './web.js';

type PdfPaper = { width: number; height: number; label?: string };
type Preview = { dialog: HTMLDialogElement; toolbar: HTMLElement; sheets: HTMLElement; progress: HTMLElement;
  print: HTMLButtonElement; signal: AbortSignal };
type Render = (page: number, comments: boolean, signal: AbortSignal, forms:boolean) => Promise<Blob>;
export type PdfPrintSource = { key: string; name: string; sizes: PdfPaper[]; render: Render };
type PrintFile=PdfPrintSource & {range:string};
type Batch = { key:string; selectedPages:number[]; choose:(receive:(files:PdfPrintSource[])=>void,signal:AbortSignal)=>void };
const pointsToCss = 4 / 3;
const pagePaper = {
  a4: [210 / 25.4 * 96, 297 / 25.4 * 96],
  letter: [8.5 * 96, 11 * 96],
} as const;
const defaultRange=(sizes:PdfPaper[])=>sizes.length===1 ? '1' : '1–'+sizes.length;
function printPageRange(value:string,sizes:PdfPaper[]):number[] {
  const numeric=pdfPageRange(value,sizes.length,sizes.length);
  if (numeric.length) return numeric;
  const labels=new Map<string,number>();
  sizes.forEach((size,index)=>{
    if (size.label) labels.set(size.label,labels.has(size.label) ? 0 : index+1);
  });
  const physical=(term:string)=>/^\d+$/u.test(term) ? term : (labels.get(term) || term);
  const resolved=value.split(/[,，]/u).map(part=>{
    const term=part.trim();
    if (labels.get(term)) return physical(term);
    return term.split('–').map(endpoint=>physical(endpoint.trim())).join('–');
  });
  return pdfPageRange(resolved.join(','),sizes.length,sizes.length);
}

export function mountPdfPrintLayout(app:Workbench,preview:Preview,pages:PrintablePage[],name:string,sizes:PdfPaper[],render:Render,batch?:Batch) {
  const local=(caption:Caption)=>officeLabel(app,caption);
  const {dialog,toolbar,sheets,progress,print,signal}=preview;
  dialog.classList.add('pdf-print-preview');
  const files:PrintFile[]=[{key:batch?.key ?? name,name,sizes,render,range:defaultRange(sizes)}];
  let active = files[0]!;
  let build:AbortController|undefined;
  const range=input(local(['打印页码范围','Print page range']),active.range);
  range.setAttribute('aria-label',local(['打印页码范围','Print page range']));
  range.title=local(['输入物理页码或唯一页标签','Enter physical page numbers or unique page labels']);
  range.classList.add('pdf-print-range');
  const rangeMode=element('select','office-select');
  rangeMode.setAttribute('aria-label',local(['打印页范围预设','Print range preset']));
  const selectedOption=new Option(local(['所选页','Selected pages']),'selected');
  selectedOption.disabled=!batch?.selectedPages.length;
  rangeMode.append(new Option(local(['自定义','Custom']),'custom'),new Option(local(['全部页','All pages']),'all'),
    new Option(local(['奇数页','Odd pages']),'odd'),new Option(local(['偶数页','Even pages']),'even'),selectedOption);
  const paper=element('select','office-select');
  paper.setAttribute('aria-label',local(['输出纸张','Output paper']));
  paper.append(new Option(local(['实际大小','Actual size']),'original'),new Option('A4','a4'),new Option('US Letter','letter'));
  const orientation=element('select','office-select');
  orientation.setAttribute('aria-label',local(['打印方向','Print orientation']));
  orientation.append(new Option(local(['自动方向','Automatic orientation']),'auto'),new Option(local(['纵向','Portrait']),'portrait'),
    new Option(local(['横向','Landscape']),'landscape'));
  const scale=input(local(['缩放（%）','Scale (%)']),'','number');
  scale.setAttribute('aria-label',local(['缩放（%）','Scale (%)']));
  scale.placeholder=local(['自动适配','Fit']);
  scale.min='1'; scale.max='400'; scale.step='any';
  const margin=input(local(['边距（pt）','Margin (pt)']),'0','number');
  margin.setAttribute('aria-label',local(['边距（pt）','Margin (pt)']));
  margin.min='0'; margin.step='any';
  const geometry=element('div','pdf-print-geometry');
  for (const [control,label] of [[scale,['缩放 %','Scale %']],[margin,['边距 pt','Margin pt']]] as const) {
    const field=element('label','',local(label));
    field.append(control);
    geometry.append(field);
  }
  const comments=input('','','checkbox');
  comments.checked=true;
  comments.setAttribute('aria-label',local(['打印批注','Print comments']));
  const commentsField=element('label','pdf-print-comment-switch',local(['打印批注','Print comments']));
  commentsField.prepend(comments);
  const forms=input('','','checkbox');
  forms.checked=true;
  const formCaption=local(['打印表单外观','Print form appearances']);
  forms.setAttribute('aria-label',formCaption);
  const formsField=element('label','pdf-print-comment-switch',formCaption);
  formsField.prepend(forms);
  const queue=element('div','pdf-print-queue');
  queue.setAttribute('aria-label',local(['批量打印文件','Batch print files']));
  queue.hidden=true;
  const reload=button(local(['应用打印范围和设置','Apply print range and settings']),()=>void load(),'refresh-cw');
  const held: (HTMLButtonElement|HTMLInputElement|HTMLSelectElement)[]=[range,rangeMode,paper,orientation,scale,margin,comments,forms,reload,print];
  const printer = element('select', 'office-select pdf-print-device');
  printer.setAttribute('aria-label', local(['打印机', 'Printer']));
  printer.add(new Option(local(['系统打印对话框', 'System print dialog']), ''));
  if (window.mokrew) {
    toolbar.insertBefore(printer, progress);
    held.push(printer);
    void window.mokrew.wordPrinters().then(devices => {
      if (signal.aborted) return;
      for (const device of devices) printer.add(new Option(device.displayName || device.name, device.name));
    }, () => { /* The system print dialog remains available. */ });
  }
  const printTitle = () => dialog.dataset.printTitle ?? name;
  const exportCopy=button(local(['导出打印版 PDF','Export print-ready PDF']),()=>app.act(() => runOutput(
    () => exportPdfPrintLayout(printTitle(),pages,signal))),'file-down');
  async function runOutput(operation: () => Promise<unknown>): Promise<void> {
    exportCopy.disabled=true;
    queue.inert=true;
    for(const control of held) control.disabled=true;
    try { await operation() }
    catch (error) {
      if (!signal.aborted) progress.textContent=error instanceof Error ? error.message : String(error);
    }
    finally {
      queue.inert=false;
      for(const control of held) control.disabled=false;
      exportCopy.disabled=!window.mokrew?.wordPrintPdf || !pages.length;
    }
  }
  exportCopy.disabled=!window.mokrew?.wordPrintPdf;
  for(const control of [rangeMode,range,paper,orientation,geometry,commentsField,formsField,reload]) toolbar.insertBefore(control,progress);
  if(batch) {
    const add=button(local(['添加打印文件…','Add PDF files…']),()=>batch.choose(addFiles,signal),'file-plus');
    toolbar.insertBefore(add,progress);
    held.push(add);
    dialog.insertBefore(queue,sheets);
  }
  toolbar.insertBefore(exportCopy,print);
  range.addEventListener('keydown',event=>{
    if (event.key==='Enter' && !event.isComposing) { event.preventDefault(); void load() }
  },{signal});
  range.addEventListener('input',()=>{ rangeMode.value='custom' },{signal});
  rangeMode.addEventListener('change',()=>{
    const mode=rangeMode.value;
    if (mode==='custom') { range.focus(); return }
    if (mode==='all') range.value=defaultRange(active.sizes);
    else if (mode==='selected') range.value=batch!.selectedPages.join(', ');
    else range.value=active.sizes.flatMap((_,index)=>(index+1)%2===Number(mode==='odd') ? [index+1] : []).join(', ');
    void load();
  },{signal});
  for (const control of [paper,orientation,scale,margin]) control.addEventListener('change',()=>void load(),{signal});
  for (const toggle of [comments,forms]) toggle.addEventListener('change',()=>{cache.clear(); void load()},{signal});
  const urls=new Set<string>();
  const cache=new Map<string,Blob>();
  function clear() {
    for(const url of urls) URL.revokeObjectURL(url);
    urls.clear();
    pages.length=0;
    sheets.replaceChildren();
  }
  signal.addEventListener('abort',()=>{clear(); cache.clear()},{once:true});
  function select(file:PrintFile) {
    const edited = active.range !== range.value;
    active.range = range.value;
    setActive(file);
    if (edited) void load(); else paintQueue();
  }
  function setActive(file:PrintFile) {
    active = file;
    range.value = file.range;
    range.title = file.name;
    rangeMode.value='custom';
    selectedOption.disabled=file.key!==batch?.key || !batch?.selectedPages.length;
  }
  function move(file:PrintFile,delta:number) {
    const index=files.indexOf(file), next=index+delta;
    if (next<0 || next>=files.length) return;
    [files[index],files[next]]=[files[next]!,files[index]!];
    void load();
  }
  function remove(file:PrintFile) {
    const index=files.indexOf(file);
    if (files.length===1 || index<0) return;
    files.splice(index,1);
    if (active === file) setActive(files[Math.min(index,files.length-1)]!);
    for(const key of cache.keys()) if(key.startsWith(file.key+'|')) cache.delete(key);
    void load();
  }
  function addFiles(incoming:PdfPrintSource[]) {
    if(signal.aborted) return;
    for(const candidate of incoming) if(!files.some(existing=>existing.key===candidate.key))
      files.push({...candidate,range:defaultRange(candidate.sizes)});
    void load();
  }
  function paintQueue() {
    const oldFocus = document.activeElement instanceof HTMLButtonElement && queue.contains(document.activeElement)
      ? document.activeElement : undefined;
    const oldKey = oldFocus?.parentElement?.dataset.pdfPrintKey;
    let nextFocus: HTMLButtonElement | undefined;
    queue.hidden=files.length<2;
    dialog.classList.toggle('pdf-print-batch',files.length>1);
    dialog.dataset.printTitle=files.length>1 ? local(['批量打印','Batch print']) : files[0]!.name;
    queue.replaceChildren();
    if(queue.hidden) return;
    for(const [index,file] of files.entries()) {
      const row=element('div','pdf-print-queue-row');
      row.dataset.pdfPrintInput=file.name;
      row.dataset.pdfPrintKey=file.key;
      const choose=button(file.name,()=>select(file),undefined,'pdf-print-file-pick');
      choose.textContent=file.name;
      choose.title=file.name;
      choose.setAttribute('aria-pressed',String(file===active));
      const planned=printPageRange(file.range,file.sizes);
      row.append(choose,element('span','muted',planned.length+' / '+file.sizes.length));
      const up=button(local(['前移','Move earlier'])+' · '+file.name,()=>move(file,-1),'chevron-up');
      const down=button(local(['后移','Move later'])+' · '+file.name,()=>move(file,1),'chevron-down');
      up.disabled=index===0;
      down.disabled=index===files.length-1;
      row.append(up,down,button(local(['移除','Remove'])+' · '+file.name,()=>remove(file),'x'));
      queue.append(row);
      if (file.key === oldKey) nextFocus = [...row.querySelectorAll('button')]
        .find(control => !control.disabled && control.ariaLabel === oldFocus?.ariaLabel) ?? choose;
    }
    nextFocus?.focus({ preventScroll: true });
  }

  async function load() {
    if(signal.aborted) return;
    active.range=range.value;
    build?.abort();
    build=new AbortController();
    const cancellation=AbortSignal.any([build.signal,signal]);
    clear();
    paintQueue();
    print.disabled=exportCopy.disabled=true;
    const ordered=files.map(file=>({file,selected:printPageRange(file.range,file.sizes)}));
    const invalid=ordered.find(item=>!item.selected.length);
    if(invalid) {
      const label=local(['页码范围无效','Invalid page range']);
      progress.textContent=files.length>1 ? invalid.file.name+' · '+label : label;
      return;
    }
    const inset=margin.valueAsNumber*pointsToCss;
    const zoom=scale.value==='' ? 0 : scale.valueAsNumber/100;
    if (!Number.isFinite(inset) || inset<0 || scale.value!=='' && (!Number.isFinite(zoom) || zoom<.01 || zoom>4)) {
      progress.textContent=local(['边距须为非负数，缩放须在 1% 至 400% 之间。','Use a nonnegative margin and a scale from 1% to 400%.']);
      return;
    }
    const total=ordered.reduce((sum,item)=>sum+item.selected.length,0);
    const chosen=paper.value==='a4' ? pagePaper.a4 : paper.value==='letter' ? pagePaper.letter : undefined;
    const printComments=comments.checked,printForms=forms.checked;
    const grouped=ordered.length>1;
    const direction=orientation.value;
    let clipped=0;
    progress.textContent='0 / '+total;
    try {
      for(const {file,selected} of ordered) {
        if(grouped) {
          const label=element('div','pdf-print-source-heading');
          label.dataset.pdfPrintSource=file.name;
          label.append(element('strong','',file.name),element('span','muted',selected.join(', ')));
          sheets.append(label);
        }
        for(const page of selected) {
          const size=file.sizes[page-1]!;
          const sourceWidth=size.width*pointsToCss, sourceHeight=size.height*pointsToCss;
          const sizes=chosen ?? [sourceWidth,sourceHeight];
          const wide=direction==='auto' ? sourceWidth>sourceHeight : direction==='landscape';
          const width=wide ? Math.max(...sizes) : Math.min(...sizes);
          const height=wide ? Math.min(...sizes) : Math.max(...sizes);
          const paintWidth=width-2*inset,paintHeight=height-2*inset;
          if (paintWidth<1 || paintHeight<1) throw new RangeError(local(['边距过大，纸张没有可用打印区域。','The margin leaves no printable area.']));
          const fit=Math.min(paintWidth/sourceWidth,paintHeight/sourceHeight);
          const zoomFactor=zoom || fit;
          if (zoomFactor>fit+.001) clipped++;
          const key=[file.key,page,printComments,printForms].join('|');
          const blob=cache.get(key) ?? await file.render(page,printComments,cancellation,printForms);
          cancellation.throwIfAborted();
          cache.set(key,blob);
          const url=URL.createObjectURL(blob);
          urls.add(url);
          const sheet=element('div','pdf-print-surface');
          sheet.dataset.pdfPrintPage=String(page);
          sheet.dataset.pdfPrintSourceName=file.name;
          sheet.dataset.pdfPrintJobPage=String(pages.length+1);
          sheet.style.cssText=`width:${width}px;height:${height}px;display:grid;place-items:center;overflow:hidden;background:#fff`;
          const artwork=element('div','pdf-print-artwork');
          artwork.style.cssText=`position:relative;width:${paintWidth}px;height:${paintHeight}px;overflow:hidden`;
          const image=element('img');
          const pageLabel=app.tr('page')+' '+page+(size.label && size.label!==String(page) ? ' · '+size.label : '');
          image.alt=(grouped ? file.name+' · ' : '')+pageLabel;
          image.src=url;
          image.style.cssText=`position:absolute;left:50%;top:50%;transform:translate(-50%,-50%);width:${sourceWidth*zoomFactor}px;height:${sourceHeight*zoomFactor}px;max-width:none`;
          artwork.append(image);
          sheet.append(artwork);
          pages.push({node:sheet,width,height});
          if (grouped || size.label && size.label!==String(page)) {
            const figure = element('figure', 'pdf-print-sheet');
            const label = grouped ? local(['打印页', 'Print page'])+' '+pages.length+' · '+file.name+' · '+pageLabel : pageLabel;
            figure.append(element('figcaption', 'muted', label), sheet);
            sheets.append(figure);
          } else sheets.append(sheet);
          progress.textContent=pages.length+' / '+total;
        }
      }
      if (clipped) progress.textContent+=' · '+clipped+' '+local(['页按所选比例裁到打印区域','pages clipped at the selected scale']);
      print.disabled=false;
      exportCopy.disabled=!window.mokrew?.wordPrintPdf;
    } catch(error) {
      if(!cancellation.aborted) progress.textContent=error instanceof Error ? error.message : String(error);
    }
  }
  void load();
  return { print: () => runOutput(() => printer.value
    ? printPdfPagesWithDevice(printTitle(), pages, signal, printer.value) : printOfficePages(printTitle(), pages, [], 'pdf')) };
}
