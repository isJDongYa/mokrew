import { button, element, input } from './dom.js';
import { exportPdfPrintLayout, printOfficePages, printPdfPagesWithDevice } from './office-print.js';
import type { PrintablePage } from './office-print.js';
import { officeLabel } from './office-ribbon.js';
import type { Caption } from './office-ribbon.js';
import { pdfPageRange } from './pdf-ocr-panel.js';
import type { Workbench } from './web.js';

type PdfPaper = { width: number; height: number };
type Preview = { dialog: HTMLDialogElement; toolbar: HTMLElement; sheets: HTMLElement; progress: HTMLElement;
  print: HTMLButtonElement; signal: AbortSignal };
type Render = (page: number, comments: boolean, signal: AbortSignal) => Promise<Blob>;
export type PdfPrintSource = { key: string; name: string; sizes: PdfPaper[]; render: Render };
type PrintFile=PdfPrintSource & {range:string};
type Batch = { key:string; choose:(receive:(files:PdfPrintSource[])=>void,signal:AbortSignal)=>void };
const pointsToCss = 4 / 3;
const pagePaper = {
  a4: [210 / 25.4 * 96, 297 / 25.4 * 96],
  letter: [8.5 * 96, 11 * 96],
} as const;
const defaultRange=(sizes:PdfPaper[])=>sizes.length===1 ? '1' : '1–'+sizes.length;

export function mountPdfPrintLayout(app:Workbench,preview:Preview,pages:PrintablePage[],name:string,sizes:PdfPaper[],render:Render,batch?:Batch) {
  const local=(caption:Caption)=>officeLabel(app,caption);
  const {dialog,toolbar,sheets,progress,print,signal}=preview;
  dialog.classList.add('pdf-print-preview');
  const files:PrintFile[]=[{key:batch?.key ?? name,name,sizes,render,range:defaultRange(sizes)}];
  let active = files[0]!;
  let build:AbortController|undefined;
  const range=input(local(['打印页码范围','Print page range']),active.range);
  range.setAttribute('aria-label',local(['打印页码范围','Print page range']));
  range.classList.add('pdf-print-range');
  const paper=element('select','office-select');
  paper.setAttribute('aria-label',local(['输出纸张','Output paper']));
  paper.append(new Option(local(['实际大小','Actual size']),'original'),new Option('A4','a4'),new Option('US Letter','letter'));
  const comments=input('','','checkbox');
  comments.checked=true;
  comments.setAttribute('aria-label',local(['打印批注','Print comments']));
  const commentsField=element('label','pdf-print-comment-switch',local(['打印批注','Print comments']));
  commentsField.prepend(comments);
  const queue=element('div','pdf-print-queue');
  queue.setAttribute('aria-label',local(['批量打印文件','Batch print files']));
  queue.hidden=true;
  const reload=button(local(['应用打印范围和设置','Apply print range and settings']),()=>void load(),'refresh-cw');
  const held: (HTMLButtonElement|HTMLInputElement|HTMLSelectElement)[]=[range,paper,comments,reload,print];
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
    finally {
      queue.inert=false;
      for(const control of held) control.disabled=false;
      exportCopy.disabled=!window.mokrew?.wordPrintPdf || !pages.length;
    }
  }
  exportCopy.disabled=!window.mokrew?.wordPrintPdf;
  for(const control of [range,paper,commentsField,reload]) toolbar.insertBefore(control,progress);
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
  paper.addEventListener('change',()=>void load(),{signal});
  comments.addEventListener('change',()=>{cache.clear(); void load()},{signal});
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
      const planned=pdfPageRange(file.range,file.sizes.length,file.sizes.length);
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
    const ordered=files.map(file=>({file,selected:pdfPageRange(file.range,file.sizes.length,file.sizes.length)}));
    const invalid=ordered.find(item=>!item.selected.length);
    if(invalid) {
      const label=local(['页码范围无效','Invalid page range']);
      progress.textContent=files.length>1 ? invalid.file.name+' · '+label : label;
      return;
    }
    const total=ordered.reduce((sum,item)=>sum+item.selected.length,0);
    const chosen=paper.value==='a4' ? pagePaper.a4 : paper.value==='letter' ? pagePaper.letter : undefined;
    const printComments=comments.checked;
    const grouped=ordered.length>1;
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
          const wide=sourceWidth>sourceHeight;
          const width=chosen ? chosen[wide ? 1 : 0] : sourceWidth;
          const height=chosen ? chosen[wide ? 0 : 1] : sourceHeight;
          const scale=Math.min(width/sourceWidth,height/sourceHeight);
          const key=file.key+'|'+page;
          const blob=cache.get(key) ?? await file.render(page,printComments,cancellation);
          cancellation.throwIfAborted();
          cache.set(key,blob);
          const url=URL.createObjectURL(blob);
          urls.add(url);
          const sheet=element('div','pdf-print-surface');
          sheet.dataset.pdfPrintPage=String(page);
          sheet.dataset.pdfPrintSourceName=file.name;
          sheet.dataset.pdfPrintJobPage=String(pages.length+1);
          sheet.style.cssText=`width:${width}px;height:${height}px;display:grid;place-items:center;overflow:hidden;background:#fff`;
          const image=element('img');
          image.alt=(grouped ? file.name+' · ' : '')+app.tr('page')+' '+page;
          image.src=url;
          image.style.cssText=`display:block;width:${sourceWidth*scale}px;height:${sourceHeight*scale}px;max-width:none`;
          sheet.append(image);
          pages.push({node:sheet,width,height});
          if (grouped) {
            const figure = element('figure', 'pdf-print-sheet');
            const label = local(['打印页', 'Print page']) + ' ' + pages.length + ' · ' + file.name + ' · ' + app.tr('page') + ' ' + page;
            figure.append(element('figcaption', 'muted', label), sheet);
            sheets.append(figure);
          } else sheets.append(sheet);
          progress.textContent=pages.length+' / '+total;
        }
      }
      print.disabled=false;
      exportCopy.disabled=!window.mokrew?.wordPrintPdf;
    } catch(error) {
      if(!cancellation.aborted) progress.textContent=error instanceof Error ? error.message : String(error);
    }
  }
  void load();
  return { print: () => runOutput(() => printer.value
    ? printPdfPagesWithDevice(printTitle(), pages, signal, printer.value) : printOfficePages(printTitle(), pages)) };
}
