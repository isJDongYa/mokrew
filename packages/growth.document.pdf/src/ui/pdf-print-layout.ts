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
import { setOptionalField, itemAt } from '@mokrew/contracts/field-values';
import { choosePdfPrintFiles, pdfPrintPaperSizes, type PdfPaper, type PdfPrintSource, type PrintBatch } from './pdf-print-sources.js';
import type { PrintPreviews } from '@mokrew/document/ui/office-print';
import { printSheet } from './pdf-print-regions.js';
import { pdfImposition,pdfSheetSlot } from './pdf-imposition.js';
import { button, element, input } from '@mokrew/workbench/ui/elements';
import { downloadPrintedFile, printOfficePages, printWithDevice, withPrintPages } from '@mokrew/document/ui/office-print';
import type { Fields } from '@mokrew/contracts/field-values';
import type { PrintablePage } from '@mokrew/workbench/ui/values';
import { officeLabel } from '@mokrew/workbench/ui/values';
import type { Caption } from '@mokrew/workbench/ui/values';
import { pdfPageRange } from '@mokrew/document/ui/page-range';
import type { Workbench } from '@mokrew/growth.web/ui/web';

type PrintFile=PdfPrintSource & {
  range:string;
  job?:AbortController;
  state?:'waiting'|'rendering'|'ready'|'failed'|'cancelled';
  issue?:string;
};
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

export function openPdfPrintLayout(app: Workbench, previews: PrintPreviews, name: string,
  content: Fields, render: PdfPrintSource['render'], batch: PrintBatch) {
  const sizes = pdfPrintPaperSizes(content);
  if (!sizes.length) return;
  const pages: PrintablePage[] = [];
  // Once accepted, the publication owns its prepared pages until completion
  // or explicit cancellation, without a live document or an editor import.
  let publishing: { detached: boolean } | undefined;
  const preview = previews.open(() => print(), {
    detach() {
      if (!publishing) return false;
      publishing.detached = true;
      return true;
    },
  });
  let print: () => Promise<void>;
  try {
    print = mountPdfPrintLayout(app, preview, pages, name, sizes, render, job => { publishing = job; }, batch);
  } catch (error) {
    preview.dialog.close();
    throw error;
  }
  return preview.closed;
}

function mountPdfPrintLayout(app: Workbench, preview: ReturnType<PrintPreviews['open']>, pages: PrintablePage[],
  name: string, sizes: PdfPaper[], render: PdfPrintSource['render'], publish: (job?: { detached: boolean }) => void, batch: PrintBatch) {
  const local=(caption:Caption)=>officeLabel(app,caption);
  const {dialog,toolbar,sheets,progress,print,signal}=preview;
  dialog.classList.add('pdf-print-preview');
  const files:PrintFile[]=[{key:batch.key,name,sizes,render,range:defaultRange(sizes)}];
  let active = itemAt(files, 0);
  let build:AbortController|undefined;
  const range=input(local(['打印页码范围','Print page range']),active.range);
  range.setAttribute('aria-label',local(['打印页码范围','Print page range']));
  range.title=local(['输入物理页码或唯一页标签','Enter physical page numbers or unique page labels']);
  range.classList.add('pdf-print-range');
  const rangeMode=element('select','office-select');
  rangeMode.setAttribute('aria-label',local(['打印页范围预设','Print range preset']));
  const selectedOption=new Option(local(['所选页','Selected pages']),'selected');
  selectedOption.disabled=!batch.selectedPages.length;
  rangeMode.append(new Option(local(['自定义','Custom']),'custom'),new Option(local(['全部页','All pages']),'all'),
    new Option(local(['奇数页','Odd pages']),'odd'),new Option(local(['偶数页','Even pages']),'even'),selectedOption);
  const area=element('select','office-select');
  area.setAttribute('aria-label',local(['打印页面框','Print page box']));
  for(const [key,label] of [
    ['cropBox',local(['裁切框','Crop box'])],['mediaBox',local(['媒体框','Media box'])],
    ['bleedBox',local(['出血框','Bleed box'])],['trimBox',local(['成品框','Trim box'])],['artBox',local(['艺术框','Art box'])],
  ] as const) area.add(new Option(label,key));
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
  const layout=pdfImposition(app,{paper,orientation,margin,scale},batch?.impose===true,()=>void load());
  dialog.insertBefore(layout.panel,sheets);
  const held: (HTMLButtonElement|HTMLInputElement|HTMLSelectElement)[]=[range,rangeMode,area,paper,orientation,scale,margin,comments,forms,reload,print,layout.mode];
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
  const partial=element('label','pdf-print-comment-switch',local(['仅输出就绪文件','Print ready files only']));
  const acceptPartial=input('','','checkbox');
  acceptPartial.setAttribute('aria-label',partial.textContent);
  partial.prepend(acceptPartial);
  partial.hidden=true;
  toolbar.insertBefore(partial,progress);
  held.push(acceptPartial);
  const updateActions=()=>{
    const ready=pages.length>0 && files.every(file=>file.state==='ready' ||
      (acceptPartial.checked && (file.state==='failed' || file.state==='cancelled')));
    print.disabled=!ready;
    exportCopy.disabled=!ready || !window.mokrew?.wordPrintPdf;
  };
  acceptPartial.addEventListener('change',updateActions,{signal});
  async function runOutput(operation: () => Promise<unknown>): Promise<void> {
    if (print.disabled || queue.inert) return;
    exportCopy.disabled=true;
    queue.inert=true;
    layout.panel.inert=true;
    for(const control of held) control.disabled=true;
    const job={detached:false};
    publish(job);
    try { await operation() }
    catch (error) {
      if (!signal.aborted) progress.textContent=error instanceof Error ? error.message : String(error);
    }
    finally {
      publish();
      if (job.detached) {
        if(dialog.open)dialog.close();
      } else if (!signal.aborted) {
        queue.inert=false;
        layout.panel.inert=false;
        for(const control of held) control.disabled=false;
        updateActions();
      }
    }
  }
  exportCopy.disabled=!window.mokrew?.wordPrintPdf;
  for(const control of [rangeMode,range,area,paper,orientation,layout.mode,geometry,commentsField,formsField,reload]) toolbar.insertBefore(control,progress);
  const add=button(local(['添加打印文件…','Add PDF files…']),()=>choosePdfPrintFiles(app, batch, addFiles, signal),'file-plus');
  toolbar.insertBefore(add,progress);
  held.push(add);
  dialog.insertBefore(queue,sheets);
  toolbar.insertBefore(exportCopy,print);
  range.addEventListener('keydown',event=>{
    if (event.key==='Enter' && !event.isComposing) { event.preventDefault(); void load() }
  },{signal});
  range.addEventListener('input',()=>{ rangeMode.value='custom' },{signal});
  rangeMode.addEventListener('change',()=>{
    const mode=rangeMode.value;
    if (mode==='custom') { range.focus(); return }
    if (mode==='all') range.value=defaultRange(active.sizes);
    else if (mode==='selected') range.value=batch.selectedPages.join(', ');
    else range.value=active.sizes.flatMap((_,index)=>(index+1)%2===Number(mode==='odd') ? [index+1] : []).join(', ');
    void load();
  },{signal});
  for (const control of [paper,orientation,scale,margin]) control.addEventListener('change',()=>void load(),{signal});
  for (const toggle of [comments,forms,area]) toggle.addEventListener('change',()=>{cache.clear(); void load()},{signal});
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
    selectedOption.disabled=file.key!==batch.key || !batch.selectedPages.length;
  }
  function move(file:PrintFile,delta:number) {
    const index=files.indexOf(file), next=index+delta;
    if (next<0 || next>=files.length) return;
    [files[index],files[next]]=[itemAt(files, next),itemAt(files, index)];
    void load();
  }
  function remove(file:PrintFile) {
    const index=files.indexOf(file);
    if (files.length===1 || index<0) return;
    files.splice(index,1);
    if (active === file) setActive(itemAt(files, Math.min(index,files.length-1)));
    for(const key of cache.keys()) if(key.startsWith(file.key+'|')) cache.delete(key);
    void load();
  }
  function addFiles(incoming:PdfPrintSource[]) {
    if(signal.aborted) return;
    for(const candidate of incoming) if(!files.some(existing=>existing.key===candidate.key))
      files.push({...candidate,range:candidate.failure ? '' : defaultRange(candidate.sizes)});
    void load();
  }
  function paintQueue() {
    const oldFocus = document.activeElement instanceof HTMLButtonElement && queue.contains(document.activeElement)
      ? document.activeElement : undefined;
    const oldKey = oldFocus?.parentElement?.dataset.pdfPrintKey;
    let nextFocus: HTMLButtonElement | undefined;
    queue.hidden=files.length<2;
    dialog.classList.toggle('pdf-print-batch',files.length>1);
    dialog.dataset.printTitle=files.length>1 ? local(['批量打印','Batch print']) : itemAt(files, 0).name;
    queue.replaceChildren();
    if(queue.hidden) return;
    for(const [index,file] of files.entries()) {
      const row=element('div','pdf-print-queue-row');
      row.dataset.pdfPrintInput=file.name;
      row.dataset.pdfPrintState=file.state ?? 'waiting';
      row.dataset.pdfPrintKey=file.key;
      const choose=button(file.name,()=>select(file),undefined,'pdf-print-file-pick');
      choose.textContent=file.name;
      choose.title=file.name;
      choose.setAttribute('aria-pressed',String(file===active));
      const planned=printPageRange(file.range,file.sizes);
      choose.disabled=!!file.failure;
      const status=element('span','muted',file.state==='rendering' ? local(['准备中','Preparing']) :
        file.state==='ready' ? local(['就绪','Ready'])+' '+planned.length+' / '+file.sizes.length :
        file.state==='failed' ? local(['失败','Failed']) : file.state==='cancelled' ? local(['已取消','Cancelled']) : local(['等待','Waiting']));
      row.append(choose,status);
      if (file.job && (file.state==='rendering' || file.state==='waiting'))
        status.append(button(local(['取消','Cancel'])+' · '+file.name,()=>file.job?.abort(),'circle-stop'));
      const up=button(local(['前移','Move earlier'])+' · '+file.name,()=>move(file,-1),'chevron-up');
      const down=button(local(['后移','Move later'])+' · '+file.name,()=>move(file,1),'chevron-down');
      up.disabled=index===0;
      down.disabled=index===files.length-1;
      row.append(up,down,button(local(['移除','Remove'])+' · '+file.name,()=>remove(file),'x'));
      if (file.issue) row.append(element('div','pdf-print-issue',file.issue));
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
    for(const phase of ['plan','raster','preview','mount','encode','publish'])
      performance.clearMeasures('mokrew.pdf.print.'+phase);
    const start=performance.now();
    partial.hidden=true;
    acceptPartial.checked=false;
    print.disabled=exportCopy.disabled=true;
    const ordered=files.map(file=>{
      const selected=file.failure ? [] : printPageRange(file.range,file.sizes);
      setOptionalField(file, 'issue', file.failure || (!selected.length ? local(['页码范围无效','Invalid page range']) : undefined));
      file.state=file.issue ? 'failed' : 'waiting';
      file.job=new AbortController();
      return {file,selected,job:file.job};
    });
    paintQueue();
    const inset=margin.valueAsNumber*pointsToCss;
    const zoom=scale.value==='' ? 0 : scale.valueAsNumber/100;
    if (!Number.isFinite(inset) || inset<0 || scale.value!=='' && (!Number.isFinite(zoom) || zoom<.01 || zoom>4)) {
      progress.textContent=local(['边距须为非负数，缩放须在 1% 至 400% 之间。','Use a nonnegative margin and a scale from 1% to 400%.']);
      return;
    }
    let grid:ReturnType<typeof layout.grid>;
    try {grid=layout.grid()}
    catch(error) { progress.textContent=error instanceof Error?error.message:String(error);return }
    const capacity=grid?grid.rows*grid.columns:1;
    const total=ordered.reduce((sum,item)=>sum+Math.ceil(item.selected.length/capacity),0);
    const chosen=paper.value==='a4' ? pagePaper.a4 : paper.value==='letter' ? pagePaper.letter : undefined;
    const printComments=comments.checked,printForms=forms.checked,box=area.value;
    const grouped=ordered.length>1;
    const direction=orientation.value;
    let clipped=0;
    progress.textContent='0 / '+total;
    performance.measure('mokrew.pdf.print.plan',{start,detail:{files:files.length,pages:total}});
    let renderMs=0, cacheHits=0;
    for(const {file,selected,job} of ordered) {
      if(file.issue) continue;
      const firstPage=pages.length, previousClipped=clipped;
      const firstSheet=sheets.childElementCount;
      const created:string[]=[];
      const request=AbortSignal.any([cancellation,job.signal]);
      file.state='rendering';
      paintQueue();
      try {
        request.throwIfAborted();
        if(grouped) {
          const label=element('div','pdf-print-source-heading');
          label.dataset.pdfPrintSource=file.name;
          label.append(element('strong','',file.name),element('span','muted',selected.join(', ')));
          sheets.append(label);
        }
        let imposed:{sheet:HTMLElement;output:HTMLElement;caption:HTMLElement;width:number;height:number}|undefined;
        for(const [index,page] of selected.entries()) {
          const entry=itemAt(file.sizes, page-1);
          const size=box==='cropBox'?entry:entry.boxes?.[box];
          if(!size || !(size.width>0 && size.height>0)) throw new Error(local(['当前页的打印框无效','Invalid print box on this page']));
          const sourceWidth=size.width*pointsToCss, sourceHeight=size.height*pointsToCss;
          const sizes=chosen ?? [sourceWidth,sourceHeight];
          const wide=direction==='auto' ? sourceWidth>sourceHeight : direction==='landscape';
          if(index%capacity===0)imposed=undefined;
          const width=imposed?.width ?? (wide ? Math.max(...sizes) : Math.min(...sizes));
          const height=imposed?.height ?? (wide ? Math.min(...sizes) : Math.max(...sizes));
          const slot=grid?pdfSheetSlot(grid,index%capacity,width,height,inset):undefined;
          const paintWidth=slot?.width ?? width-2*inset,paintHeight=slot?.height ?? height-2*inset;
          const position=slot ? file.name+' · '+local(['第 '+page+' 页，行 '+(slot.row+1)+' 列 '+(slot.col+1),'Page '+page+', row '+(slot.row+1)+', column '+(slot.col+1)])+' · ' : '';
          if (paintWidth<1 || paintHeight<1) throw new RangeError(position+(slot
            ? local(['边距或间距过大，请减小间距或行列数。','Reduce the margins, gap or grid dimensions.'])
            : local(['边距过大，纸张没有可用打印区域。','The margin leaves no printable area.'])));
          const fit=Math.min(paintWidth/sourceWidth,paintHeight/sourceHeight);
          const zoomFactor=zoom || fit;
          if (slot && zoomFactor>fit+.000001) throw new RangeError(position+
            local(['页面超出拼版单元，请减小缩放或清空缩放值。','Page exceeds its cell. Reduce the scale or clear it to fit.']));
          if (zoomFactor>fit+.001) clipped++;
          const key=[file.key,page,printComments,printForms,box].join('|');
          const cached=cache.get(key);
          const before=performance.now();
          const blob=cached ?? await file.render(page,printComments,request,printForms,{box,width:size.width,height:size.height});
          request.throwIfAborted();
          if(cached) cacheHits++;
          else renderMs+=performance.now()-before;
          cache.set(key,blob);
          const url=URL.createObjectURL(blob);
          urls.add(url);
          created.push(url);
          const sheet=element('div','pdf-print-surface');
          sheet.dataset.pdfPrintPage=String(page);
          sheet.dataset.pdfPrintSourceName=file.name;
          sheet.dataset.pdfPrintJobPage=String(pages.length+1);
          sheet.style.cssText=`width:${width}px;height:${height}px;display:grid;place-items:center;overflow:hidden;background:#fff`;
          const artwork=element('div','pdf-print-artwork');
          artwork.style.cssText=`position:relative;width:${paintWidth}px;height:${paintHeight}px;overflow:hidden`;
          const image=element('img');
          const pageLabel=app.tr('page')+' '+page+(entry.label && entry.label!==String(page) ? ' · '+entry.label : '');
          image.alt=(grouped ? file.name+' · ' : '')+pageLabel;
          image.src=url;
          image.style.cssText=`position:absolute;left:50%;top:50%;transform:translate(-50%,-50%);width:${sourceWidth*zoomFactor}px;height:${sourceHeight*zoomFactor}px;max-width:none`;
          artwork.append(image);
          if (slot) {
            if (!imposed) {
              sheet.style.position='relative';
              const figure=element('figure','pdf-print-sheet');
              const caption=element('figcaption','muted',file.name+' · '+local(['第 '+(pages.length+1)+' 张','Sheet '+(pages.length+1)]));
              figure.append(caption,sheet);
              sheets.append(figure);
              const output=sheet.cloneNode(false);
              if(!(output instanceof HTMLElement))throw new TypeError('Invalid PDF print surface');
              pages.push({node:output,width,height});
              imposed={sheet,output,caption,width,height};
            }
            artwork.style.position='absolute';
            artwork.style.left=slot.left+'px';
            artwork.style.top=slot.top+'px';
            artwork.dataset.pdfCellPage=String(page);
            artwork.dataset.pdfCellPosition=[slot.row+1,slot.col+1].join(',');
            imposed.sheet.append(artwork);
            imposed.output.append(printSheet(artwork,image,blob).cloneNode(true));
            imposed.caption.append(' · '+pageLabel+' ('+Number((zoomFactor*100).toFixed(2))+'%)');
            progress.textContent=pages.length+' / '+total;
            continue;
          }
          sheet.append(artwork);
          pages.push({node:printSheet(sheet,image,blob),width,height});
          if (grouped || entry.label && entry.label!==String(page)) {
            const figure = element('figure', 'pdf-print-sheet');
            const label = grouped ? local(['打印页', 'Print page'])+' '+pages.length+' · '+file.name+' · '+pageLabel : pageLabel;
            figure.append(element('figcaption', 'muted', label), sheet);
            sheets.append(figure);
          } else sheets.append(sheet);
          progress.textContent=pages.length+' / '+total;
        }
        file.state='ready';
      } catch(error) {
        // A superseding build owns the sheets now. Never roll it back.
        if(cancellation.aborted) return;
        file.state=job.signal.aborted ? 'cancelled' : 'failed';
        file.issue=job.signal.aborted ? local(['重新应用设置可重试','Apply settings to retry'])
          : error instanceof Error ? error.message : String(error);
        pages.length=firstPage;
        clipped=previousClipped;
        while(sheets.childElementCount>firstSheet && sheets.lastElementChild) sheets.lastElementChild.remove();
        for(const url of created) { URL.revokeObjectURL(url); urls.delete(url) }
        for(const key of cache.keys()) if(key.startsWith(file.key+'|')) cache.delete(key);
      }
      paintQueue();
    }
    const issues=files.filter(file=>file.state!=='ready');
    const cachedBytes=[...cache.values()].reduce((size,blob)=>size+blob.size,0);
    progress.textContent=issues.length && !grouped ? itemAt(issues, 0).issue ?? null : pages.length+' / '+total;
    if(grouped && issues.length) {
      progress.textContent+=' · '+issues.length+' '+local(['个文件未就绪','files unavailable']);
      partial.hidden=!pages.length;
    }
    if (clipped) progress.textContent+=' · '+clipped+' '+local(['页按所选比例裁到打印区域','pages clipped at the selected scale']);
    performance.measure('mokrew.pdf.print.preview',{start,detail:{pages:pages.length,renderMs,cacheHits,cachedBytes,failed:issues.length}});
    updateActions();
  }
  void load();
  return () => runOutput(() => printer.value
    ? printWithDevice('pdf', printTitle(), pages, signal, printer.value) : printOfficePages(printTitle(), pages, [], 'pdf'));
}

async function exportPdfPrintLayout(name: string, pages: readonly PrintablePage[], signal: AbortSignal): Promise<void> {
  const print=window.mokrew?.wordPrintPdf?.bind(window.mokrew);
  if (!print || !pages.length) throw new Error('PDF print layout is unavailable.');
  const start = performance.now();
  const bytes = await withPrintPages(name, pages, signal, async () => {
    const mounted = performance.now();
    performance.measure('mokrew.pdf.print.mount', { start, end: mounted, detail: { pages: pages.length } });
    signal.throwIfAborted();
    const data = await print();
    performance.measure('mokrew.pdf.print.encode', { start: mounted, detail: { bytes: data.byteLength } });
    return data;
  }, 'pdf');
  if (signal.aborted) return;
  const publish = performance.now();
  downloadPrintedFile(name.replace(/\.pdf$/iu, '') + '-print.pdf', 'application/pdf', new Uint8Array(bytes));
  performance.measure('mokrew.pdf.print.publish', { start: publish, detail: { bytes: bytes.byteLength } });
}
