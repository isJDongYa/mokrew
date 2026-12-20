import { zipSync } from 'fflate';
import type { PrintedPage } from '@mokrew/contracts/document-engine';
import { element } from './dom.js';

const printableCss = `
  * { box-sizing: border-box; -webkit-print-color-adjust: exact; print-color-adjust: exact }
  @page { margin: 0 }
  body { margin: 0; background: white; color: #222; font: 14px/1.35 system-ui, sans-serif }
  .print-page { break-after: page; margin: 0; overflow: hidden; }
  .print-page:last-child { break-after: auto }
  .office-page { position: relative; padding: var(--page-top,20px) var(--page-right,20px) var(--page-bottom,20px) var(--page-left,20px); white-space: pre-wrap; overflow-wrap: anywhere }
  .word-page-story { position: absolute; inset-inline: var(--page-left, 20px) var(--page-right, 20px) }
  .office-page p { margin: .36em 0 }
  .word-list-marker[data-list-marker]::before { content: attr(data-list-marker) }
  .office-page .word-hanging-punctuation { margin-inline-start:-1ic; position:relative; inset-inline-start:1ic }
  .office-page .word-hanging-punctuation::after { content:"\\3000"; white-space:pre-wrap; letter-spacing:0 }
  .word-run { font-size: var(--run-size) }
  [data-word-line-rule="exact"] .word-run { line-height: 0 }
  [data-word-line-rule="atLeast"] .word-run { line-height: normal }
  .grid-table, .office-slide-table { border-collapse: collapse }
  .grid-table td, .grid-table th, .office-slide-table td { border: 1px solid #ccd8e1; padding: 2px 4px }
  .slide-surface { position: relative; width: 100%; overflow: hidden; container-type: inline-size }
  .slide-shape { overflow: hidden; font-size: 1.5cqw }
  .slide-text-box { display: flex; flex-direction: column; width: 100%; height: 100% }
  .slide-text-paragraph { position: relative; flex: none }
  .slide-paragraph-marker { text-indent: 0 }
  .slide-picture-frame, .slide-picture-outline { position: absolute; inset: 0; border-radius: inherit }
  .slide-picture-frame { overflow: hidden }
  .slide-picture-frame > img { position: absolute; inline-size: 100%; block-size: 100%; max-width: none; max-height: none; object-fit: fill; margin: 0 }
  .office-slide-table, .office-chart, .slide-shape > img { width: 100%; height: 100% }
  .sheet-paper-surface { position: relative; overflow: hidden }
  .sheet-paper-content { position: absolute; display: flex }
  .sheet-paper-heading { position: absolute; inset-inline: 10%; text-align: center; font-size: 12px }
  .sheet-paper-heading:has(.sheet-paper-heading-zone) { display: grid; grid-template-columns: repeat(3, minmax(0, 1fr)); gap: 4px }
  .sheet-paper-heading-zone { min-width: 0; overflow: hidden; white-space: pre-wrap }
  .sheet-paper-grid { border-collapse: separate; border-spacing: 0; table-layout: fixed; font-size: 11px }
  .sheet-paper-grid th { background: #eceff3; color: #4b5568 }
  .sheet-paper-surface[data-monochrome] .sheet-paper-grid th { background: #eee; color: #555 }
  .sheet-paper-grid td, .sheet-paper-grid th { position: relative; padding: 0; line-height: 1.15; white-space: nowrap; overflow: hidden }
  .worksheet-cell-content, .worksheet-cell-diagonal { position: absolute; inset: 0; overflow: hidden }
  .worksheet-cell-diagonal { width: 100%; height: 100% }
  .worksheet-cell-text { position: absolute; white-space: pre; line-height: 1.15 }
  .worksheet-cell-image { display: block; width: 100%; height: 100%; object-fit: contain }
  .sheet-paper-grid[data-lines="false"] td { border-color: transparent }
  img { max-width: 100%; object-fit: contain }
`;

export type PrintablePage = { node: HTMLElement; width: number; height: number };

export function printableClone(source: HTMLElement): HTMLElement {
  const clone = source.cloneNode(true) as HTMLElement;
  clone.hidden = false;
  const sourceCanvases = [...source.querySelectorAll('canvas')];
  clone.querySelectorAll('canvas').forEach((canvas, index) => {
    const image = element('img', canvas.className);
    image.src = sourceCanvases[index]!.toDataURL();
    canvas.replaceWith(image);
  });
  return clone;
}


const wordPrintCss = `
  @page { margin: 0 }
  .word-print-output { display: block; block-size: auto; overflow: visible; background: white; color-scheme: light }
  .word-print-output * { -webkit-print-color-adjust: exact; print-color-adjust: exact }
  .word-print-output .print-page { break-after: page; margin: 0; overflow: hidden }
  .word-print-output .print-page:last-child { break-after: auto }
  .word-print-output .office-slide-print-paper { margin: 0; box-shadow: none }
`;

function mountPrintPages(target: HTMLElement, pages: readonly PrintablePage[], preserveSize: boolean, slides = false): string {
  const paperSizes = new Map<string, string>();
  const doc = target.ownerDocument;
  for (const page of pages) {
    const width = Math.max(72, preserveSize ? page.width : Math.round(page.width));
    const height = Math.max(72, preserveSize ? page.height : Math.round(page.height));
    const size = `${width}px ${height}px`;
    const identifier = paperSizes.get(size) ?? `sheet${paperSizes.size + 1}`;
    paperSizes.set(size, identifier);
    const sheet = doc.createElement('div');
    sheet.className = 'print-page';
    sheet.style.width = `${width}px`;
    sheet.style.minHeight = `${height}px`;
    sheet.style.setProperty('page', identifier);
    // Snapshot slide canvases and reveal single-view sheets in the same copy.
    // Keep the preview attached, including when mounting into a print iframe.
    sheet.append(slides ? printableClone(page.node) : doc.importNode(page.node, true));
    target.append(sheet);
  }
  return [...paperSizes].map(([size, name]) => `@page ${name} { size: ${size}; margin: 0 }`).join('\n');
}

export type WordPrintSettings = {
  deviceName: string;
  copies: number;
  collate: boolean;
  duplex: 'simplex' | 'longEdge' | 'shortEdge';
  background: boolean;
};

export function printWordPagesWithSettings(name: string, pages: readonly PrintablePage[], signal: AbortSignal, settings: WordPrintSettings) {
  return withPrintPages(name, pages, signal, async () => {
    if (!window.mokrew?.wordPrint) throw new Error('Desktop printing is unavailable.');
    return window.mokrew.wordPrint(settings);
  });
}

export function printPdfPagesWithDevice(name: string, pages: readonly PrintablePage[], signal: AbortSignal, deviceName: string) {
  return printWithDevice(name, pages, signal, deviceName, 'pdf');
}

export function printSlidePagesWithDevice(name: string, pages: readonly PrintablePage[], signal: AbortSignal, deviceName: string) {
  return printWithDevice(name, pages, signal, deviceName, 'slide');
}

function printWithDevice(name: string, pages: readonly PrintablePage[], signal: AbortSignal, deviceName: string, format: 'pdf' | 'slide') {
  return withPrintPages(name, pages, signal, async () => {
    if (!window.mokrew?.wordPrint) throw new Error('Desktop printing is unavailable.');
    return window.mokrew.wordPrint({ deviceName, copies: 1, collate: true, duplex: 'simplex', background: true }, format);
  }, format);
}

async function withPrintPages<T>(name: string, pages: readonly PrintablePage[], signal: AbortSignal,
  action: () => Promise<T>, format: 'word' | 'sheet' | 'slide' | 'pdf' = 'word'): Promise<T> {
  const word = format === 'word' || format === 'slide';
  const output = element('div', 'office-print-export ' + (word ? 'word-print-output ' : '') + format + '-print-export');
  output.setAttribute('aria-hidden', 'true');
  const paperRules = mountPrintPages(output, pages, word || format === 'pdf', format === 'slide');
  if (format==='word') {
    // The preview is still mounted. A PDF destination must belong to the
    // exported DOM, including when a range excludes the linked page.
    const ids=new Map<string,string>();
    for (const target of output.querySelectorAll<HTMLElement>('[id^="print-word-"]')){
      const id='output-'+target.id;
      ids.set(target.id,id);
      target.id=id;
    }
    for(const a of output.querySelectorAll<HTMLAnchorElement>('a[href^="#print-word-"]')){
      const target=ids.get(a.getAttribute('href')!.slice(1));
      if(target)a.setAttribute('href','#'+target);
      else a.removeAttribute('href');
    }
    for(const cell of output.querySelectorAll<HTMLTableCellElement>('td[headers]'))
      cell.headers=cell.headers.split(/\s+/u).map(id=>ids.get(id)??id).join(' ');
  }
  const style = element('style');
  style.textContent = `
    @media screen { .office-print-export { display: none !important } }
    @media print {
      body:has(> .office-print-export) { display: block; block-size: auto; overflow: visible; background: white }
      body:has(> .office-print-export) > :not(.office-print-export) { display: none !important }
      body:has(> .office-print-export) > dialog::backdrop { display: none !important }
      ${word ? wordPrintCss : printableCss}
      ${paperRules}
    }
  `;
  const oldTitle = document.title;
  document.title = name;
  document.head.append(style);
  document.body.append(output);
  try {
    await Promise.allSettled([...output.querySelectorAll('img')].map(image => image.decode()));
    await document.fonts.ready;
    signal.throwIfAborted();
    return await action();
  } finally {
    output.remove();
    style.remove();
    document.title = oldTitle;
  }
}

export type PrintedWordImage = { base64: string; label: string };

async function wordPrintPdfSource(name: string, pages: readonly (PrintablePage & PrintedPage)[], signal: AbortSignal) {
  if (!window.mokrew?.wordPrintPdf || !pages.length) throw new Error('Word PDF output is unavailable.');
  const bytes = await withPrintPages(name, pages, signal, () => window.mokrew!.wordPrintPdf());
  signal.throwIfAborted();
  const base64 = await printPdfBase64(bytes);
  const plan = pages.map(({ label, width, height }) => ({ label, width, height }));
  return { base64, plan };
}

function printPdfBase64(bytes: Uint8Array) {
  return new Promise<string>((resolve, reject) => {
    const reader = new FileReader();
    reader.addEventListener('load', () => resolve(String(reader.result).split(',', 2)[1]!), { once: true });
    reader.addEventListener('error', () => reject(reader.error), { once: true });
    reader.readAsDataURL(new Blob([new Uint8Array(bytes)], { type: 'application/pdf' }));
  });
}

function downloadPrintedFile(name: string, mimeType: string, bytes: Uint8Array) {
  const url = URL.createObjectURL(new Blob([new Uint8Array(bytes)], { type: mimeType }));
  const link = element('a');
  link.href = url;
  link.download = name;
  link.click();
  setTimeout(() => URL.revokeObjectURL(url), 2000);
}
const decoded = (base64: string) => Uint8Array.from(atob(base64), character => character.charCodeAt(0));

export async function prepareWordPrintPdf(name: string, pages: readonly (PrintablePage & PrintedPage)[], signal: AbortSignal,
  scan?: (base64: string, plan: PrintedPage[], signal: AbortSignal) => Promise<PrintedWordImage[]>, quality?:string,
  metadata?:Pick<PrintedPage,'wordProperties'|'wordOutline'>[]) {
  const prepared=quality&&quality!=='high'?await prepareWordPdfPictures(pages,quality==='standard'?1.5:.75,signal):pages;
  // Keep the source and download file names out of the underlying PDF Info
  // dictionary, including the earlier revision before finalization.
  const caption=metadata?'PDF':name;
  let { base64, plan } = await wordPrintPdfSource(caption, prepared, signal);
  if(scan){
    signal.throwIfAborted();
    const images=await scan(base64,plan,signal);
    if(images.length!==plan.length)throw new Error('The PDF raster preview changed page count.');
    const scanned=images.map((image,i)=>{
      const node=element('div','word-print-paper');
      const paper=plan[i]!;
      node.style.inlineSize=paper.width+'px';node.style.blockSize=paper.height+'px';
      const raster=element('img');
      raster.alt='';raster.src='data:image/png;base64,'+image.base64;
      Object.assign(raster.style,{display:'block',width:'100%',height:'100%'});
      node.append(raster);
      return {...plan[i]!,node};
    });
    signal.throwIfAborted();
    ({base64,plan}=await wordPrintPdfSource(caption,scanned,signal));
  }
  if(metadata)plan.forEach((item,i)=>Object.assign(item,metadata[i]));
  return {base64,plan};
}

export async function exportWordPrintPdf(name: string, pages: readonly (PrintablePage & PrintedPage)[], signal: AbortSignal,
  finalize: (base64: string, plan: PrintedPage[], signal: AbortSignal) => Promise<string>,
  scan?: (base64: string, plan: PrintedPage[], signal: AbortSignal) => Promise<PrintedWordImage[]>, quality?:string,
  metadata?:Pick<PrintedPage,'wordProperties'|'wordOutline'>[]): Promise<void> {
  const {base64,plan}=await prepareWordPrintPdf(name,pages,signal,scan,quality,metadata);
  const pdf = await finalize(base64, plan, signal);
  if (!signal.aborted) downloadPrintedFile(name.replace(/\.[^.]+$/u, '') + '.pdf', 'application/pdf', decoded(pdf));
}

// Resample only the cloned pictures. Keep text, hyperlinks, vector art and
// transparency intact and base the pixel budget on paper size, not preview zoom.
async function prepareWordPdfPictures(pages:readonly (PrintablePage & PrintedPage)[],scale:number,signal:AbortSignal){
  const output:(PrintablePage & PrintedPage)[]=[];
  for(const page of pages){
    const images=Array.from(page.node.querySelectorAll('img'));
    if(!images.length){output.push(page);continue}
    const node=page.node.cloneNode(true) as HTMLElement;
    const copies=node.querySelectorAll('img');
    for(const [index,image] of images.entries()){
      if(image.hidden||!image.offsetWidth||!image.offsetHeight||image.src.startsWith('data:image/svg+xml'))continue;
      try{await image.decode()}catch{continue}
      signal.throwIfAborted();
      const factor=Math.min(1,Math.max(image.offsetWidth*scale/image.naturalWidth,image.offsetHeight*scale/image.naturalHeight));
      if(!(factor<1))continue;
      const canvas=element('canvas');
      canvas.width=Math.max(1,Math.round(image.naturalWidth*factor));
      canvas.height=Math.max(1,Math.round(image.naturalHeight*factor));
      const context=canvas.getContext('2d');
      if(!context)continue;
      context.imageSmoothingQuality='high';
      context.drawImage(image,0,0,canvas.width,canvas.height);
      const copy=copies[index]!;
      try{
        const data=canvas.toDataURL('image/png');
        if(!data.startsWith('data:image/'))continue;
        copy.src=data;copy.removeAttribute('srcset');
        copy.style.width=image.offsetWidth+'px';copy.style.height=image.offsetHeight+'px';
      }catch{ /* Preserve original pixels for non-readable sources. */ }
    }
    output.push({...page,node});
  }
  return output;
}

export async function exportSheetPrintPdf(name: string, pages: readonly PrintablePage[], signal: AbortSignal): Promise<void> {
  if (!window.mokrew?.wordPrintPdf || !pages.length) throw new Error('Spreadsheet PDF output is unavailable.');
  const bytes = await withPrintPages(name, pages, signal, () => window.mokrew!.wordPrintPdf(), 'sheet');
  if (!signal.aborted) downloadPrintedFile(name.replace(/\.[^.]+$/u, '') + '.pdf', 'application/pdf', new Uint8Array(bytes));
}

export async function slidePrintBytes(name: string, pages: readonly PrintablePage[], signal: AbortSignal) {
  if (!window.mokrew?.wordPrintPdf || !pages.length) throw new Error('Presentation PDF output is unavailable.');
  return withPrintPages(name, pages, signal, () => window.mokrew!.wordPrintPdf(), 'slide');
}

export async function exportSlidePrintPdf(name: string, pages: readonly PrintablePage[], signal: AbortSignal): Promise<void> {
  const bytes = await slidePrintBytes(name,pages,signal);
  if (!signal.aborted) downloadPrintedFile(name.replace(/\.[^.]+$/u, '') + '.pdf', 'application/pdf', new Uint8Array(bytes));
}

export async function exportPdfPrintLayout(name: string, pages: readonly PrintablePage[], signal: AbortSignal): Promise<void> {
  if (!window.mokrew?.wordPrintPdf || !pages.length) throw new Error('PDF print layout is unavailable.');
  const start = performance.now();
  const bytes = await withPrintPages(name, pages, signal, async () => {
    const mounted = performance.now();
    performance.measure('mokrew.pdf.print.mount', { start, end: mounted, detail: { pages: pages.length } });
    signal.throwIfAborted();
    const data = await window.mokrew!.wordPrintPdf();
    performance.measure('mokrew.pdf.print.encode', { start: mounted, detail: { bytes: data.byteLength } });
    return data;
  }, 'pdf');
  if (signal.aborted) return;
  const publish = performance.now();
  downloadPrintedFile(name.replace(/\.pdf$/iu, '') + '-print.pdf', 'application/pdf', new Uint8Array(bytes));
  performance.measure('mokrew.pdf.print.publish', { start: publish, detail: { bytes: bytes.byteLength } });
}

export async function exportSheetSelectionImage(name: string, range: string, page: PrintablePage, signal: AbortSignal,
  render: (pdf: string, plan: PrintedPage[], signal: AbortSignal) => Promise<PrintedWordImage[]>): Promise<void> {
  if (!window.mokrew?.wordPrintPdf) throw new Error('Spreadsheet image output is unavailable.');
  const width = Math.max(72, Math.round(page.width));
  const height = Math.max(72, Math.round(page.height));
  const bytes = await withPrintPages(name, [page], signal, () => window.mokrew!.wordPrintPdf(), 'sheet');
  const images = await render(await printPdfBase64(bytes), [{ label: '1', width, height }], signal);
  signal.throwIfAborted();
  const output = images[0];
  if (!output) throw new Error('Spreadsheet image output is empty.');
  let result = decoded(output.base64);
  if (page.width < 72 || page.height < 72) {
    const bitmap = await createImageBitmap(new Blob([new Uint8Array(result)], { type: 'image/png' }));
    const clipped = element('canvas');
    clipped.width = Math.max(1, Math.round(bitmap.width * Math.min(1, page.width / width)));
    clipped.height = Math.max(1, Math.round(bitmap.height * Math.min(1, page.height / height)));
    clipped.getContext('2d')?.drawImage(bitmap, 0, 0);
    bitmap.close();
    result = decoded(clipped.toDataURL('image/png').split(',', 2)[1]!);
  }
  downloadPrintedFile(name.replace(/\.[^.]+$/u, '') + '-' + range.replace(/[^A-Z\d]+/giu, '-') + '.png', 'image/png', result);
}

export type WordImageOutput = {
  long: boolean;
  scale: number;
  save?: (pictures:{name:string; raster:string}[],signal:AbortSignal)=>Promise<string[]>;
};

// Read PNG sizes before allocating a long sheet. Decode one page at a time,
// keeping each source page at the requested scale, including mixed orientations.
async function wordPageImages(images:PrintedWordImage[],signal:AbortSignal,output?: WordImageOutput) {
  if (!output || (!output.long && output.scale===1)) return images.map(image=>image.base64);
  const sizes=images.map(({base64})=>{
    const header=new DataView(decoded(base64.slice(0,32)).buffer);
    const dimension=(at:number)=>Math.max(1,Math.round(header.getUint32(at)*output.scale));
    return {width:dimension(16),height:dimension(20)};
  });
  const canvas=element('canvas');
  const ctx=canvas.getContext('2d');
  if(!ctx)throw new Error('无法生成图片。');
  const resize=(width:number,height:number)=>{
    if(height>32767 || width>32767 || width*height>64_000_000)
      throw new Error('长图过大，请降低清晰度、缩小页范围或选择逐页图片。');
    canvas.width=width;
    canvas.height=height;
    ctx.fillStyle='#fff';
    ctx.fillRect(0,0,width,height);
    ctx.imageSmoothingQuality='high';
  };
  const result:string[]=[];
  let top=0;
  try {
    if(output.long)resize(Math.max(...sizes.map(s=>s.width)),sizes.reduce((height,s)=>height+s.height,0));
    for (const [i,{base64}] of images.entries()){
      signal.throwIfAborted();
      const {width,height}=sizes[i]!;
      if(!output.long)resize(width,height);
      const page=await createImageBitmap(new Blob([decoded(base64)],{type:'image/png'}));
      try{
        signal.throwIfAborted();
        ctx.drawImage(page,Math.floor((canvas.width-width)/2),top,width,height);
      }finally{page.close()}
      if(output.long)top+=height;
      if(!output.long||i===images.length-1){
        const data=canvas.toDataURL('image/png').split(',',2)[1];
        if(!data)throw new Error('无法生成图片，请减小输出范围。');
        result.push(data);
      }
    }
    return result;
  }finally{canvas.width=canvas.height=0}
}

export async function exportWordPrintImages(name: string, pages: readonly (PrintablePage & PrintedPage)[], signal: AbortSignal,
  finalize: (base64: string, plan: PrintedPage[], signal: AbortSignal) => Promise<PrintedWordImage[]>, output?:WordImageOutput) {
  if (pages.length > 40) throw new Error('Choose up to 40 output pages at a time.');
  const { base64, plan } = await wordPrintPdfSource(name, pages, signal);
  const images = await finalize(base64, plan, signal);
  signal.throwIfAborted();
  if(!images.length || images.length!==plan.length)throw new Error('预览与输出页数不一致，请重新选择。');
  const pictures=await wordPageImages(images,signal,output);
  signal.throwIfAborted();
  const entries=pictures.map((raster,i)=>({name:output?.long?'long.png':'page-'+String(i+1).padStart(3,'0')+'.png',raster}));
  const base = name.replace(/\.[^.]+$/u, '');
  if(output?.save){
    const paths=await output.save(entries.map(({name,raster})=>({name:base+'-'+name,raster})),signal);
    return {paths};
  }
  const download=base+(entries.length===1?'-'+entries[0]!.name:'-pages.zip');
  if(entries.length===1)downloadPrintedFile(download,'image/png',decoded(entries[0]!.raster));
  else downloadPrintedFile(download,'application/zip',officeArchive(Object.fromEntries(entries.map(({name,raster})=>[name,decoded(raster)]))));
  return {download};
}

export async function printOfficePages(name: string, pages: readonly PrintablePage[], fonts: readonly FontFace[] = [],
  format?: 'word' | 'slide' | 'pdf'): Promise<void> {
  if (!pages.length) return;
  const frame = element('iframe', 'office-print-frame');
  frame.tabIndex = -1;
  frame.setAttribute('aria-hidden', 'true');
  document.body.append(frame);
  const target = frame.contentDocument;
  const window = frame.contentWindow;
  if (!target || !window) { frame.remove(); throw new Error('Print view unavailable') }
  target.title = name;
  const word = format === 'word' || format === 'slide';
  const styles = word ? [...document.querySelectorAll<HTMLLinkElement>('link[rel="stylesheet"]')]
    .filter(link => /\/(theme|workbench|panels|katex\.min)\.css$/u.test(new URL(link.href).pathname))
    .map(link => new Promise<void>((resolve, reject) => {
      const copy = target.createElement('link');
      copy.rel = 'stylesheet';
      copy.href = link.href;
      copy.addEventListener('load', () => resolve(), { once: true });
      copy.addEventListener('error', () => reject(new Error('Print stylesheet unavailable')), { once: true });
      target.head.append(copy);
    })) : [];
  if (word) {
    target.documentElement.dataset.theme = 'light';
    target.body.className = 'word-print-output';
  }
  for (const face of fonts) target.fonts.add(face);
  const stylesheet = target.createElement('style');
  // A fractional PDF page rounded down here can overflow onto a blank sheet.
  stylesheet.textContent = (word ? wordPrintCss : printableCss) + mountPrintPages(target.body, pages, word || format === 'pdf', format === 'slide');
  target.head.append(stylesheet);
  const dispose = () => frame.remove();
  window.addEventListener('afterprint', dispose, { once: true });
  try {
    await Promise.all(styles);
    await Promise.allSettled([...target.images].map(image => image.decode()));
    await target.fonts.ready;
    window.focus();
    window.print();
  } catch (error) { dispose(); throw error }
}

export function officeArchive(entries: Record<string, Uint8Array>): Uint8Array {
  return zipSync(entries, { level: 0 });
}

export async function getSheetPdfBytes(name:string,pages:readonly PrintablePage[],signal:AbortSignal) {
  if(!window.mokrew?.wordPrintPdf||!pages.length)throw new Error('Spreadsheet PDF output is unavailable.');
  return withPrintPages(name,pages,signal,()=>window.mokrew!.wordPrintPdf(),'sheet');
}
