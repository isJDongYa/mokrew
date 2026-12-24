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
import { cloneWordElement } from './word-dom.js';
import { itemAt } from '@mokrew/contracts/field-values';
import { decodeBase64 } from '@mokrew/workbench/ui/values';
import type { PrintDeviceSettings, PrintedPage } from '@mokrew/contracts/document-engine';
import type { PrintablePage } from '@mokrew/workbench/ui/values';
import { element } from '@mokrew/workbench/ui/elements';
import { downloadPrintedFile, officeArchive, printPdfBase64, withPrintPages, type PrintedImage } from '@mokrew/document/ui/office-print';

function prepareDestinations(output: HTMLElement) {
  // The preview is still mounted. A PDF destination must belong to the
  // exported DOM, including when a range excludes the linked page.
  const ids=new Map<string,string>();
  for (const target of output.querySelectorAll<HTMLElement>('[id^="print-word-"]')){
    const id='output-'+target.id;
    ids.set(target.id,id);
    target.id=id;
  }
  for(const a of output.querySelectorAll<HTMLAnchorElement>('a[href^="#print-word-"]')){
    const target=ids.get(a.getAttribute('href')?.slice(1) ?? '');
    if(target)a.setAttribute('href','#'+target);
    else a.removeAttribute('href');
  }
  for(const cell of output.querySelectorAll<HTMLTableCellElement>('td[headers]'))
    cell.headers=cell.headers.split(/\s+/u).map(id=>ids.get(id)??id).join(' ');
}

export function printWordPagesWithSettings(name: string, pages: readonly PrintablePage[], signal: AbortSignal, settings: PrintDeviceSettings) {
  return withPrintPages(name, pages, signal, async () => {
    if (!window.mokrew?.wordPrint) throw new Error('Desktop printing is unavailable.');
    return window.mokrew.wordPrint(settings);
  }, 'word', prepareDestinations);
}

async function wordPrintPdfSource(name: string, pages: readonly (PrintablePage & PrintedPage)[], signal: AbortSignal) {
  const client=window.mokrew;
  if (!client?.wordPrintPdf || !pages.length) throw new Error('Word PDF output is unavailable.');
  const bytes = await withPrintPages(name, pages, signal, () => client.wordPrintPdf(), 'word', prepareDestinations);
  signal.throwIfAborted();
  const base64 = await printPdfBase64(bytes);
  const plan = pages.map(({ label, width, height }) => ({ label, width, height }));
  return { base64, plan };
}

export async function prepareWordPrintPdf(name: string, pages: readonly (PrintablePage & PrintedPage)[], signal: AbortSignal,
  scan?: (base64: string, plan: PrintedPage[], signal: AbortSignal) => Promise<PrintedImage[]>, quality?:string,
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
      const paper=itemAt(plan, i);
      node.style.inlineSize=paper.width+'px';node.style.blockSize=paper.height+'px';
      const raster=element('img');
      raster.alt='';raster.src='data:image/png;base64,'+image.base64;
      Object.assign(raster.style,{display:'block',width:'100%',height:'100%'});
      node.append(raster);
      return {...itemAt(plan, i),node};
    });
    signal.throwIfAborted();
    ({base64,plan}=await wordPrintPdfSource(caption,scanned,signal));
  }
  if(metadata)plan.forEach((item,i)=>Object.assign(item,metadata[i]));
  return {base64,plan};
}

export async function exportWordPrintPdf(name: string, pages: readonly (PrintablePage & PrintedPage)[], signal: AbortSignal,
  finalize: (base64: string, plan: PrintedPage[], signal: AbortSignal) => Promise<string>,
  scan?: (base64: string, plan: PrintedPage[], signal: AbortSignal) => Promise<PrintedImage[]>, quality?:string,
  metadata?:Pick<PrintedPage,'wordProperties'|'wordOutline'>[]): Promise<void> {
  const {base64,plan}=await prepareWordPrintPdf(name,pages,signal,scan,quality,metadata);
  const pdf = await finalize(base64, plan, signal);
  if (!signal.aborted) downloadPrintedFile(name.replace(/\.[^.]+$/u, '') + '.pdf', 'application/pdf', decodeBase64(pdf));
}

// Resample only the cloned pictures. Keep text, hyperlinks, vector art and
// transparency intact and base the pixel budget on paper size, not preview zoom.
async function prepareWordPdfPictures(pages:readonly (PrintablePage & PrintedPage)[],scale:number,signal:AbortSignal){
  const output:(PrintablePage & PrintedPage)[]=[];
  for(const page of pages){
    const images=Array.from(page.node.querySelectorAll('img'));
    if(!images.length){output.push(page);continue}
    const node=cloneWordElement(page.node, HTMLElement, true);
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
      const copy=itemAt(copies, index);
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

export type WordImageOutput = {
  long: boolean;
  scale: number;
  save?: (pictures:{name:string; raster:string}[],signal:AbortSignal)=>Promise<string[]>;
};

// Read PNG sizes before allocating a long sheet. Decode one page at a time,
// keeping each source page at the requested scale, including mixed orientations.
async function wordPageImages(images:PrintedImage[],signal:AbortSignal,output?: WordImageOutput) {
  if (!output || (!output.long && output.scale===1)) return images.map(image=>image.base64);
  const sizes=images.map(({base64})=>{
    const header=new DataView(decodeBase64(base64.slice(0,32)).buffer);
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
      const {width,height}=itemAt(sizes, i);
      if(!output.long)resize(width,height);
      const page=await createImageBitmap(new Blob([decodeBase64(base64)],{type:'image/png'}));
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
  finalize: (base64: string, plan: PrintedPage[], signal: AbortSignal) => Promise<PrintedImage[]>, output?:WordImageOutput) {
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
  const download=base+(entries.length===1?'-'+itemAt(entries, 0).name:'-pages.zip');
  if(entries.length===1)downloadPrintedFile(download,'image/png',decodeBase64(itemAt(entries, 0).raster));
  else downloadPrintedFile(download,'application/zip',officeArchive(Object.fromEntries(entries.map(({name,raster})=>[name,decodeBase64(raster)]))));
  return {download};
}
