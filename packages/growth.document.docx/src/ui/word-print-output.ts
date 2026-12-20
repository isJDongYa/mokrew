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
    const target=ids.get(a.getAttribute('href')!.slice(1));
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
  if (!window.mokrew?.wordPrintPdf || !pages.length) throw new Error('Word PDF output is unavailable.');
  const bytes = await withPrintPages(name, pages, signal, () => window.mokrew!.wordPrintPdf(), 'word', prepareDestinations);
  signal.throwIfAborted();
  const base64 = await printPdfBase64(bytes);
  const plan = pages.map(({ label, width, height }) => ({ label, width, height }));
  return { base64, plan };
}

export async function exportWordPrintPdf(name: string, pages: readonly (PrintablePage & PrintedPage)[], signal: AbortSignal,
  finalize: (base64: string, plan: PrintedPage[], signal: AbortSignal) => Promise<string>,
  scan?: (base64: string, plan: PrintedPage[], signal: AbortSignal) => Promise<PrintedImage[]>, quality?:string,
  metadata?:Pick<PrintedPage,'wordProperties'|'wordOutline'>[]): Promise<void> {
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

export async function exportWordPrintImages(name: string, pages: readonly (PrintablePage & PrintedPage)[], signal: AbortSignal,
  finalize: (base64: string, plan: PrintedPage[], signal: AbortSignal) => Promise<PrintedImage[]>): Promise<void> {
  if (pages.length > 40) throw new Error('Choose up to 40 output pages at a time.');
  const { base64, plan } = await wordPrintPdfSource(name, pages, signal);
  const images = await finalize(base64, plan, signal);
  signal.throwIfAborted();
  const entries = images.map((image, index) => [`page-${String(index + 1).padStart(3, '0')}.png`, decodeBase64(image.base64)] as const);
  const base = name.replace(/\.[^.]+$/u, '');
  if (entries.length === 1) downloadPrintedFile(base + '-' + entries[0]![0], 'image/png', entries[0]![1]);
  else if (entries.length) downloadPrintedFile(base + '-pages.zip', 'application/zip', officeArchive(Object.fromEntries(entries)));
}
