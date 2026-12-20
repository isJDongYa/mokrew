import { element } from '@mokrew/workbench/ui/elements';
import { downloadFile, safeFilename } from '@mokrew/workbench/ui/download';
import { decodeBase64, officeLabel, type Caption } from '@mokrew/workbench/ui/values';
import { numeric as number, stringValue as text, type Fields } from '@mokrew/contracts/field-values';
import { officeArchive } from '@mokrew/document/ui/office-print';
import { pdfPageRange } from '@mokrew/document/ui/page-range';
import type { Workbench } from '@mokrew/growth.web/ui/web';
import { pdfRangeCaption } from './pdf-batch-output.js';
import { showPdfDocxConversion } from './pdf-docx-conversion.js';
import { showPdfPptxConversion } from './pdf-pptx-conversion.js';
import { showPdfXlsxConversion } from './pdf-xlsx-conversion.js';

interface PageSource {
  app: Workbench;
  snapshot: Fields;
  name: string;
  selected: number[];
  page: number;
  signal: AbortSignal;
  revision: number;
  current(): number | undefined;
  read(fields: Fields, signal: AbortSignal): Promise<{ document: { revision: number }; content: Fields }>;
}

type Viewer<T> = (render: T) => HTMLDialogElement | undefined;
interface PreviewClients {
  word(show: Viewer<Parameters<typeof showPdfDocxConversion>[3]>): Promise<void>;
  presentation(data: Fields, show: Viewer<Parameters<typeof showPdfPptxConversion>[3]>): Promise<void>;
}

function pageForm({ app, signal }: PageSource, anchor: HTMLElement,
  fields: Parameters<Workbench['pdfForm']>[1], submit: Parameters<Workbench['pdfForm']>[2],
  prepare: (form: HTMLFormElement) => void) {
  if (signal.aborted) return;
  // The ribbon can replace its button while the range field is focused.
  // The active document owns the form, including cleanup on a view change.
  const dismiss = app.pdfForm(anchor.getBoundingClientRect(), fields, submit, undefined,
    () => signal.removeEventListener('abort', dismiss), prepare);
  if (signal.aborted) dismiss();
  else signal.addEventListener('abort', dismiss, { once: true });
}

export function exportPdfPageRanges(source: PageSource, anchor: HTMLElement, split: boolean, pdfPageCaption: (page: number) => string) {
  const { signal, selected, page } = source;
  const local = (label: Caption) => officeLabel(source.app, label);
  const total = number(source.snapshot.pageCount);
  const groupsOf = (value: string) => (split ? value.split(/[;；]/u) : [value]).map(part => pdfPageRange(part, total, total));
  const validGroups = (groups: number[][]) => groups.every(group => group.length > 0) && (!split || groups.length > 1);
  const initial = split ? selected.length>1 ? selected.join('；') : total>1 ? '1；2–'+total : '1'
    : selected.join('，') || String(page);
  const caption: Caption = split ? ['拆分范围（用分号分组）', 'Split ranges (separate groups with semicolons)'] : ['抽取页码范围', 'Pages to extract'];
  pageForm(source, anchor, [{ id:'ranges', label:local(caption), value:initial }], async values => {
    const ranges = groupsOf(values.ranges ?? '');
    if (!validGroups(ranges)) {
      throw new Error(local(['请输入有效的页码范围', 'Enter a valid page range']));
    }
    const prefix = safeFilename(source.name.replace(/\.pdf$/iu,''),'document');
    const files: Record<string, Uint8Array<ArrayBuffer>> = {};
    for (const [index, pageNumbers] of ranges.entries()) {
      signal.throwIfAborted();
      const result = await source.read({ view:'page-copy', pageNumbers }, signal);
      signal.throwIfAborted();
      if (result.document.revision !== source.revision || source.current() !== source.revision) {
        throw new Error(local(['PDF 已修改，请重新选择页码', 'The PDF changed. Select the page range again.']));
      }
      const name = split ? prefix + '-part-' + String(index + 1).padStart(2,'0') + '.pdf' : prefix + '-pages.pdf';
      const bytes = decodeBase64(text(result.content.base64));
      files[name] = bytes;
      if (!split) downloadFile(new Blob([bytes],{type:'application/pdf'}),name);
    }
    if (split && !signal.aborted) downloadFile(new Blob([new Uint8Array(officeArchive(files))],{type:'application/zip'}),prefix+'-parts.zip');
  },form=>{
    const description=element('div','pdf-range-summary');
    description.setAttribute('aria-live','polite');
    const range=form.querySelector('input')!;
    const display=()=>{
      const groups = groupsOf(range.value);
      const valid = validGroups(groups);
      description.textContent=valid
        ? groups.map((group,i)=>(split ? local(['文件 ','File '])+(i+1)+' · ' : '')+group.map(pdfPageCaption).join('、')).join('\n')
        : local(['请核对页码和分组。','Check page numbers and groups.']);
      form.querySelector('button')!.disabled=!valid;
    };
    range.after(description);
    range.addEventListener('input',display);range.addEventListener('change',display);display();
  });
}

export function openPdfConversion(source: PageSource, format: 'docx' | 'pptx' | 'xlsx', anchor: HTMLElement, clients: PreviewClients) {
  const { app, signal, page, selected, snapshot } = source;
  const local = (label: Caption) => officeLabel(app, label);
  const total = number(snapshot.pageCount);
  const initial=selected.join(',') || (total<=80 ? '1–'+total : String(page));
  const numberOptions=format==='xlsx'?[{id:'pdfCellMode',label:local(['单元格数值','Cell values']),value:'display',options:[
    {value:'display',label:local(['保留显示格式','Preserve display'])},
    {value:'source',label:local(['全部按原文','All as text'])},
    {value:'calculate',label:local(['可计算数值并附原文表','Numeric values with source sheets'])},
  ]}]:[];
  const layoutOptions=format==='docx'?[{id:'pdfLayout',label:local(['版面模式','Layout']),value:'flow',options:[
    {value:'flow',label:local(['流式排版，可编辑文字和表格','Reflow with editable text and tables'])},
    {value:'fixed',label:local(['固定版面，每页转成一张图片','Fixed layout with one image per page'])},
  ]}]:format==='pptx'?[{id:'pdfLayout',label:local(['版面模式','Layout']),value:'layers',options:[
    {value:'layers',label:local(['可编辑文字与页面背景','Editable text over page background'])},
    {value:'image',label:local(['整页图片，保留外观','Page images with fixed appearance'])},
    {value:'editable',label:local(['可编辑对象，复杂区域转图片','Editable objects with images for complex regions'])},
  ]}]:[];
  pageForm(source, anchor,[{id:'pages',label:local(['转换页码范围','Pages to convert']),value:initial},...numberOptions,...layoutOptions],async ({pages='',pdfCellMode,pdfLayout})=>{
    const pagesToConvert=pdfPageRange(pages,total,80);
    if(!pagesToConvert.length) throw new RangeError(local(['请选择 1 至 80 个有效 PDF 页码。','Choose 1 to 80 valid PDF pages.']));
    const converted=await source.read({view:'pdf-'+format+'-conversion',pages:pagesToConvert,...(format==='xlsx'?{pdfCellMode}:{pdfLayout})},signal);
    signal.throwIfAborted();
    if(converted.document.revision!==source.revision || source.current()!==source.revision) {
      throw new Error(local(['PDF 已修改，请重新预览转换。','The PDF changed. Preview the conversion again.']));
    }
    const result = converted.content;
    if (format === 'docx') {
      await clients.word(render => showPdfDocxConversion(app, result, signal, render));
    } else if (format === 'pptx') {
      await clients.presentation(result, render => showPdfPptxConversion(app, result, signal, render));
    } else showPdfXlsxConversion(app, result, signal);
  },form=>{
    const summary=element('div','pdf-range-summary');
    summary.setAttribute('role','status');
    const range=form.querySelector('input')!;
    const update=()=>{
      const pages=pdfPageRange(range.value,total,80);
      range.setAttribute('aria-invalid',String(!pages.length));
      summary.textContent=pages.length?pdfRangeCaption(snapshot,pages):
        local(['请输入有效的物理页码，每次最多 80 页。','Enter valid physical page numbers, at most 80 at a time.']);
      form.querySelector('button')!.disabled=!pages.length;
    };
    range.addEventListener('input',update);form.prepend(summary);update();
  });
}
