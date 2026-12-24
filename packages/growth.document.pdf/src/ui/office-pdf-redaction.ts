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
import { pdfOperation, type PdfOperation, type PdfEdit } from './pdf-edit.js';
import { isBox } from '@mokrew/contracts/pdf-values';
import type { PdfSelection } from './pdf-selection.js';
import { button, element, textButton } from '@mokrew/workbench/ui/elements';
import { itemAt, numbers, numeric, object, stringValue } from '@mokrew/contracts/field-values';
import { officeLabel } from '@mokrew/workbench/ui/values';
import type { Fields } from '@mokrew/contracts/field-values';
import type { OfficeView } from '@mokrew/document/ui/office-workbench';
import type { OfficeField } from '@mokrew/document/ui/office-ribbon';
import { pdfPageRange } from '@mokrew/document/ui/page-range';
import type { PdfReviewTools } from './office-pdf-annotations.js';
import type { Workbench } from '@mokrew/growth.web/ui/web';

type Point = { x: number; y: number };
type Appearance = { before: string; preview: string; page: number };
export type PdfRedactionMark = { id: string; annotationId: string; page: number; index: number; rect?: number[] };
export type PdfRedactedCopyProof = { digest:string; pendingMarks:number; pageCount:number; checks:unknown };
const redactedCopies=new WeakMap<Workbench,Map<string,PdfRedactedCopyProof>>();

export function rememberPdfRedactedCopy(app:Workbench,filename:string,proof:PdfRedactedCopyProof):void {
  let outputs=redactedCopies.get(app);
  if (!outputs) { outputs=new Map<string, PdfRedactedCopyProof>(); redactedCopies.set(app,outputs) }
  outputs.delete(filename);
  outputs.set(filename,proof);
  if (outputs.size>16) {
    const first=outputs.keys().next();
    if(!first.done)outputs.delete(first.value);
  }
}

export function pdfRedactedCopyProof(app:Workbench,filename:string):PdfRedactedCopyProof|undefined {
  return redactedCopies.get(app)?.get(filename);
}

function bounds(points: Point[]) {
  const x = Math.min(...points.map(point => point.x));
  const y = Math.min(...points.map(point => point.y));
  return { x, y, width: Math.max(...points.map(point => point.x)) - x, height: Math.max(...points.map(point => point.y)) - y };
}

function selectedQuads(target: PdfSelection) {
  const quads = target.quadPoints;
  if (!target.selectedText || !quads?.length || quads.length % 8 !== 0) return undefined;
  const unique = new Map<string, number[]>();
  for (let offset = 0; offset < quads.length; offset += 8) {
    const quad = quads.slice(offset, offset + 8).map(value => Number(value.toFixed(6)));
    unique.set(quad.join(','), quad);
  }
  return [...unique.values()].flat();
}

export function pdfRedactionTools(view: OfficeView<PdfEdit>, target: PdfSelection, sizes:Fields[], rgb:(hex:string)=>number[], review?: PdfReviewTools) {
  const { tools } = view;
  const selected = object(target.annotation);
  const annotationId = selected.subtype === 'Redact' && typeof selected.ref === 'string' ? stringValue(selected.id) : '';
  const rect = isBox(selected.rect) ? selected.rect : undefined;
  const writable = Boolean(annotationId) && !(numeric(selected.flags) & (64 | 128));
  const version=review?.redactionVersion?.();
  const checkVersion=()=>{
    if(!version||version!==review?.redactionVersion?.())
      throw new Error(tools.label(['PDF 已变化，请重新选择遮盖标记和页面。','The PDF changed. Select the marks and pages again.']));
  };
  const position = (kind: PdfOperation['operation'], pageNumber: number, fields: Fields) => pdfOperation({ operation: kind, pageNumber, ...fields });
  const create = (pageNumber: number, box: Fields, quadPoints?: number[]) => position('addRedactAnnotation', pageNumber, {
    ...box, ...(quadPoints ? { quadPoints } : {}), text: tools.label(['待遮盖', 'Marked for redaction']),
  });
  const quads = selectedQuads(target);
  const points: Point[] = [];
  if (quads) for (let index = 0; index < quads.length; index += 2) points.push({ x: itemAt(quads, index), y: itemAt(quads, index + 1) });
  const text = tools.command(['标记待遮盖文字', 'Mark selected text for redaction'], 'highlighter',
    quads ? create(target.page, bounds(points), quads) : undefined);
  const area = tools.action(['标记待遮盖区域', 'Mark area for redaction'], 'scan', () => {
    if (target.selectedArea && target.box) {
      const box = target.box;
      tools.app.act(() => tools.dispatch(create(target.page, box)));
      return;
    }
    review?.draw?.('redaction-area', ({ page, points }) => tools.app.act(() => tools.dispatch(create(page, bounds(points)))));
  }, { disabled: !review?.draw && !target.selectedArea });
  const appearance=(current:Fields):OfficeField[]=>{
    const color=current.interiorColor;
    const fill=numbers(color)&&color.length===3&&color.every(v=>v>=0&&v<=1)
      ? '#'+color.map(v=>Math.round(v*255).toString(16).padStart(2,'0')).join('') : '#000000';
    return [
      {id:'fill',label:['遮盖填充','Redaction fill'],type:'color',value:fill},
      {id:'caption',label:['遮盖说明（可选）','Overlay text (optional)'],value:stringValue(current.overlayText)},
      {id:'repeat',label:['说明排布','Overlay text layout'],value:current.repeatOverlayText===true?'repeat':'once',
        options:[['once',['居中一次','Center once']],['repeat',['重复排列','Repeat']]]},
    ];
  };
  const readAppearance=(values:Record<string,string>)=>{
    checkVersion();
    const fillColor=rgb(values.fill??'');
    const light=itemAt(fillColor, 0)*0.299+itemAt(fillColor, 1)*0.587+itemAt(fillColor, 2)*0.114>0.5;
    const overlayText=values.caption?.trim()||null;
    return {fillColor,overlayText,repeatOverlayText:!!overlayText&&values.repeat==='repeat',
      defaultAppearance:overlayText?'/Helv 12 Tf '+(light?'0':'1')+' g':null,justification:overlayText?1:null};
  };
  const selectedPages=review?.selectedPages?.()??[];
  const pages=tools.form(['标记整页待遮盖','Mark full pages for redaction'],'files',[
    {id:'pages',label:['待标记页码范围','Pages to mark'],value:selectedPages.length?selectedPages.join(','):String(target.page)},
    ...appearance({}),
  ],version&&sizes.length ? values=>{
    const style=readAppearance(values);
    const chosen=pdfPageRange(values.pages??'',sizes.length,1000);
    if (!chosen.length)throw new Error(tools.label(['请输入有效页码。一次撤销操作最多包含 1000 个标记。','Enter a valid range of up to 1,000 marks per undo step.']));
    const edits=chosen.map(n=>{
      const box=sizes[n-1]?.mediaBox;
      if(!isBox(box)||box[2]<=box[0]||box[3]<=box[1])
        throw new Error(tools.label(['整页尺寸不可用，请重新打开文档。','The page size is unavailable. Reopen the document.']));
      return create(n,{x:box[0],y:box[1],width:box[2]-box[0],height:box[3]-box[1],...style});
    });
    return edits.length===1 ? itemAt(edits, 0) : {operation:'batch',edits};
  }:undefined,'position');
  const style=tools.form(['设置遮盖外观','Set redaction appearance'],'paint-bucket',appearance(selected),
    version&&writable ? values=>position('updateRedactAnnotation',target.page,{annotationId,...readAppearance(values)}) : undefined,'position');
  const preview = tools.action(['预览遮盖外观', 'Preview redaction appearance'], 'eye',
    () => tools.app.act(() => review?.previewRedaction(target.page, annotationId)), { disabled: !annotationId || !review });
  const apply = tools.action(['导出脱敏副本', 'Export redacted copy'], 'file-output',
    () => tools.app.act(() => review?.applyRedaction(target.page, annotationId)), { disabled: !review });
  const move = tools.action(['移动遮盖范围', 'Move redaction mark'], 'move', () => {
    if (!rect || !writable) return;
    review?.draw?.('redaction-move', ({ page, points }) => {
      const first = itemAt(points, 0), last = itemAt(points, points.length-1);
      tools.app.act(() => tools.dispatch(position('moveAnnotation', page, {
        annotationId, x: rect[0] + last.x - first.x, y: rect[1] + last.y - first.y,
      })));
    }, { page: target.page, rect });
  }, { disabled: !rect || !writable || !review?.draw });
  const withdraw = tools.command(['撤回遮盖标记', 'Remove redaction mark'], 'trash-2',
    writable ? position('deleteAnnotation', target.page, { annotationId }) : undefined);
  return { text, area, pages, style, preview, move, withdraw, apply };
}

export function showPdfRedactionPreview(app: Workbench, result: Appearance, signal: AbortSignal) {
  const local = (zh: string, en: string) => officeLabel(app, [zh, en]);
  const dialog = element('dialog', 'pdf-scan-preview pdf-redaction-preview');
  const title = local('遮盖外观预览', 'Redaction appearance preview') + ' · ' + result.page;
  dialog.setAttribute('aria-label', title);
  const head = element('header');
  head.append(element('strong', '', title), button(local('关闭预览', 'Close preview'), () => dialog.close(), 'x'));
  const images = element('div', 'pdf-scan-comparison');
  for (const [side, caption] of [
    ['before', local('当前标记', 'Current mark')], ['preview', local('遮盖外观', 'Redaction appearance')],
  ] as const) {
    const item = element('figure');
    const image = element('img');
    image.alt = caption;
    image.dataset.side = side;
    image.src = 'data:image/png;base64,' + result[side];
    item.append(element('figcaption', '', caption), image);
    images.append(item);
  }
  const explanation = element('footer', 'muted', local('当前为预览，原文档内容仍可读取。', 'The document content is still readable during this preview.'));
  dialog.append(head, images, explanation);
  const close = () => dialog.remove();
  dialog.addEventListener('close', () => {
    signal.removeEventListener('abort', close);
    close();
  }, { once: true });
  signal.addEventListener('abort', close, { once: true });
  document.body.append(dialog);
  dialog.showModal();
}

export function showPdfRedactedCopy(app: Workbench, marks: PdfRedactionMark[], selected: Pick<PdfRedactionMark, 'page' | 'annotationId'>,
  source: {name:string;revision:number;filename:string;hasLayers?:boolean}, signal: AbortSignal,
  inspect: (markIds:string[], signal:AbortSignal)=>Promise<Fields[]>,
  download: (markIds: string[], signal:AbortSignal) => Promise<void>,locate?:(mark:PdfRedactionMark)=>void) {
  const local = (zh: string, en: string) => officeLabel(app, [zh,en]);
  const title = local('导出脱敏副本', 'Export redacted copy');
  const dialog = element('dialog', 'pdf-scan-preview pdf-clean-copy pdf-text-redaction');
  dialog.setAttribute('aria-label', title);
  const controller=new AbortController();
  const header = element('header');
  header.append(element('strong', '', title), button(local('关闭', 'Close'), () => {
    controller.abort();
    dialog.close();
  }, 'x'));
  const fields = element('fieldset');
  const operation=AbortSignal.any([signal,controller.signal]);
  fields.append(element('legend', '', local('要应用的标记', 'Marks to apply')));
  const options = marks.map(mark => {
    const label = element('label', 'pdf-clean-copy-option');
    const input = element('input');
    input.type = 'checkbox';
    input.value = mark.id;
    input.checked = mark.page === selected.page && mark.annotationId === selected.annotationId;
    if (mark.rect?.length===4) label.title=mark.rect.map(value=>Number(value.toFixed(2))).join(' / ')+' pt';
    label.append(input, element('span', '', local('第 ' + mark.page + ' 页 · 标记 ' + mark.index, 'Page ' + mark.page + ' · Mark ' + mark.index)));
    fields.append(label);
    return input;
  });
  const content = element('div', 'pdf-clean-copy-options');
  const files=element('dl','pdf-redaction-transfer');
  files.append(element('dt','',local('来源修订','Source revision')),
    element('dd','',source.name+' · '+source.revision),
    element('dt','',local('输出文件','Output file')),
    element('dd','',source.filename));
  content.append(files);
  const scope = source.hasLayers
    ? local('同时检查可见与隐藏图层。无法安全分离的共享对象会阻止导出。附件、元数据和未选批注保留，另可生成清理副本。',
      'Check visible and hidden layers. Unsafe shared content stops export. Attachments, metadata and unselected annotations are retained unless cleaned separately.')
    : local('在副本中移除所选文字和路径，并按图像的实际像素改写命中区域。请先核对标记范围。',
      'Remove selected text and paths, and rewrite affected image regions at their native pixel resolution. Review the marked regions first.');
  content.append(element('p', 'muted', scope));
  if (marks.length) content.append(fields);
  else content.append(element('p', 'muted', local('请先在 PDF 中标记要删除的范围。', 'Mark the regions you want to remove first.')));
  const error = element('p', 'muted');
  error.setAttribute('role', 'status');
  error.hidden = true;
  content.append(error);
  const clearError = () => { error.textContent = ''; error.hidden = true; };
  const footer = element('footer', 'pdf-clean-copy-footer');
  const summary=element('section','pdf-redaction-areas');
  summary.hidden=true;
  summary.setAttribute('aria-live','polite');
  content.append(summary);
  const caption=local('下载脱敏副本','Download redacted copy');
  const review=textButton(local('核对所选范围','Check selected areas'),()=>void run(false),'search');
  const save=textButton(caption,()=>void run(true),'download','primary-button');
  const whole=textButton(local('确认移除完整字形','Remove whole glyphs'),()=>void run(true,true),'download','primary-button');
  let checked:string|undefined;
  const reset=()=>{
    clearError();
    checked=undefined;
    summary.replaceChildren();
    summary.hidden=true;
    whole.hidden=true;
    save.hidden=false;
    review.disabled=save.disabled=!options.some(option=>option.checked);
  };
  function describe(rows:Fields[],ids:string[]){
    const owners=new Map(marks.filter(m=>ids.includes(m.id)).map(m=>[m.id,m]));
    if(!rows.length || !rows.every(r=>owners.has(stringValue(r.id))) ||
       !ids.every(id=>rows.some(r=>r.id===id)))throw new Error(local('所选范围已变更，请重新核对。','Review the changed selection.'));
    const joined=rows.some(row=>numeric(row.wholeGlyphHits)>0);
    summary.replaceChildren();
    if(joined)summary.append(element('p','',local(
      '所选范围触及连字。无法单独移除连字中的一个字符，确认后会移除完整字形并下载副本。',
      'The selection touches a ligature. Its letters cannot be separated. Confirm to remove the entire glyph and download the copy.')));
    for (const r of rows){
      const mark=owners.get(stringValue(r.id));
      if(!mark)continue;
      const group=element('fieldset');
      const label=local('第 '+mark.page+' 页 · 标记 '+mark.index+' · 区域 '+numeric(r.area),
        'Page '+mark.page+' · Mark '+mark.index+' · Area '+numeric(r.area));
      group.append(element('legend','',label));
      const pairs=element('dl','pdf-redaction-transfer');
      const line=(name:string,value:string)=>pairs.append(element('dt','',name),element('dd','',value));
      const numbers=(...keys:string[])=>keys.map(k=>numeric(r[k])).join(' / ');
      line(local('文字字形 / 不可见 / 连字','Glyphs / nonpainting / ligatures'),numbers('glyphHits','invisibleGlyphHits','wholeGlyphHits'));
      line(local('路径 / 图片 / 蒙版','Paths / images / masks'),numbers('pathPaints','imagePaints','imageMasks'));
      line(local('替代图 / 替代文字 / OCR 行','Alternates / text aliases / OCR lines'),numbers('alternateImages','semanticAliases','ocrBlocks'));
      line(local('待移除标记 / 其他批注','Marks to remove / other annotations'),numbers('selectedAnnotations','otherAnnotations'));
      line(local('图层','Layers'),r.hiddenByDefault===true?local('包含默认隐藏内容','Includes hidden content'):
        r.optionalContent===true?local('涉及可选内容','Optional content'):local('无可选内容','No optional content'));
      group.append(pairs);
      summary.append(group);
    }
    summary.hidden=false;
    summary.scrollIntoView({block:'nearest'});
    whole.hidden=!joined;
    save.hidden=joined;
    checked=JSON.stringify(ids);
  }
  async function run(output:boolean,confirm=false) {
    if(operation.aborted || fields.disabled)return;
    const ids=options.filter(option => option.checked).map(option => option.value);
    if(!ids.length)return;
    save.disabled=review.disabled=whole.disabled=fields.disabled=true;
    clearError();
    try {
      if(checked!==JSON.stringify(ids)){
        const rows=await inspect(ids,operation);
        if(operation.aborted || !dialog.open)return;
        describe(rows,ids);
      }
      if(!output || (!whole.hidden && !confirm))return;
      await download(ids,operation);
      if (!operation.aborted) dialog.close();
    } catch (cause) {
      if (operation.aborted) return;
      const message = cause instanceof Error ? cause.message : String(cause);
      const knownMessages = [
        ['cannot be safely removed', '该区域包含无法安全移除的内容，未生成副本。'],
        ['intersects a PDF annotation', '该区域与其他批注相交，未生成副本。'],
        ['intersects a graphic or image', '标记碰到了无法直接处理的图形或图像，请调整范围。'],
        ['Select the complete OCR line', '请选中整行 OCR 文字后再导出。'],
        ['shares its PDF content stream', '所选页面与其他页面共用内容流，无法在该范围内单独脱敏。'],
        ['outside the selected marks', '相同像素在其他位置仍然可见，请同时标记相关区域。'],
        ['whose visibility could not be verified', '无法确认这张共享图像及其透明遮罩的所有放置位置。'],
        ['unsupported pixel encoding', '这个图像的编码、遮罩或替代图像暂时无法改写。'],
      ] as const;
      const translation = knownMessages.find(([part]) => message.includes(part))?.[1];
      error.textContent = translation ? local(translation,message) : message;
      if(message.includes('Select the complete OCR line')){
        const blocked=marks.find(mark=>message.includes('['+mark.id+']'))??marks.find((_,index)=>options[index]?.checked);
        if(blocked){
          error.prepend(local('第 '+blocked.page+' 页 · 标记 '+blocked.index,'Page '+blocked.page+' · Mark '+blocked.index)+' · ');
          if(locate)error.append(button(local('返回问题标记','Return to mark'),()=>{
            dialog.close();locate(blocked);
          },undefined,'pdf-return-to-mark'));
        }
      }
      error.hidden = false;
    } finally {
      fields.disabled=false;
      review.disabled=save.disabled=whole.disabled=!options.some(option=>option.checked);
    }
  }
  reset();
  fields.addEventListener('change',reset);
  footer.append(review,save,whole);
  dialog.append(header, content, footer);
  const close = () => { controller.abort(); dialog.remove() };
  dialog.addEventListener('cancel', () => controller.abort(), { once:true });
  dialog.addEventListener('close', () => { signal.removeEventListener('abort', close); close(); }, { once: true });
  signal.addEventListener('abort', close, { once: true });
  document.body.append(dialog);
  dialog.showModal();
}
