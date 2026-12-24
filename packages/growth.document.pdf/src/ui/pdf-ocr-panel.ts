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
import { setOptionalField, isObject } from '@mokrew/contracts/field-values';
import { pdfPageRange } from '@mokrew/document/ui/page-range';
import { button, element, field, input } from '@mokrew/workbench/ui/elements';
import { officeLabel } from '@mokrew/workbench/ui/values';
import type { Workbench } from '@mokrew/growth.web/ui/web';

export type PdfOcrBox = [number, number, number, number];
type Line = { lineId?:number; text: string; rect: PdfOcrBox; confidence: number; review?:{start:number;end:number;basis:string}[];
  confirmed?:boolean;sensitive?:boolean };
type Coverage = { native:number; existing:number; images:number; skippedNative:number; overlap?:number };
export type PdfOcrResult = { candidateId?:string; pageNumber:number; region?:PdfOcrBox; runs:Line[]; coverage?:Coverage };
type Selection = { page:number; total:number; region?:PdfOcrBox; name?:string };
type Services = {
  selectRegion():void;
  selection(): Selection;
  revision(): number;
  languages(signal: AbortSignal): Promise<{ available: boolean; languages: string[] }>;
  recognize(page: number, languages: string[], signal: AbortSignal, region?: PdfOcrBox, preprocess?:Record<string,number|boolean>): Promise<PdfOcrResult>;
  drop(page:number,candidateId:string,lineId:number,revision:number,signal:AbortSignal):Promise<{candidateId?:string;total:number}>;
  locate(page: number, bounds: PdfOcrBox, lowConfidence:boolean, overlaps:PdfOcrBox[]): void;
  clearRegion():void;
  preview(page:PdfOcrResult,revision:number,editable:boolean,signal:AbortSignal):Promise<string>;
  write(pages: PdfOcrResult[], revision: number, editable: boolean, signal: AbortSignal): Promise<void>;
};
type Status = 'queued' | 'reading' | 'done' | 'empty' | 'error' | 'cancelled';
type Result = { page:number; selected?:boolean;status:Status; region?:PdfOcrBox; result?:PdfOcrResult; error?:string; card?:HTMLElement };
const lowConfidence = .75;

export function createPdfOcrPanel(app: Workbench, service: Services) {
  const local = (zh: string, en: string) => officeLabel(app, [zh, en]);
  const root = element('div', 'pdf-ocr-panel');
  const lifetime = new AbortController();
  const language = element('select');
  language.setAttribute('aria-label', local('识别语言', 'Recognition language'));
  language.append(new Option(local('自动检测', 'Detect automatically'), ''));
  const code=input(local('识别语言代码','Recognition language code'));
  const manual=field(code.placeholder,code);
  code.placeholder='en-US';
  manual.hidden=true;
  let languages:string[]=[];
  const range = input(local('页码范围', 'Page range'), String(service.selection().page));
  range.setAttribute('aria-label', local('页码范围', 'Page range'));
  range.placeholder = '1–3, 5';
  const enhancement=element('details','pdf-recognition-input');
  enhancement.append(element('summary','',local('识别增强（保留原图）','Enhance OCR input (keep original)')));
  const turn=element('select');
  turn.setAttribute('aria-label',local('识别方向','OCR orientation'));
  for(const n of [0,90,180,270])turn.append(new Option(n+'°',String(n)));
  const numeric=(label:string,min:number,max:number,step:number,initial:number)=>{
    const control=input(label,String(initial));
    control.type='number';
    control.min=String(min);
    control.max=String(max);
    control.step=String(step);
    control.setAttribute('aria-label',label);
    return control;
  };
  const deskew=numeric(local('纠偏角度','Deskew angle'),-15,15,.1,0);
  const contrast=numeric(local('识别对比度','OCR contrast'),.5,4,.1,1);
  const threshold=numeric(local('二值化阈值','Threshold'),0,254,1,0);
  const denoise=element('input');
  denoise.type='checkbox';
  denoise.setAttribute('aria-label',local('识别降噪','Reduce OCR noise'));
  enhancement.append(field(local('顺时针旋转','Clockwise'),turn),field(local('纠偏角度','Deskew angle'),deskew),
    field(local('对比度','Contrast'),contrast),field(local('二值化（0 关闭）','Threshold (0 disables)'),threshold),
    field(local('降噪','Reduce noise'),denoise),
    element('div','muted',local('使用选区裁边。处理仅用于本次识别，不修改文件中的图片。','Select a region to trim edges. Processing affects recognition only.')));
  const options = element('div', 'pdf-ocr-options');
  const list = element('div', 'pdf-ocr-results');
  const report = element('div', 'muted');
  report.setAttribute('role', 'status');
  const available = element('div', 'muted');
  let ready = false;
  let loading = true;
  let batch: AbortController | undefined;
  let revision = -1;
  let results: Result[] = [];
  let writing = false;
  let removing=false;
  const originalText=new WeakMap<Line,string>();
  let cancelComparison: (()=>void) | undefined;
  const outdated = () => revision>=0 && revision!==service.revision();
  const expiredMessage = local('PDF 已修改，请重新识别。','The PDF changed. Run recognition again.');

  const current = button(local('识别当前页', 'Recognize current page'), () => {
    const { page } = service.selection();
    app.act(() => beginRecognition([page]));
  }, 'file-text');
  const select=button(local('框选识别范围','Draw OCR region'),service.selectRegion,'scan');
  select.append(element('span','',local('框选识别范围','Draw OCR region')));
  const area = button(local('识别选区', 'Recognize region'), () => {
    const { page, region } = service.selection();
    if (region) app.act(() => beginRecognition([page],region));
  }, 'scan');
  const multiple = button(local('识别指定页', 'Recognize page range'), () => {
    const pages = pdfPageRange(range.value, service.selection().total);
    if (!pages.length) { report.textContent = local('请输入有效的页码范围', 'Enter a valid page range'); range.focus(); return }
    app.act(() => beginRecognition(pages));
  }, 'layers');
  const stop = button(local('停止识别', 'Stop recognition'), () => batch?.abort(), 'square');
  const retry=button(local('重试未完成页','Retry unfinished pages'),()=>app.act(()=>recognize(retryable())),'rotate-ccw');
  const save = button(local('写入可搜索文字层', 'Write searchable text layer'), () => app.act(() => write(false)), 'save', 'primary-button');
  const editable = button(local('写为可编辑文字', 'Write editable text'), () => app.act(() => write(true)), 'square-pen');
  current.append(element('span', '', local('当前页', 'Current page')));
  area.append(element('span', '', local('选区', 'Region')));
  multiple.append(element('span', '', local('页范围', 'Page range')));
  stop.append(element('span', '', local('停止', 'Stop')));
  retry.append(element('span','',local('重试未完成页','Retry unfinished pages')));
  save.append(element('span', '', local('写入可搜索文字层', 'Write searchable text layer')));
  editable.append(element('span', '', local('写为可编辑文字', 'Write editable text')));
  options.append(select,current,area,multiple,stop,retry);
  const outputs = element('div', 'pdf-ocr-options');
  const compare=button(local('预览两种写入效果','Preview output modes'),()=>compareResults());
  outputs.append(compare,save, editable);
  const writeHelp=element('p','muted',local('本机识别结果可在下方更正。可搜索层保持原图，可编辑文字将覆盖对应图像区域。',
    'Correct the local results below. The searchable layer retains the image. Editable text covers the recognized areas.'));
  root.append(field(local('识别语言', 'Recognition language'), language), manual,field(local('页码范围', 'Page range'), range),
    enhancement, options, available, report, writeHelp,outputs, list);
  language.addEventListener('change',()=>{
    manual.hidden=language.value!=='manual';
    available.textContent='';
    if(!manual.hidden)code.focus();
  });
  range.addEventListener('keydown', event => { if (event.key === 'Enter' && !event.isComposing) multiple.click() });

  const retryable=()=>results.filter(item=>['error','cancelled','empty'].includes(item.status));
  function update() {
    const busy = Boolean(batch) || writing || removing;
    current.disabled = !ready || busy;
    multiple.disabled = current.disabled;
    select.disabled=current.disabled;
    area.disabled = current.disabled || !service.selection().region;
    language.disabled = !ready || busy;
    for(const control of [code,turn,deskew,contrast,threshold,denoise])control.disabled=language.disabled;
    range.disabled = !ready || busy;
    stop.hidden = !batch;
    retry.hidden=!retryable().length;
    const stale = !writing && outdated();
    if (stale) {
      batch?.abort();
      cancelComparison?.();
      service.clearRegion();
      report.textContent=expiredMessage;
    }
    list.inert=stale || writing || removing;
    retry.disabled=busy || stale;
    const lines=results.flatMap(result=>result.selected===false?[]:result.result?.runs??[]).filter(line=>line.text.trim());
    compare.disabled=editable.disabled = save.disabled = busy || stale || !lines.length || lines.some(line=>line.sensitive&&!line.confirmed);
  }

  async function removeLine(result:Result,line:Line) {
    const page=result.result;
    if (removing || batch || writing || outdated() || !page?.candidateId || line.lineId===undefined) return;
    const index=page.runs.indexOf(line);
    if(index<0)return;
    removing=true;
    update();
    try {
      const next=await service.drop(result.page,page.candidateId,line.lineId,revision,lifetime.signal);
      if(lifetime.signal.aborted || outdated() || result.result!==page)return;
      page.runs.splice(index,1);
      service.clearRegion();
      setOptionalField(page, 'candidateId', next.candidateId);
      if(!next.total)result.status='empty';
      show(result);
    } finally {
      removing=false;
      update();
    }
    const lines=result.card?.querySelectorAll('textarea');
    if(lines?.length)lines[Math.min(lines.length-1,index)]?.focus();
    else current.focus();
  }

  function show(result: Result) {
    const messages: Record<Status, [string, string]> = {
      queued: ['等待识别', 'Queued'], reading: ['识别中', 'Recognizing'], done: ['已识别', 'Recognized'],
      empty: ['没有新增识别文字', 'No new text recognized'], error: ['识别失败', 'Failed'], cancelled: ['已停止', 'Stopped'],
    };
    const card = element('section', 'pdf-ocr-page');
    card.dataset.ocrPage = String(result.page);
    card.dataset.ocrStatus = result.status;
    card.append(element('div', 'pdf-ocr-page-status',
      local('第 ' + result.page + ' 页', 'Page ' + result.page) + ' · ' + local(...messages[result.status])));
    if (result.result?.coverage) {
      const {native,images,existing,skippedNative,overlap}=result.result.coverage;
      const source=[...(native ? [local('原生文字','Native text')] : []),...(images ? [local('扫描图像','Page images')] : []),
        ...(existing ? [local('已有识别层','Existing recognition layer')] : [])];
      if (skippedNative) source.push(local('已略过原生文字重叠 ','Skipped existing native text ')+skippedNative);
      if (source.length) card.append(element('div','pdf-ocr-page-source muted',source.join(' · ')));
      if(overlap) {
        const message=element('p','pdf-ocr-overlap',local(
          overlap+' 行与已有识别文字重叠。重新写入可搜索层会替换范围内的旧识别层，请先核对校正内容。',
          overlap+' lines overlap existing OCR text. A new search layer replaces the old one in this area. Check prior corrections before writing.'));
        message.setAttribute('role','status');
        card.append(message);
      }
    }
    if (result.error) card.append(element('p', 'muted', result.error));
    if (result.result?.runs.length) {
      const include=element('input');
      include.type='checkbox';
      include.checked=result.selected!==false;
      const selected=local('写入第 '+result.page+' 页','Include page '+result.page);
      include.setAttribute('aria-label',selected);
      include.addEventListener('change',()=>{result.selected=include.checked;update()});
      const label=element('label','pdf-ocr-include');
      label.append(include,element('span','',selected));
      card.append(label);
      const snippets = element('div', 'pdf-ocr-lines');
      for (const [index, line] of result.result.runs.entries()) {
        const wrapper = element('label', 'pdf-ocr-line');
        const confidence = Math.round(line.confidence * 100) + '%';
        if (line.confidence < lowConfidence) wrapper.dataset.lowConfidence = 'true';
        wrapper.append(element('span', 'muted', line.confidence < lowConfidence ? local('低置信度 ', 'Low confidence ') + confidence : confidence));
        const edit = element('textarea');
        edit.rows = 2;
        edit.value = line.text;
        edit.setAttribute('aria-label', local('识别行 ', 'Recognized line ') + (index + 1));
        edit.dataset.ocrLine = String(index + 1);
        const locate = () => {
          if (outdated()) return;
          const [x0,y0,x1,y1]=line.rect;
          const overlaps=(result.result?.runs??[]).filter(other=>{
            const [left,bottom,right,top]=other.rect;
            return other!==line && x0<right && x1>left && y0<top && y1>bottom;
          }).map(other=>other.rect);
          service.locate(result.page,line.rect,line.confidence<lowConfidence,overlaps);
        };
        edit.addEventListener('focus', locate);
        edit.addEventListener('pointerdown', locate);
        if(line.review?.length) {
          const ranges=line.review.slice(0,24).map(r=>'「'+line.text.slice(r.start,r.end)+'」').join('');
          wrapper.append(element('span','muted',local('建议核对 ','Check ')+ranges));
        }
        if(!originalText.has(line))originalText.set(line,line.text);
        const original=originalText.get(line);
        if(line.sensitive){
          const check=element('input');
          check.type='checkbox';
          check.checked=Boolean(line.confirmed);
          const title=local('已核对金额或编号','Amount or identifier checked');
          check.setAttribute('aria-label',title);
          check.addEventListener('change',()=>{line.confirmed=check.checked;update()});
          const label=element('label','pdf-ocr-include');
          label.append(check,element('span','',title));
          snippets.append(label);
          edit.addEventListener('input',()=>{check.checked=line.confirmed=edit.value.trim()!==original});
        }
        edit.addEventListener('input', () => { line.text = edit.value; update() });
        wrapper.append(edit);
        snippets.append(wrapper);
        if(result.result.candidateId && line.lineId!==undefined){
          const title=local('移除第 '+(index+1)+' 条识别候选','Remove recognized line '+(index+1));
          const drop=button(title,()=>app.act(()=>removeLine(result,line)),'x');
          drop.dataset.ocrDrop=String(line.lineId);
          drop.append(element('span','',local('移除此行','Remove line')));
          const controls=element('div','pdf-ocr-options');
          controls.append(drop);
          snippets.append(controls);
        }
      }
      card.append(snippets);
    }
    if (result.card?.parentElement === list) result.card.replaceWith(card);
    else list.append(card);
    result.card = card;
  }

  function resolvedLanguages() {
    if (language.value!=='manual')return language.value ? [language.value] : [];
    const typed=code.value.trim();
    const match=languages.find(id=>id.toLowerCase()===typed.toLowerCase());
    if (match) { available.textContent='';return [match] }
    available.textContent=typed
      ? local('本机识别服务没有提供语言“'+typed+'”。请在上方“识别语言”中改选本机支持的语言，或使用自动检测。',
        'The local recognizer does not offer “'+typed+'”. Choose a supported recognition language above or use automatic detection.')
      : local('请填写上方列表中的语言代码，例如 en-US。','Enter a language code from the list above, for example en-US.');
    code.focus();
    return undefined;
  }
  async function beginRecognition(pages:number[],region?:PdfOcrBox) {
    if (batch || writing || !ready || !resolvedLanguages()) return;
    revision=service.revision();
    service.clearRegion();
    results=pages.map(page=>({page,status:'queued',...(region !== undefined && { region })}));
    list.replaceChildren();
    await recognize(results);
  }

  async function recognize(targets:Result[]) {
    if (batch || writing || !ready || !targets.length || revision!==service.revision()) return;
    const capturedLanguages=resolvedLanguages();
    if(!capturedLanguages)return;
    if([deskew,contrast,threshold].some(control=>!control.value || !control.checkValidity())){
      enhancement.open=true;
      report.textContent=local('请检查纠偏角度、对比度和二值化范围。','Check deskew angle, contrast and threshold.');
      return;
    }
    const preprocess={turn:Number(turn.value),deskew:Number(deskew.value),threshold:Number(threshold.value),
      contrast:Number(contrast.value),denoise:denoise.checked};
    const controller = new AbortController();
    batch = controller;
    const owner=service.selection().name;
    const progress=()=>{
      const count=results.filter(result=>result.status==='done' || result.status==='empty').length;
      report.textContent=[owner,local('已处理 ','Processed ')+count+' / '+results.length].filter(Boolean).join(' · ');
    };
    for (const result of targets) {
      result.status='queued';
      delete result.error;
      show(result);
    }
    progress();
    update();
    const signal = AbortSignal.any([controller.signal, lifetime.signal]);
    try {
      for (const result of targets) {
        if (signal.aborted) { result.status = 'cancelled'; show(result); continue }
        result.status = 'reading';
        show(result);
        try {
          if (revision !== service.revision()) throw new Error(local('PDF 已修改，请重新识别', 'The PDF changed. Run recognition again.'));
          const recognized = await service.recognize(result.page,capturedLanguages,signal,result.region,preprocess);
          signal.throwIfAborted();
          if (revision !== service.revision()) throw new Error(local('PDF 已修改，请重新识别', 'The PDF changed. Run recognition again.'));
          result.result = recognized;
          result.status = recognized.runs.length ? 'done' : 'empty';
        } catch (error) {
          result.status = signal.aborted ? 'cancelled' : 'error';
          if (result.status === 'error') result.error = error instanceof Error ? error.message : String(error);
        }
        show(result);
        progress();
      }
    } finally { batch = undefined; update() }
  }

  function proposedPages(){
    const pages = results.flatMap(result => {
      const saved = result.result;
      if (!saved || result.selected===false) return [];
      const runs = saved.runs.flatMap(line => line.text.trim()
        ? [{ ...line, text: line.text.trim().replace(/[\r\n\t]+/gu, ' ') }] : []);
      return runs.length ? [{ ...saved, runs }] : [];
    });
    return pages;
  }
  function compareResults(){
    const pages=proposedPages();
    if(!pages.length || outdated() || cancelComparison)return;
    const dialog=element('dialog','pdf-scan-preview pdf-ocr-compare');
    const paper=element('img'),description=element('p','muted'),feedback=element('div');
    feedback.setAttribute('role','status');
    const page=element('select');
    page.setAttribute('aria-label',local('识别结果页','Recognized page'));
    for(const item of pages)page.append(new Option(local('第 '+item.pageNumber+' 页','Page '+item.pageNumber),String(item.pageNumber)));
    let active:AbortController|undefined,editableMode=false;
    const layer=button(local('可搜索层','Searchable layer'),()=>show(false));
    const content=button(local('可见正文','Visible text'),()=>show(true));
    const revise=button(local('返回更正','Return to corrections'),()=>dialog.close());
    function show(editable:boolean){
      active?.abort();active=new AbortController();
      editableMode=editable;
      const signal=AbortSignal.any([lifetime.signal,active.signal]);
      const item=pages[page.selectedIndex], selected=page.selectedOptions[0];
      if(!item||!selected)return;
      layer.setAttribute('aria-pressed',String(!editable));content.setAttribute('aria-pressed',String(editable));
      description.textContent=selected.text+' · '+(editable
        ?local('覆盖图像中的识别区域，正文可再编辑。','Covers the recognized image areas with editable text.')
        :local('保留原图，添加可搜索、可复制的隐藏文字，不改纸面外观。','Preserve the image. Add searchable, selectable hidden text.'));
      paper.hidden=true;feedback.textContent=local('正在渲染预览','Rendering preview');
      void service.preview(item,revision,editable,signal).then(image=>{
        if(signal.aborted || !dialog.open)return;
        if(outdated()){update();return}
        paper.src='data:image/png;base64,'+image;paper.hidden=false;feedback.textContent='';
      }).catch((error:unknown)=>{if(!signal.aborted)feedback.textContent=String(isObject(error)?error.message??error:error)});
    }
    page.addEventListener('change',()=>show(editableMode));
    const header=element('header');header.append(page,layer,content,revise);
    dialog.append(header,description,feedback,paper);
    const stop=()=>{active?.abort();dialog.close()};
    cancelComparison=stop;
    lifetime.signal.addEventListener('abort',stop,{once:true});
    dialog.addEventListener('cancel',()=>active?.abort(),{once:true});
    dialog.addEventListener('close',()=>{active?.abort();dialog.remove();lifetime.signal.removeEventListener('abort',stop);
      cancelComparison=undefined;
      if(!lifetime.signal.aborted && !outdated())results.find(r=>r.page===Number(page.value))?.card?.querySelector('textarea')?.focus();
    },{once:true});
    document.body.append(dialog);dialog.showModal();show(false);
  }
  async function write(asEditable:boolean){
    const pages=proposedPages();
    if (!pages.length || writing || outdated()) return;
    writing = true;
    update();
    try {
      await service.write(pages, revision, asEditable, lifetime.signal);
      service.clearRegion();
      revision = service.revision();
      report.textContent = asEditable ? local('已写入可编辑文字', 'Editable text written')
        : local('已写入可搜索文字层', 'Searchable text layer written');
    } finally { writing = false; update() }
  }

  update();
  void service.languages(lifetime.signal).then(result => {
    if (lifetime.signal.aborted) return;
    loading = false;
    ready = result.available;
    languages=result.languages;
    const names = new Intl.DisplayNames([app.language], { type: 'language', fallback: 'code' });
    for (const item of result.languages) language.append(new Option((names.of(item) ?? item) + ' (' + item + ')', item));
    if(ready)language.append(new Option(local('按语言代码选择…','Choose by language code…'),'manual'));
    available.textContent = ready ? '' : local('本机识别服务未启用。请检查系统文字识别支持，恢复后重新打开扫描识别。',
      'Local recognition is unavailable. Check system recognition support, then reopen Scan recognition.');
    update();
  }).catch((error: unknown) => {
    if (lifetime.signal.aborted) return;
    loading = false;
    available.textContent = error instanceof Error ? error.message : String(error);
    update();
  });
  available.textContent = loading ? local('正在读取识别语言', 'Loading recognition languages') : '';
  return { root, update,selectRegion:service.selectRegion, stop:()=>batch?.abort(), dispose: () => lifetime.abort() };
}

export function showPdfRegionText(app:Workbench,page:number,lifetime:AbortSignal,clear:()=>void,
  extract:(signal:AbortSignal)=>Promise<{text:string;nativeCount:number;imageCount:number;recognized:{text:string;confidence:number}[]}>,
  current:(signal:AbortSignal)=>Promise<boolean>) {
  if(lifetime.aborted){clear();return}
  const t=(zh:string,en:string)=>officeLabel(app,[zh,en]);
  const panel=element('dialog','pdf-compose-dialog pdf-region-text');
  const title=t('区域取字','Extract region text');
  panel.setAttribute('aria-label',title);
  const heading=element('header','pdf-compose-heading');
  heading.append(element('strong','',title+' · '+page),button(t('关闭','Close'),()=>panel.close(),'x'));
  const field=element('textarea');
  field.setAttribute('aria-label',t('选区文字','Selected text'));
  field.disabled=true;
  const state=element('p','muted',t('正在读取选区…','Reading selection…'));
  state.setAttribute('role','status');
  const controls=element('footer','pdf-compose-footer');
  const note=element('span','',t('更正仅用于复制，不写入文档。','Corrections are for copying only.'));
  const request=new AbortController();
  const {signal}=request;
  const close=()=>panel.close();
  const copy=button(t('复制文字','Copy text'),()=>app.act(async()=>{
    if(!await current(signal)) {
      state.textContent=t('文档已修改，请重新选取。','The document changed. Select the area again.');
      copy.disabled=field.disabled=true;
      return;
    }
    signal.throwIfAborted();
    await navigator.clipboard.writeText(field.value);
    state.textContent=t('已复制选区文字。','Text copied.');
  }));
  copy.disabled=true;
  field.addEventListener('input',()=>{copy.disabled=!field.value.trim()});
  controls.append(note,copy);
  const report=element('div','pdf-region-summary');
  report.append(state);
  panel.append(heading,report,field,controls);
  lifetime.addEventListener('abort',close,{once:true});
  panel.addEventListener('close',()=>{
    request.abort();lifetime.removeEventListener('abort',close);
    field.value='';clear();panel.remove();
  },{once:true});
  document.body.append(panel);panel.showModal();
  void extract(signal).then(result=>{
    if(signal.aborted)return;
    field.value=result.text;
    if(!result.text.trim()){
      state.textContent=t('选区内未找到文字。','No text found in this region.');return;
    }
    state.textContent=t('原生文字 '+result.nativeCount+' 段 · 图像识别 '+result.imageCount+' 段',
      'Native text '+result.nativeCount+' · From images '+result.imageCount);
    const uncertain=result.recognized.filter(item=>item.confidence<lowConfidence);
    if(uncertain.length){
      const note=element('div','pdf-ocr-line');
      note.dataset.lowConfidence='true';
      note.setAttribute('role','note');
      note.append(element('strong','',t('低置信度，请核对原图','Low confidence. Check against the original.')));
      for(const item of uncertain)
        note.append(element('div','',Math.round(item.confidence*100)+'% · '+item.text));
      report.append(note);
    }
    field.disabled=copy.disabled=false;
    field.focus();
  }).catch((e: unknown) =>{if(!signal.aborted)state.textContent=e instanceof Error?e.message:String(e)});
}
