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
import { finite, flag, list, optional, reader, shape, strings, text } from '@mokrew/contracts/response-checks';
import { optionalField, isList, isObject } from '@mokrew/contracts/field-values';
import { hasDocumentEditor } from '@mokrew/workbench/ui/document-modules';
import { pdfPasswordRequiredCode } from '@mokrew/contracts/pdf-protection';
import { requestDocumentPassword } from '@mokrew/document/ui/document-protection';
import { button, element, field, input } from '@mokrew/workbench/ui/elements';
import { numeric, object, records, stringValue, type Fields } from '@mokrew/contracts/field-values';
import { officeLabel } from '@mokrew/workbench/ui/values';
import { openPathPicker } from '@mokrew/workbench/ui/path-picker';
import { pdfPageRange } from '@mokrew/document/ui/page-range';
import type { Workbench } from '@mokrew/growth.web/ui/web';

const isBatchSource = shape({id: text, name: text, path: optional(text), revision: finite, format: text});
const readBatchSource = reader(isBatchSource, 'document.open');
const readBatchPreview = reader(shape({document: isBatchSource, content: isObject}), 'document.preview');
const readPreview = reader(shape({content: isObject}), 'document.preview');
const readLanguages = reader(shape({content: shape({languages: strings, available: flag})}), 'document.preview');
const readOutput = reader(shape({
  version: optional(text), size: optional(finite), path: text, written: optional(list(finite)),
  skipped: optional(list(finite)),
  compression: optional(shape({quality: text, before: finite, after: finite, processed: finite, reduced: finite, skipped: finite})),
}), 'document.save');

type Source = { id:string; name:string; path?:string; revision:number; format:string };
type Decision={lineId:number;text:string;confirmed:boolean};
type Proposal={pageNumber:number;candidateId:string;decisions:Decision[]};
type Compression={quality:string;before:number;after:number;processed:number;reduced:number;skipped:number};
type Plan = { quality?:string; proposals?:Proposal[]; path:string; pages:number[]; format:string; languages?:string[]; replaceVersion?:string; watermark?:Fields };
type Item = {
  container:HTMLLIElement; previous:HTMLButtonElement; next:HTMLButtonElement;
  status:HTMLElement; range:HTMLInputElement; target:HTMLInputElement; strategy:HTMLSelectElement;
  language:HTMLSelectElement; directory:HTMLInputElement; source?:Source; total:number; plan?:Plan; finished?:boolean; failed?:boolean;
  retry:HTMLButtonElement; describe:()=>void; marks?:Fields[];
};

export function pdfOfficeTargets() {
  return ([['Word','docx'],['Excel','xlsx'],['PowerPoint','pptx']] as const).filter(([,format]) => hasDocumentEditor(format));
}

export function pdfRangeCaption(snapshot:Fields, pages:number[]) {
  const labels=new Map(records(snapshot.pageLabels).map(row=>[numeric(row.pageNumber),stringValue(row.label)]));
  return pages.map(n=>{
    const label=labels.get(n);
    return label && label!==String(n) ? n+' · '+label : String(n);
  }).join('，');
}

export function showPdfBatchOutput(app:Workbench, scope:Fields & {workspace?:string}, active:Source, initial:string,
  editor:boolean, lifetime:AbortSignal, mode:'office'|'ocr'|'compress'|'watermark-add'|'watermark-remove') {
  const ocr=mode==='ocr',compress=mode==='compress';
  const removing=mode==='watermark-remove',watermark=removing||mode==='watermark-add';
  const maxPages=ocr||watermark?200:80;
  if(lifetime.aborted)return;
  const t=(zh:string,en:string)=>officeLabel(app,[zh,en]);
  const dialog=element('dialog','pdf-compose-dialog pdf-office-batch');
  const title=compress?t('压缩 PDF','Compress PDF'):removing?t('批量删除水印','Batch remove watermark'):watermark?t('批量添加水印','Batch add watermark')
    :ocr?t('批量识别文字','Batch text recognition'):t('批量转换','Batch conversion');
  dialog.setAttribute('aria-label',title);
  const heading=element('header','pdf-compose-heading');
  heading.append(element('strong','',title),button(t('关闭','Close'),()=>dialog.close(),'x'));
  const controls=element('div','pdf-compose-controls');
  const folder=input(t('输出目录','Output folder'),active.path?.replace(/[^/\\]+$/u,'')??'');
  const format=element('select');
  format.setAttribute('aria-label',t('转换格式','Convert to'));
  if(compress||ocr||watermark)format.append(new Option('PDF','pdf'));
  else for(const [label,value] of pdfOfficeTargets())format.append(new Option(label,value));
  const list=element('ol','pdf-office-batch-files');
  const items:Item[]=[];
  const info=element('span');
  info.setAttribute('role','status');
  const footer=element('footer','pdf-compose-footer');
  const check=button(t('检查输出','Review outputs'),()=>void run(false));
  const start=button(compress?t('生成压缩副本','Save compressed copies'):watermark?t('生成水印副本','Create watermark copies')
    :ocr?t('生成可搜索副本','Create searchable copies'):t('开始转换','Convert'),()=>void run(true));
  const cancel=button(t('停止','Stop'),()=>operation?.abort());
  start.disabled=true;
  cancel.hidden=true;
  footer.append(info,cancel,check,start);
  let operation:AbortController|undefined;
  const close=()=>dialog.close();
  function updateOrder() {
    for (const [index,item] of items.entries()) {
      item.previous.disabled=index===0;
      item.next.disabled=index===items.length-1;
      item.previous.hidden=item.next.hidden=items.length<2;
    }
  }
  function move(item:Item,by:-1|1) {
    const index=items.indexOf(item);
    const neighbour=items[index+by];
    if(operation || index<0 || !neighbour)return;
    items.splice(index,1);
    items.splice(index+by,0,item);
    if(by<0)neighbour.container.before(item.container);
    else neighbour.container.after(item.container);
    // The order determines which file gets the unsuffixed name on conflict.
    clearPlans();
    updateOrder();
    const forward=by<0?item.previous:item.next;
    (forward.disabled?(by<0?item.next:item.previous):forward).focus();
  }
  function clearPlans() {
    start.disabled=true;
    for(const item of items) {
      if(item.plan) item.status.textContent='';
      delete item.plan;
    }
    info.textContent=t('检查输出后再写入文件。','Review output names before writing files.');
  }
  function busy(active:boolean) {
    for(const host of [list,controls])host.inert=active;
    check.disabled=active;
    start.disabled=active || !items.some(item=>item.plan);
    cancel.hidden=!active;
  }
  const errorText=(e:unknown)=>e instanceof Error?e.message:String(e);
  function outputFailure(error:unknown,item:Item) {
    const message=errorText(error);
    if(!/\b(EACCES|EPERM|EROFS)\b|permission denied|read-only file system/iu.test(message))return message;
    const path=item.directory.value.trim()||folder.value.trim();
    return t('无法写入输出目录“'+path+'”。请选择可写目录，或恢复该位置的写入权限后重新检查输出。',
      'Cannot write to “'+path+'”. Select a writable folder or restore write access, then review outputs again.');
  }
  const parity=element('select'),selection=element('select');
  const group=input(t('水印组名','Watermark group'),'watermark'),text=input(t('水印文字','Watermark text'),'保密');
  parity.setAttribute('aria-label',t('应用到','Apply to'));
  parity.append(new Option(t('全部','All'),'all'),new Option(t('奇数页','Odd pages'),'odd'),new Option(t('偶数页','Even pages'),'even'));
  selection.setAttribute('aria-label',t('选择水印组','Watermark group'));
  function updateGroups(){
    const picked=selection.value;
    const names=new Map<string,string>();
    for(const item of items)for(const {groupId,text} of item.marks??[]){
      names.set(JSON.stringify([groupId,text]),String(groupId)+' · '+String(text));
    }
    selection.replaceChildren(...[...names].map(([id,title])=>new Option(title,id)));
    if(!names.size)selection.append(new Option(t('未找到可分离水印','No separate watermark'),''));
    if(names.has(picked))selection.value=picked;
  }
  const selectedPages=(item:Item)=>pdfPageRange(item.range.value,item.total,maxPages)
    .filter(n=>!watermark||parity.value==='all'||n%2===Number(parity.value==='odd'));
  function watermarkChoice(){
    if(!removing)return {action:'add',groupId:group.value.trim(),text:text.value};
    if(!selection.value)throw new Error(t('请先选择可独立删除的水印。','Select a separate watermark.'));
    const selected:unknown=JSON.parse(selection.value);
    if(!isList(selected)||typeof selected[0]!=='string'||typeof selected[1]!=='string')
      throw new Error(t('请先选择可独立删除的水印。','Select a separate watermark.'));
    const [groupId,caption]=selected;
    return {action:'remove',groupId,text:caption};
  }
  function add(path:string, source?:Source) {
    const name=source?.name ?? path.split(/[\\/]/u).at(-1) ?? path;
    const container=element('li'),header=element('div','pdf-office-batch-caption');
    const label=element('strong','',name);
    label.title=path;
    const range=input(t('页码范围','Pages')),target=input(t('输出文件名','Output name'),name.replace(/\.pdf$/iu,''));
    const language=element('select');
    language.setAttribute('aria-label',t('识别语言','Recognition language'));
    language.append(new Option(t('自动检测','Detect automatically'),''));
    const directory=input(t('单独输出目录','Output folder for this file'));
    const strategy=element('select');
    strategy.setAttribute('aria-label',t('遇到重名','On conflict'));
    strategy.append(new Option(t('自动改名','Rename'),'rename'),new Option(t('跳过','Skip'),'skip'));
    if(compress)target.value+=t('-压缩','-compressed');
    else if(ocr)target.value+='-OCR';
    else if(watermark)target.value+=removing?t('-已去水印','-unmarked'):t('-水印','-marked');
    else strategy.append(new Option(t('覆盖指定版本','Replace reviewed version'),'replace'));
    const detail=element('span','pdf-office-batch-pages'),status=element('span','pdf-office-batch-state');
    const remove=button(t('移除','Remove'),()=>{
      items.splice(items.indexOf(item),1);
      container.remove();clearPlans();updateOrder();if(removing)updateGroups();
    },'x');
    const previous=button(t('前移','Move earlier')+' · '+name,()=>move(item,-1),'chevron-up');
    const next=button(t('后移','Move later')+' · '+name,()=>move(item,1),'chevron-down');
    const retry=button(t('重试此文件','Retry file'),()=>void retryItem());
    const item:Item={language,directory,status,range,target,strategy,total:0,retry,describe,container,previous,next};
    retry.hidden=true;
    header.append(label,element('small','',path),retry,previous,next,remove);
    const values=element('div','pdf-office-batch-values');
    if(!compress)values.append(field(t('物理页码','Page numbers'),range));
    values.append(field(t('输出文件名','Output name'),target),
      field(t('遇到重名','On conflict'),strategy));
    if(ocr) {
      values.append(field(t('识别语言','Recognition language'),language),
        field(t('单独输出目录（可留空）','Override folder (optional)'),directory),
        button(t('为此文件选择目录','Choose folder for this file'),()=>{
          openPathPicker(app,{...picker,kind:'directory',title:t('单独输出目录','Output folder for this file'),
            async confirm([path]){directory.value=path;directory.dispatchEvent(new Event('input',{bubbles:true}))}});
        }));
    }
    container.append(header,values,detail,status);list.append(container);
    items.push(item);
    updateOrder();
    let snapshot:Fields={};
    function describe() {
      if(compress){detail.textContent=t('全 '+item.total+' 页','All '+item.total+' pages');return}
      const pages=selectedPages(item);
      detail.textContent=pages.length ? pdfRangeCaption(snapshot,pages)
        : t('请输入有效页码。每份最多选择 '+maxPages+' 页。','Enter valid pages. Choose up to '+maxPages+' pages per file.');
      range.setAttribute('aria-invalid',String(!pages.length));
    }
    const invalidate=()=>{
      item.finished=false;status.textContent='';clearPlans();describe();
    };
    values.addEventListener('input',invalidate);
    values.addEventListener('change',invalidate);
    async function retryItem() {
      if(operation || !dialog.open)return;
      delete item.source;delete item.marks;
      clearPlans();busy(true);
      operation=new AbortController();
      try {await load(operation.signal,true)} finally {operation=undefined;busy(false)}
    }
    async function load(signal:AbortSignal,unlock=false) {
      status.textContent=t('读取中…','Reading…');
      try {
        if(!source && !/\.pdf$/iu.test(path)) throw new Error(t('请选择 PDF 文件。','Choose a PDF.'));
        const open=(password?:string,live=signal)=>app.api('document.open',{...scope,path,editor,password},live).then(readBatchSource);
        const entry=source??await open().catch((error:unknown)=>{
          if(!unlock || !isObject(error) || error.code!==pdfPasswordRequiredCode)throw error;
          return requestDocumentPassword(app,name,pdfPasswordRequiredCode,open,signal);
        });
        if(!entry)throw new Error(t('未解锁。可稍后重试。','Locked. Retry when ready.'));
        if(entry.format!=='pdf') throw new Error(t('请选择 PDF 文件。','Choose a PDF.'));
        const result=readBatchPreview(await app.api('document.preview',{...scope,id:entry.id,page:1},signal));
        snapshot=result.content;
        if(object(snapshot.pdfAccess).copy===false) throw new Error(t('文档不允许复制。','Copying is restricted.'));
        if(removing){
          const {content}=readPreview(await app.api('document.preview',
            {...scope,id:entry.id,revision:result.document.revision,view:'page-watermarks'},signal));
          item.marks=records(content.targets);
          updateGroups();
        }
        if(ocr) {
          const {content}=readLanguages(await app.api('document.preview',
            {...scope,id:entry.id,view:'ocr-languages'},signal));
          if(!content.available)throw new Error(t('本机识别不可用。','Local recognition is unavailable.'));
          const names=new Intl.DisplayNames([app.language],{type:'language'});
          language.length=1;
          for(const id of content.languages)language.append(new Option((names.of(id)??id)+' ('+id+')',id));
        }
        item.total=numeric(snapshot.pageCount);
        if(!item.total) throw new Error(t('未找到可转换的页面。','No pages to convert.'));
        item.source=result.document;item.failed=false;retry.hidden=true;values.hidden=false;
        if(!unlock||!range.value)range.value=source ? initial : item.total<=maxPages?'1–'+item.total:'';
        status.textContent='';
        describe();
      } catch(e) {
        item.failed=true;retry.hidden=false;values.hidden=true;status.textContent=signal.aborted?t('已停止','Stopped'):errorText(e);
      }
    }
    return load;
  }
  async function enqueue(paths:string[], current?:Source) {
    if(operation || lifetime.aborted || !dialog.open)return;
    clearPlans();busy(true);
    operation=new AbortController();
    try {
      for(const path of paths) {
        if(operation.signal.aborted) break;
        await add(path,current)(operation.signal);
      }
    } finally { operation=undefined;busy(false) }
  }
  const picker={...optionalField('workspace', scope.workspace),accept:app.tr('confirm')};
  const quality=element('select');
  quality.setAttribute('aria-label',t('图像质量','Picture quality'));
  quality.append(new Option(t('保真 · 保留原像素','Lossless · keep pixels'),'lossless'),
    new Option(t('降低图像分辨率 · 宽高减半','Reduce resolution · half dimensions'),'half'));
  controls.append(field(t('输出目录','Output folder'),folder),button(t('选择目录','Choose folder'),()=>{
    openPathPicker(app,{...picker,kind:'directory',title:t('选择输出目录','Choose output folder'),
      async confirm([path]){ folder.value=path;clearPlans() }});
  }),compress?field(t('图像质量','Picture quality'),quality):watermark?element('span','muted',t('仅生成新副本，原件不变。','New copies only. Originals are preserved.')):
    ocr?element('span','muted',t('保留原件及原生文字，仅写入新副本。','Keep original files and text. Write new copies only.')):
    field(t('转换格式','Convert to'),format),button(t('添加 PDF','Add PDFs'),()=>{
    openPathPicker(app,{...picker,kind:'file',multiple:true,title:t('添加 PDF','Add PDFs'),
      async confirm(paths){await enqueue(paths)}});
  }));
  if(compress){
    const purpose=element('span','muted pdf-compression-scope');
    controls.append(purpose);
    const explain=()=>{
      purpose.textContent=t('另存整份副本，重写文件结构，保留原生文字、表单和附件。仅处理普通 RGB 图片，蒙版和其他不支持的图片保留。结果可能更大。','Saves a separate, fully rewritten PDF. Text, forms and attachments stay intact. Only supported RGB images are processed. Masks and other images are retained. Output may grow.')+
        (quality.value==='half'?t('降采样不可逆，细节会减少。',' Downsampling permanently loses detail.')
          :t('不降采样，不损失像素。',' No downsampling or pixel loss.'));
    };
    quality.addEventListener('change',()=>{
      for(const item of items){item.finished=false;item.status.textContent=''}
      clearPlans();
      explain();
    });
    explain();
  }
  folder.addEventListener('input',clearPlans);
  folder.addEventListener('change',clearPlans);
  if(watermark){
    if(removing)controls.append(field(t('选择水印组','Watermark group'),selection));
    else controls.append(field(t('水印组名','Watermark group'),group),field(t('水印文字','Watermark text'),text));
    controls.append(field(t('应用到','Apply to'),parity));
    const changed=()=>{
      clearPlans();
      for(const item of items)if(item.source){item.finished=false;item.status.textContent='';item.describe()}
    };
    for(const control of [group,text,parity,selection]){
      control.addEventListener('input',changed);
      control.addEventListener('change',changed);
    }
  }
  format.addEventListener('change',()=>{
    clearPlans();
    for(const item of items) if(item.finished){item.finished=false;item.status.textContent=''}
  });
  function reviewDigits(source:Source,proposal:Proposal,proofs:Fields,signal:AbortSignal) {
    const {decisions:rows,pageNumber:page}=proposal;
    if(!rows.length)return Promise.resolve(true);
    signal.throwIfAborted();
    return new Promise<boolean>(resolve=>{
      const review=element('dialog','pdf-compose-dialog pdf-ocr-review');
      const caption=t('核对金额和编号','Review amounts and numbers');
      review.setAttribute('aria-label',caption);
      const accept=button(t('确认并继续','Confirm and continue'),()=>review.close('confirmed'));
      const skip=button(t('跳过此文件','Skip this file'),()=>review.close());
      const abort=()=>review.close();
      const lines=element('div','pdf-ocr-review-lines');
      const refresh=()=>{accept.disabled=rows.some(decision=>!decision.confirmed || !decision.text.trim())};
      for(const decision of rows) {
        const row=element('div');
        const label=t('第 '+page+' 页','Page '+page);
        const text=input(label,decision.text);
        const verified=element('input');
        verified.type='checkbox';
        const update=()=>{decision.confirmed=verified.checked;refresh()};
        text.oninput=()=>{decision.text=text.value;verified.checked=false;update()};
        verified.onchange=update;
        const image=element('img');
        image.alt=t('原始图像','Original image');
        image.src='data:image/png;base64,'+stringValue(proofs[decision.lineId]);
        row.append(image,field(label,text),field(t('已核对','Checked'),verified));lines.append(row);
      }
      const actions=element('footer','pdf-compose-footer');
      actions.append(skip,accept);
      review.append(element('strong','pdf-compose-heading',caption),element('div','pdf-compose-controls',source.name),lines,actions);
      signal.addEventListener('abort',abort,{once:true});
      review.addEventListener('close',()=>{
        signal.removeEventListener('abort',abort);
        review.remove();
        resolve(review.returnValue==='confirmed' && !accept.disabled && !signal.aborted);
      },{once:true});
      refresh();document.body.append(review);review.showModal();
    });
  }
  async function recognize(item:Item,source:Source,plan:Plan,signal:AbortSignal) {
    const proposals:Proposal[]=[];
    for(const page of plan.pages) {
      item.status.textContent=t('正在识别第 '+page+' 页','Recognizing page '+page);
      const {document,content}=readBatchPreview(await app.api('document.preview',
        {...scope,id:source.id,view:'ocr',page,languages:plan.languages,reviewDigits:true},signal));
      if(document.revision!==source.revision || content.pageNumber!==page || !content.candidateId)
        throw new Error(t('原页已更改，请重新识别。','The page changed. Recognize it again.'));
      const proposal={pageNumber:page,candidateId:stringValue(content.candidateId),
        decisions:records(content.runs).filter(line=>line.sensitive===true).map(line=>({
          lineId:numeric(line.lineId),text:stringValue(line.text),confirmed:false,
        }))};
      if(!await reviewDigits(source,proposal,object(content.proofs),signal))
        throw new Error(t('已跳过，未写入。','Skipped. No file written.'));
      proposals.push(proposal);
    }
    plan.proposals=proposals;
  }
  function save(source:Source,plan:Plan,inspect:boolean,signal:AbortSignal) {
    return app.api('document.save',{
      ...scope,id:source.id,revision:source.revision,copy:compress?'pdf-compress-copy':watermark?'pdf-watermark-copy':ocr?'pdf-ocr-copy':'pdf-office-conversion',...plan,inspect,
      ...(compress||ocr||watermark?{}:plan.format==='xlsx'?{pdfCellMode:'display'}:{pdfLayout:plan.format==='docx'?'flow':'image'}),
    },signal).then(readOutput);
  }
  function report(summary?:Compression,preview=false){
    if(!summary)return '';
    const {quality,before,after,processed,reduced,skipped}=summary;
    return ' · '+(quality==='half'?t('减半','Half resolution'):t('保真','Lossless'))+
      ' · '+before+' B → '+(preview?t('预计 ','Estimated '):'')+after+' B'+
      t(' · 重编码 '+processed+'，降采样 '+reduced+'，跳过 '+skipped,' · Re-encoded '+processed+', reduced '+reduced+', skipped '+skipped);
  }
  async function prepare(item:Item,source:Source,used:Set<string>,signal:AbortSignal) {
    const pages=compress?[]:selectedPages(item);
    if(!compress&&!pages.length) throw new Error(t('页码范围无效。','Invalid page range.'));
    const stem=item.target.value.trim();
    if(!stem || /^\.{1,2}$/u.test(stem) || /[\\/\u0000]/u.test(stem))throw new Error(t('请输入文件名，不含目录。','Enter a file name without a folder.'));
    const dir=(item.directory.value.trim()||folder.value.trim()).replace(/[\\/]+$/u,'');
    for(let n=1;n<=1000;n++) {
      const name=stem+(n===1?'':' ('+n+')')+'.'+format.value;
      const path=dir+'/'+name;
      const plan={path,pages,format:format.value,...(compress?{quality:quality.value}:watermark?{watermark:watermarkChoice()}
        :ocr?{languages:item.language.value?[item.language.value]:[]}:{})};
      const key=path.normalize('NFC').toLowerCase();
      const reserved=used.has(key);
      const review=reserved?undefined:await save(source,plan,true,signal);
      if(watermark&&review&&!review.written?.length){
        item.status.textContent=t('无匹配的独立水印，未写出。','No matching separate watermark. No file written.');
        item.retry.hidden=false;
        return;
      }
      const existing=review?.version;
      if(existing || reserved) {
        if(item.strategy.value==='rename')continue;
        if(item.strategy.value==='skip'){item.status.textContent=t('跳过重名文件 · ','Skip duplicate · ')+name;return}
        if(reserved)throw new Error(t('本批次已有相同目标，请改名。','Duplicate output in this batch. Rename it.'));
      }
      used.add(key);
      item.plan=existing?{...plan,replaceVersion:existing}:plan;
      item.retry.hidden=true;
      item.status.textContent=(existing?t('覆盖 · ','Replace · '):n===1?t('新建 · ','Create · '):t('改名 · ','Rename · '))+path
        +report(review?.compression,true)+(watermark&&review?.written?t(' · 选中页 ',' · Pages ')+review.written.join(', '):'');
      return;
    }
    throw new Error(t('请另选文件名。','Choose a different name.'));
  }
  async function run(write:boolean) {
    if(operation || !dialog.open)return;
    if(!folder.value.trim()&&items.some(item=>!item.directory.value.trim()&&!item.finished)){info.textContent=t('请选择输出目录。','Choose an output folder.');folder.focus();return}
    if(!write)clearPlans();
    operation=new AbortController();busy(true);
    const {signal}=operation;
    const used=new Set<string>();
    let failed=0,completed=0;
    try {
      for(const item of items) {
        if(signal.aborted)break;
        if(!item.source){failed++;continue}
        if(item.finished)continue;
        if(write && !item.plan){if(item.failed)failed++;continue}
        item.failed=false;
        try {
          if(!write) {
            await prepare(item,item.source,used,signal);
          } else if(item.plan) {
            const plan=item.plan;
            delete item.plan;
            item.status.textContent=(watermark?t('正在处理水印 · ','Processing watermark · '):
              ocr?t('正在识别 · ','Recognizing · '):t('正在转换 · ','Converting · '))+plan.path;
            if(ocr)await recognize(item,item.source,plan,signal);
            const result=await save(item.source,plan,false,signal);
            item.status.textContent=t('已保存 · ','Saved · ')+result.path+(result.compression?report(result.compression):' · '+result.size+' B')+
              (result.written?t(' · 写入页 ',' · Pages written ')+result.written.join(', '):'')+
              (result.skipped?.length?t(' · 未匹配页 ',' · No match ')+result.skipped.join(', '):'');
            item.finished=true;
          }
          if(item.plan || item.finished)completed++;
        } catch(e) {
          delete item.plan;item.failed=true;failed++;
          if(watermark)item.retry.hidden=false;
          item.status.textContent=signal.aborted?t('已停止，请检查输出位置。','Stopped. Check the output folder.'):outputFailure(e,item)+
            (watermark?t(' · 未写入页 ',' · Not written ')+selectedPages(item).join(', '):'');
        }
      }
      info.textContent=signal.aborted?t('已停止','Stopped'):
        (write?t('已保存 ','Saved '):ocr?t('待识别 ','Ready '):t('待转换 ','Ready '))+completed+t(' 份，未通过 ',' · Failed ')+failed;
    } finally {operation=undefined;busy(false)}
  }
  dialog.append(heading,controls,list,footer);
  lifetime.addEventListener('abort',close,{once:true});
  dialog.addEventListener('close',()=>{
    operation?.abort();lifetime.removeEventListener('abort',close);dialog.remove();
  },{once:true});
  document.body.append(dialog);dialog.showModal();
  void enqueue([active.path??active.name],active);
}
