import { pdfPasswordRequiredCode } from '@mokrew/contracts/pdf-protection';
import { requestDocumentPassword } from '@mokrew/document/ui/document-protection';
import { button, element, field, input } from '@mokrew/workbench/ui/elements';
import { numeric, object, records, stringValue, type Fields } from '@mokrew/contracts/field-values';
import { officeLabel } from '@mokrew/workbench/ui/values';
import { openPathPicker } from '@mokrew/workbench/ui/path-picker';
import { pdfPageRange } from '@mokrew/document/ui/page-range';
import type { Workbench } from '@mokrew/growth.web/ui/web';

type Source = { id:string; name:string; path?:string; revision:number; format:string };
type Decision={lineId:number;text:string;confirmed:boolean};
type Proposal={pageNumber:number;candidateId:string;decisions:Decision[]};
type Plan = { proposals?:Proposal[]; path:string; pages:number[]; format:string; languages?:string[]; replaceVersion?:string };
type Item = {
  status:HTMLElement; range:HTMLInputElement; target:HTMLInputElement; strategy:HTMLSelectElement;
  language:HTMLSelectElement; directory:HTMLInputElement; source?:Source; total:number; plan?:Plan; finished?:boolean; failed?:boolean;
};

export function pdfRangeCaption(snapshot:Fields, pages:number[]) {
  const labels=new Map(records(snapshot.pageLabels).map(row=>[numeric(row.pageNumber),stringValue(row.label)]));
  return pages.map(n=>{
    const label=labels.get(n);
    return label && label!==String(n) ? n+' · '+label : String(n);
  }).join('，');
}

export function showPdfBatchOutput(app:Workbench, scope:Fields & {workspace?:string}, active:Source, initial:string,
  editor:boolean, lifetime:AbortSignal, mode:'office'|'ocr') {
  const ocr=mode==='ocr';
  const maxPages=ocr?200:80;
  if(lifetime.aborted)return;
  const t=(zh:string,en:string)=>officeLabel(app,[zh,en]);
  const dialog=element('dialog','pdf-compose-dialog pdf-office-batch');
  const title=ocr?t('批量识别文字','Batch text recognition'):t('批量转换','Batch conversion');
  dialog.setAttribute('aria-label',title);
  const heading=element('header','pdf-compose-heading');
  heading.append(element('strong','',title),button(t('关闭','Close'),()=>dialog.close(),'x'));
  const controls=element('div','pdf-compose-controls');
  const folder=input(t('输出目录','Output folder'),active.path?.replace(/[^/\\]+$/u,'')??'');
  const format=element('select');
  format.setAttribute('aria-label',t('转换格式','Convert to'));
  if(ocr)format.append(new Option('PDF','pdf'));
  else for(const [label,value] of [['Word','docx'],['Excel','xlsx'],['PowerPoint','pptx']] as const)format.append(new Option(label,value));
  const list=element('ol','pdf-office-batch-files');
  const items:Item[]=[];
  const info=element('span');
  info.setAttribute('role','status');
  const footer=element('footer','pdf-compose-footer');
  const check=button(t('检查输出','Review outputs'),()=>void run(false));
  const start=button(ocr?t('生成可搜索副本','Create searchable copies'):t('开始转换','Convert'),()=>void run(true));
  const cancel=button(t('停止','Stop'),()=>operation?.abort());
  start.disabled=true;
  cancel.hidden=true;
  footer.append(info,cancel,check,start);
  let operation:AbortController|undefined;
  const close=()=>dialog.close();
  function clearPlans() {
    start.disabled=true;
    for(const item of items) {
      if(item.plan) item.status.textContent='';
      item.plan=undefined;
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
    if(ocr)target.value+='-OCR';
    else strategy.append(new Option(t('覆盖指定版本','Replace reviewed version'),'replace'));
    const detail=element('span','pdf-office-batch-pages'),status=element('span','pdf-office-batch-state');
    const item:Item={language,directory,status,range,target,strategy,total:0};
    const remove=button(t('移除','Remove'),()=>{
      items.splice(items.indexOf(item),1);
      container.remove();clearPlans();
    },'x');
    const retry=button(t('重试此文件','Retry file'),()=>void retryItem());
    retry.hidden=true;
    header.append(label,element('small','',path),retry,remove);
    const values=element('div','pdf-office-batch-values');
    values.append(field(t('物理页码','Page numbers'),range),field(t('输出文件名','Output name'),target),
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
    let snapshot:Fields={};
    function describe() {
      const pages=pdfPageRange(range.value,item.total,maxPages);
      detail.textContent=pages.length ? pdfRangeCaption(snapshot,pages)
        : t('请输入有效页码。每份最多选择 '+maxPages+' 页。','Enter valid pages. Choose up to '+maxPages+' pages per file.');
      range.setAttribute('aria-invalid',String(!pages.length));
    }
    values.addEventListener('input',()=>{
      item.finished=false;status.textContent='';clearPlans();describe();
    });
    async function retryItem() {
      if(operation || !dialog.open)return;
      clearPlans();busy(true);
      operation=new AbortController();
      try {await load(operation.signal,true)} finally {operation=undefined;busy(false)}
    }
    async function load(signal:AbortSignal,unlock=false) {
      status.textContent=t('读取中…','Reading…');
      try {
        if(!source && !/\.pdf$/iu.test(path)) throw new Error(t('请选择 PDF 文件。','Choose a PDF.'));
        const open=(password?:string,live=signal)=>app.api<Source>('document.open',{...scope,path,editor,password},live);
        const entry=source??await open().catch(error=>{
          if(!unlock || error?.code!==pdfPasswordRequiredCode)throw error;
          return requestDocumentPassword(app,name,pdfPasswordRequiredCode,open,signal);
        });
        if(!entry)throw new Error(t('未解锁。可稍后重试。','Locked. Retry when ready.'));
        if(entry.format!=='pdf') throw new Error(t('请选择 PDF 文件。','Choose a PDF.'));
        const result=await app.api<{document:Source;content:Fields}>('document.preview',{...scope,id:entry.id,page:1},signal);
        snapshot=result.content;
        if(object(snapshot.pdfAccess).copy===false) throw new Error(t('文档不允许复制。','Copying is restricted.'));
        if(ocr) {
          const {content}=await app.api<{content:{languages:string[];available:boolean}}>('document.preview',
            {...scope,id:entry.id,view:'ocr-languages'},signal);
          if(!content.available)throw new Error(t('本机识别不可用。','Local recognition is unavailable.'));
          const names=new Intl.DisplayNames([app.language],{type:'language'});
          language.length=1;
          for(const id of content.languages)language.append(new Option((names.of(id)??id)+' ('+id+')',id));
        }
        item.total=numeric(snapshot.pageCount);
        if(!item.total) throw new Error(t('未找到可转换的页面。','No pages to convert.'));
        item.source=result.document;item.failed=false;retry.hidden=true;values.hidden=false;
        range.value=source ? initial : item.total<=maxPages?'1–'+item.total:'';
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
  const picker={workspace:scope.workspace,accept:app.tr('confirm')};
  controls.append(field(t('输出目录','Output folder'),folder),button(t('选择目录','Choose folder'),()=>{
    openPathPicker(app,{...picker,kind:'directory',title:t('选择输出目录','Choose output folder'),
      async confirm([path]){ folder.value=path;clearPlans() }});
  }),ocr?element('span','muted',t('保留原件及原生文字，仅写入新副本。','Keep original files and text. Write new copies only.')):
    field(t('转换格式','Convert to'),format),button(t('添加 PDF','Add PDFs'),()=>{
    openPathPicker(app,{...picker,kind:'file',multiple:true,title:t('添加 PDF','Add PDFs'),
      async confirm(paths){await enqueue(paths)}});
  }));
  folder.addEventListener('input',clearPlans);
  folder.addEventListener('change',clearPlans);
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
      const {document,content}=await app.api<{document:Source;content:Fields}>('document.preview',
        {...scope,id:source.id,view:'ocr',page,languages:plan.languages,reviewDigits:true},signal);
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
    return app.api<{version?:string;size?:number;path:string;written?:number[]}>('document.save',{
      ...scope,id:source.id,revision:source.revision,copy:ocr?'pdf-ocr-copy':'pdf-office-conversion',...plan,inspect,
      ...(ocr?{}:plan.format==='xlsx'?{pdfCellMode:'display'}:{pdfLayout:plan.format==='docx'?'flow':'image'}),
    },signal);
  }
  async function prepare(item:Item,source:Source,used:Set<string>,signal:AbortSignal) {
    const pages=pdfPageRange(item.range.value,item.total,maxPages);
    if(!pages.length) throw new Error(t('页码范围无效。','Invalid page range.'));
    const stem=item.target.value.trim();
    if(!stem || /^\.{1,2}$/u.test(stem) || /[\\/\u0000]/u.test(stem))throw new Error(t('请输入文件名，不含目录。','Enter a file name without a folder.'));
    const dir=(item.directory.value.trim()||folder.value.trim()).replace(/[\\/]+$/u,'');
    for(let n=1;n<=1000;n++) {
      const name=stem+(n===1?'':' ('+n+')')+'.'+format.value;
      const path=dir+'/'+name;
      const plan={path,pages,format:format.value,...(ocr?{languages:item.language.value?[item.language.value]:[]}:{})};
      const key=path.normalize('NFC').toLowerCase();
      const reserved=used.has(key);
      const existing=reserved?undefined:(await save(source,plan,true,signal)).version;
      if(existing || reserved) {
        if(item.strategy.value==='rename')continue;
        if(item.strategy.value==='skip'){item.status.textContent=t('跳过重名文件 · ','Skip duplicate · ')+name;return}
        if(reserved)throw new Error(t('本批次已有相同目标，请改名。','Duplicate output in this batch. Rename it.'));
      }
      used.add(key);
      item.plan=existing?{...plan,replaceVersion:existing}:plan;
      item.status.textContent=(existing?t('覆盖 · ','Replace · '):n===1?t('新建 · ','Create · '):t('改名 · ','Rename · '))+path;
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
            item.plan=undefined;
            item.status.textContent=(ocr?t('正在识别 · ','Recognizing · '):t('正在转换 · ','Converting · '))+plan.path;
            if(ocr)await recognize(item,item.source,plan,signal);
            const result=await save(item.source,plan,false,signal);
            item.status.textContent=t('已保存 · ','Saved · ')+result.path+' · '+result.size+' B'+
              (result.written?t(' · 写入页 ',' · Pages written ')+result.written.join(', '):'');
            item.finished=true;
          }
          if(item.plan || item.finished)completed++;
        } catch(e) {
          item.plan=undefined;item.failed=true;failed++;
          item.status.textContent=signal.aborted?t('已停止，请检查输出位置。','Stopped. Check the output folder.'):errorText(e);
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
