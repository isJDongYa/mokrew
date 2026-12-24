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
import { button, element, field, input, textButton } from '@mokrew/workbench/ui/elements';
import type { WordPrintPaper } from './word-print-layout.js';
import type { PrintedPage, WordPdfProperties } from '@mokrew/contracts/document-engine';
import { stringValue, type Fields } from '@mokrew/contracts/field-values';

export type WordPdfSource={core:Fields;styles:Fields[];blocks:Fields[];bookmarks:Fields[]};
type Localize=(zh:string,en:string)=>string;
type Job='idle'|'running'|'cancelled'|'failed'|'complete';

export function wordPdfQuality(title:Localize){
  const quality=element('select');quality.setAttribute('aria-label',title('图片质量','Image quality'));
  quality.add(new Option(title('高清品质','High quality'),'high'));
  quality.add(new Option(title('标准品质','Standard quality'),'standard'));
  quality.add(new Option(title('低品质','Low quality'),'low'));quality.value='standard';
  return quality;
}

export function validWordPdfName(name:string) {
  return !!name&&name.length<=200&&!/[\u0000-\u001F\u007f\\/:*?"<>|]/u.test(name)&&!/[. ]$/u.test(name);
}

export function wordPdfControls(title:Localize,source:string,scope:HTMLSelectElement,range:HTMLInputElement,
  panel:HTMLElement,submit:HTMLButtonElement,comments:HTMLInputElement,revisions:HTMLInputElement,
  refresh:()=>void,cancelJob:()=>void,document?:WordPdfSource,folder?:()=>void,protection?:HTMLElement){
  const root=element('div','word-pdf-options');
  const filename=input(title('输出文件名','Output file name'),source.replace(/\.[^.]+$/u,''));
  filename.dataset.wordPdfName='';
  const change=button(title('更名','Rename'),()=>{filename.focus();filename.select()},'pencil');
  const heading=element('div','word-pdf-name');
  heading.append(filename,element('span','','.pdf'),change);
  const sourceLine=element('div','word-pdf-source',source);
  sourceLine.title=source;
  const entry=element('div','word-pdf-entry');
  const empty=element('div','word-pdf-empty',title('没有待输出的文件','No file to export'));
  const add=textButton(title('添加当前文件','Add current file'),()=>queue(true),'plus');
  const remove=button(title('移除文件','Remove file'),()=>queue(false),'x');
  const reload=button(title('刷新预览','Refresh preview'),()=>{report('idle');refresh()},'refresh-cw');
  entry.append(sourceLine,reload,remove);
  empty.hidden=true;empty.append(add);
  const start=input(title('起始页','First page'),'1','number');
  const end=input(title('结束页','Last page'),'1','number');
  start.dataset.wordPdfFrom='';end.dataset.wordPdfTo='';
  for(const n of [start,end]){n.min='1';n.step='1';n.required=true}
  const limits=element('div','word-pdf-interval');
  limits.append(start,element('span','','–'),end);
  scope.add(new Option(title('页数区间','Page interval'),'between'),1);
  scope.setAttribute('aria-label',title('输出范围','Export range'));
  if(!Array.from(scope.options).some(o=>o.value==='selection')){
    const none=new Option(title('所选内容','Selection'),'selection');none.disabled=true;scope.add(none);
  }
  const normal=input(title('普通 PDF','Standard PDF'),'normal','radio');
  const scan=input(title('扫描型 PDF','Scanned PDF'),'scan','radio');
  normal.name=scan.name='pdf-kind';normal.checked=true;
  const type=element('div','word-pdf-type');
  type.append(field(title('普通 PDF','Standard PDF'),normal),field(title('扫描型 PDF','Scanned PDF'),scan));
  const quality=wordPdfQuality(title);
  const mark=input(title('水印文字','Watermark text'));mark.maxLength=90;
  const position=element('select');position.setAttribute('aria-label',title('水印位置','Watermark placement'));
  position.add(new Option(title('居中斜向','Diagonal center'),'diagonal'));
  position.add(new Option(title('居中水平','Centered'),'center'));
  position.add(new Option(title('底端','Bottom'),'bottom'));
  const advanced=element('details','word-pdf-advanced');
  advanced.append(element('summary','',title('添加水印','Add watermark')),
    field(title('水印文字','Watermark text'),mark),field(title('位置','Position'),position));
  const config=element('dialog','word-pdf-details');
  config.setAttribute('aria-label',title('输出设置','Export settings'));
  const hyperlinks=input(title('超链接','Hyperlinks'),'','checkbox');
  const references=input(title('脚注和尾注链接','Footnote and endnote links'),'','checkbox');
  const annotated=input(title('批注','Comments'),'','checkbox');
  let useLinks=true,useNotes=true;
  const fields=pdfMetadataSettings(title,document);
  const apply=textButton(title('确定','OK'),()=>{
    fields.commit();
    useLinks=hyperlinks.checked;useNotes=references.checked;comments.checked=annotated.checked;
    projection.value=(comments.checked||revisions.checked)?'markup':'final';
    config.close();report('idle');refresh();
  },'check','primary-button');
  const dismiss=textButton(title('取消','Cancel'),()=>config.close(),'x');
  const buttons=element('div','actions');buttons.append(dismiss,apply);
  config.append(element('strong','',title('输出设置','Export settings')),field(title('批注','Comments'),annotated),
    field(title('超链接','Hyperlinks'),hyperlinks),field(title('脚注和尾注链接','Footnote and endnote links'),references),...fields.nodes,buttons);
  const configure=textButton(title('输出设置','Export settings'),()=>{
    fields.open();
    hyperlinks.checked=useLinks;references.checked=useNotes;annotated.checked=comments.checked;annotated.disabled=comments.disabled;
    config.showModal();
  },'settings');
  const projection=element('select');
  projection.setAttribute('aria-label',title('文稿状态','Document view'));
  projection.add(new Option(title('最终稿','Final'),'final'));
  projection.add(new Option(title('带标记','With markup'),'markup'));
  projection.value=revisions.checked?'markup':'final';
  projection.addEventListener('change',()=>{
    revisions.checked=projection.value==='markup'&&!revisions.disabled;
    comments.checked=projection.value==='markup'&&!comments.disabled;
    refresh();
  });
  for(const control of [revisions,comments])control.addEventListener('change',()=>{
    projection.value=(comments.checked||revisions.checked)?'markup':'final';
  });
  const error=element('div','word-pdf-error');
  error.setAttribute('role','alert');
  const outcome=element('output','word-pdf-outcome');
  outcome.setAttribute('aria-live','polite');
  const actions=element('div','word-pdf-actions');
  const stop=textButton(title('取消输出','Cancel export'),cancelJob,'x');
  stop.hidden=true;
  const retry=textButton(title('重试','Retry'),()=>submit.click(),'refresh-cw');
  retry.hidden=true;
  const progress=element('progress');progress.hidden=true;
  actions.append(outcome,progress,stop,retry,submit);
  root.append(element('strong','',title('基本设置','Basic settings')),entry,heading,type,configure,
    field(title('输出范围','Export range'),scope),limits,range,error,
    field(title('图片质量','Image quality'),quality),field(title('文稿状态','Document view'),projection),advanced);
  const previousScope=panel.querySelector('.field');
  previousScope?.remove();
  const extras=element('details','word-pdf-advanced');
  extras.append(element('summary','',title('页面选项','Page options')),...Array.from(panel.childNodes));
  if(protection)root.append(protection);
  if(folder)root.append(textButton(title('输出到文件夹…','Export to folder…'),folder,'folder-open'));
  root.append(extras);
  panel.append(empty,root,actions,config);
  function queue(included:boolean){
    empty.hidden=included;root.hidden=!included;
    report('idle');refresh();(included?remove:add).focus();
  }
  let count=0,ready=false,state:Job='idle';
  const name=()=>filename.value.trim().replace(/\.pdf$/iu,'');
  const created=new Set<string>();
  const fileName=()=>{
    const base=name();
    let candidate=base+'.pdf',suffix=2;
    while(created.has(candidate.toLowerCase()))candidate=base+' ('+(suffix++)+').pdf';
    return candidate;
  };
  const valid=()=>{
    const n=name();
    const bad=!validWordPdfName(n);
    if(bad)filename.setAttribute('aria-invalid','true');else filename.removeAttribute('aria-invalid');
    const interval=scope.value==='between';
    const from=start.valueAsNumber,to=end.valueAsNumber;
    const badStart=interval&&(!Number.isInteger(from)||from<1||from>count);
    const badEnd=interval&&(!Number.isInteger(to)||to<1||to>count||from>to);
    for(const [n,invalid] of [[start,badStart],[end,badEnd]] as const){
      if(invalid)n.setAttribute('aria-invalid','true');else n.removeAttribute('aria-invalid');
    }
    error.textContent=bad?title('请输入有效的输出文件名','Enter a valid output file name'):badStart||badEnd?
      title('请输入 1 至 '+count+' 之间的页码，起始页不得晚于结束页。','Choose an ordered interval between 1 and '+count+'.'):'';
    submit.disabled=root.hidden||!ready||state==='running'||bad||badStart||badEnd;
    return !bad&&!badStart&&!badEnd;
  };
  function report(next:Job,message=''){
    state=next;outcome.dataset.wordPdfState=state;outcome.textContent=message;
    const busy=state==='running';
    root.inert=busy;stop.hidden=!busy;progress.hidden=!busy;retry.hidden=state!=='failed';
    valid();
  }
  const interval=()=>{
    scope.value='between';
    report('idle');refresh();
  };
  start.addEventListener('input',interval);end.addEventListener('input',interval);
  filename.addEventListener('input',()=>report('idle'));
  root.addEventListener('change',()=>{if(state!=='running')report('idle')});
  mark.addEventListener('change',refresh);position.addEventListener('change',refresh);
  report('idle');
  return {
    report, metadata:fields.read, included:()=>!root.hidden, name:fileName, created:(name:string)=>created.add(name.toLowerCase()), scanned:()=>scan.checked,quality:()=>quality.value,
    ready(value:boolean){ready=value;valid()},
    range(size:number,current:number){
      if(size!==count){count=size;start.max=end.max=String(size)}
      if(scope.value==='all'){start.value='1';end.value=String(size)}
      if(scope.value==='current')start.value=end.value=String(Math.min(current,size));
      limits.hidden=!['all','current','between'].includes(scope.value);
      valid();
      if(scope.value!=='between')return;
      const a=start.valueAsNumber,b=end.valueAsNumber;
      if(Number.isInteger(a)&&Number.isInteger(b)&&a>=1&&b>=a&&b<=count)
        return Array.from({length:b-a+1},(_,i)=>a+i);
      return undefined;
    },
    decorate(pages:WordPrintPaper[]){
      for(const {node} of pages){
        for(const a of node.querySelectorAll<HTMLAnchorElement>('a[href]')){
          const note=a.hasAttribute('data-word-note-ref')||a.hasAttribute('data-word-note-back')||
            /note/iu.test(a.getAttribute('href')??'')&&a.getAttribute('href')?.startsWith('#');
          if(note?!useNotes:!useLinks)a.removeAttribute('href');
        }
        if(mark.value.trim()){
          const layer=element('div','word-pdf-watermark',mark.value.trim());layer.dataset.position=position.value;
          node.append(layer);
        }
      }
    },
  };
}

function pdfMetadataSettings(title:Localize,source?:WordPdfSource){
  const nodes:HTMLElement[]=[];
  const onOpen:(()=>void)[]=[],onCommit:(()=>void)[]=[];
  const option=(label:string,initial=false)=>{
    const value=input(label,'','checkbox');
    let applied=initial;
    nodes.push(field(label,value));
    onOpen.push(()=>{value.checked=applied});
    onCommit.push(()=>{applied=value.checked});
    return {value,active:()=>applied};
  };
  const metadata=option(title('文档信息','Document information'),true);
  const bookmarks=option(title('书签','Bookmarks'));
  const headings=option(title('将标题样式输出为书签','Create bookmarks from headings'),true);
  const byParagraph=new Map<string,string>();
  for(const b of source?.blocks??[])if(b.type==='paragraph')byParagraph.set(stringValue(b.id),stringValue(b.styleId));
  const used=new Set(byParagraph.values());
  const styleList=(custom:boolean)=>{
    const label=custom?title('将自定义样式输出为书签','Use custom styles'):title('将其他样式输出为书签','Use other styles');
    const enabled=option(label);
    const row=element('div','word-pdf-style-level');
    const names=element('select'),levels=element('select');
    const styleName=custom?title('自定义样式','Custom style'):title('其他样式','Other style');
    names.setAttribute('aria-label',styleName);
    levels.setAttribute('aria-label',styleName+title('层级',' level'));
    for(const style of source?.styles??[]){
      const id=stringValue(style.id);
      if(!id||style.type!=='paragraph'||!!style.customStyle!==custom||!used.has(id))continue;
      names.add(new Option(stringValue(style.name)||id,id));
    }
    for(let i=1;i<=9;i++)levels.add(new Option(String(i),String(i)));
    let style=names.value,level='1';
    enabled.value.disabled=!names.length;
    const show=()=>{row.hidden=!enabled.value.checked};
    enabled.value.addEventListener('change',show);
    onOpen.push(()=>{names.value=style;levels.value=level;show()});
    onCommit.push(()=>{style=names.value;level=levels.value});
    row.append(names,levels);
    nodes.push(row);
    return (id:string)=>enabled.active()&&id&&id===style?Number(level):0;
  };
  const other=styleList(false),custom=styleList(true);
  function read(papers:WordPrintPaper[]):Pick<PrintedPage,'wordProperties'|'wordOutline'>[]{
    const properties:WordPdfProperties={};
    if(metadata.active()&&source){
      for(const key of ['title','author','subject','keywords'] as const){
        const value=stringValue(source.core[key==='author'?'creator':key]);
        if(value)properties[key]=value;
      }
    }
    const named=new Map<string,string[]>();
    if(bookmarks.active())for(const mark of source?.bookmarks??[]){
      const id=stringValue(mark.startParagraphId),name=stringValue(mark.name).trim();
      if(!name||name.startsWith('_')||!id)continue;
      const names=named.get(id)??[];
      if(!names.includes(name))names.push(name);
      named.set(id,names);
    }
    const seen=new Set<string>();
    return papers.map(({node},index)=>{
      const paper=node.getBoundingClientRect();
      const outline:NonNullable<PrintedPage['wordOutline']>=[];
      for(const paragraph of node.querySelectorAll<HTMLElement>('p[data-paragraph]')){
        const id=paragraph.dataset.paragraph;
        if(!id||seen.has(id)||!byParagraph.has(id))continue;
        const style=byParagraph.get(id) ?? '';
        const level=(headings.active()?Number(paragraph.dataset.wordOutlineLevel):0)||other(style)||custom(style);
        const names=named.get(id);
        if(!level&&!names?.length)continue;
        const rect=paragraph.getBoundingClientRect();
        if(!rect.height||!paper.height)continue;
        seen.add(id);
        const top=Math.max(0,Math.min(1,(rect.top-paper.top)/paper.height));
        const label=(paragraph.textContent??'').trim().slice(0,2048);
        if(level&&label)outline.push({title:label,level,top});
        for(const title of names??[])if(!level||title!==label)outline.push({title,level:1,top});
      }
      return {...(index===0?{wordProperties:properties}:{}),...(outline.length?{wordOutline:outline}:{})};
    });
  }
  return {nodes,open:()=>onOpen.forEach(fn=>fn()),commit:()=>onCommit.forEach(fn=>fn()),read};
}
