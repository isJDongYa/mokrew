import { button, element } from '@mokrew/workbench/ui/elements';
import { officeLabel } from '@mokrew/workbench/ui/values';
import type { Fields } from '@mokrew/contracts/field-values';
import type { Workbench } from '@mokrew/growth.web/ui/web';

export type PdfPageImportSource = { name:string; edit:Fields };
export type PdfPageImportPreview = {
  pages: {file:string;source:number;destination:number;label:string;width:number;height:number;rotation:number}[];
  summaries: {file:string;links:number;bookmarks:number;tagged:boolean;renamed:[string,string][];replacement?:{label:string;anchors:{label:string}[];widgets:string[];fields:string[];linked:string[];retained:string[];removed:string[]}}[];
  thumbnails: {destination:number;image:string}[];
  more:boolean;
};

export function showPdfPageImportPreview(app:Workbench,name:string,signal:AbortSignal,
  project:(offset:number,signal:AbortSignal)=>Promise<PdfPageImportPreview>, apply:(position:number)=>Promise<void>, placement?:(destination:number)=>string) {
  const local=(zh:string,en:string)=>officeLabel(app,[zh,en]);
  const title=local('预览 PDF 页面变更','Preview PDF page changes');
  const dialog=element('dialog','pdf-scan-preview pdf-page-import-preview');
  dialog.setAttribute('aria-label',title);
  const heading=element('header');
  const cancel=button(local('取消','Cancel'),()=>dialog.close(),'x');
  heading.append(element('strong','',title),element('span','muted',name),cancel);
  const status=element('p','pdf-page-import-status muted');
  status.setAttribute('role','status');
  const sources=element('div','pdf-page-import-summaries');
  const grid=element('ol','pdf-page-import-grid');
  const controls=element('footer','pdf-page-import-actions');
  let firstPage:number|undefined;
  let offset=0;
  const entries=new Map<number,HTMLElement>();
  let busy=false;
  const lifetime=new AbortController();
  const cancelWork=AbortSignal.any([signal,lifetime.signal]);
  const more=button(local('加载更多缩略图','Load more thumbnails'),()=>app.act(load),'images');
  const retry=button(local('重试预览','Retry preview'),()=>app.act(load),'rotate-ccw');
  const commit=button(local('确认页面变更','Confirm page changes'),()=>app.act(async()=>{
    if (busy || firstPage===undefined) return;
    busy=true;
    commit.disabled=true;
    status.textContent=local('正在写入页面变更','Applying page changes');
    try { await apply(firstPage); if (dialog.open) dialog.close() }
    catch (error) {
      status.textContent=error instanceof Error ? error.message : String(error);
      commit.disabled=false;
    } finally { busy=false }
  }),undefined,'primary-button');
  commit.disabled=true;
  retry.hidden=more.hidden=true;
  controls.append(more,retry,commit);
  dialog.append(heading,status,sources,grid,controls);
  const close=()=>{if (dialog.open) dialog.close()};
  signal.addEventListener('abort',close,{once:true});
  dialog.addEventListener('close',()=>{
    lifetime.abort();
    signal.removeEventListener('abort',close);
    dialog.remove();
  },{once:true});

  async function load():Promise<void> {
    if (busy || cancelWork.aborted) return;
    busy=true;
    commit.disabled=true;
    retry.hidden=true;
    more.disabled=true;
    status.textContent=local('正在核对页序和资源','Checking page order and resources');
    try {
      const result=await project(offset,cancelWork);
      cancelWork.throwIfAborted();
      if (!offset) {
        firstPage=result.pages[0]?.destination;
        if(firstPage && placement)sources.append(element('strong','pdf-import-placement',placement(firstPage)));
        for (const {file,links,bookmarks,tagged,renamed,replacement} of result.summaries) {
          const source=element('section','pdf-page-import-summary');
          source.append(element('strong','',file));
          if(replacement){
            const {label,anchors,fields,widgets,linked,retained,removed}=replacement;
            const show=(caption:string,values:string[])=>source.append(element('p','',caption+' '+(values.join('、')||local('无','None'))));
            show(local('保留页标签','Keep page label'),[label]);
            show(local('保留入站引用','Keep incoming references'),anchors.map(a=>a.label));
            show(local('保留字段','Keep fields'),fields);
            show(local('保留控件','Keep widgets'),widgets);
            if(linked.length)show(local('关联结构标签，需保留','Required by structure tags'),linked);
            show(local('保留旧批注','Keep existing annotations'),retained);
            show(local('移除旧批注','Remove existing annotations'),removed);
          }
          if (links) source.append(element('p','',local('内部链接已映射到新页 ','Internal links mapped to new pages ')+links));
          if (bookmarks) source.append(element('p','',local('来源书签保留在来源文件 ','Bookmarks stay in the source file ')+bookmarks));
          if (tagged) source.append(element('p','',local('所选页面经过结构标签检查','Selected pages passed structural tag checks')));
          for (const [original,updated] of renamed) source.append(element('p','pdf-page-import-field-rename',
            local('同名字段将改为 ','Conflicting field will be renamed ')+original+' → '+updated));
          sources.append(source);
        }
        for (const page of result.pages) {
          const card=element('li','pdf-page-import-card');
          card.dataset.destination=String(page.destination);
          card.dataset.rotation=String(page.rotation);
          const image=element('div','pdf-page-import-thumb');
          image.style.aspectRatio=page.width+' / '+page.height;
          entries.set(page.destination,image);
          card.append(image,element('strong','',local('第 ','Page ')+page.destination+local(' 页','')),
            element('span','muted',page.file+(page.source ? ' · '+page.source : '')
              +(page.label && page.label!==String(page.source) ? ' · '+page.label : '')),
            element('span','muted',local(page.width>page.height?'横向':'纵向',page.width>page.height?'Landscape':'Portrait')+' · '+page.rotation+'°'));
          grid.append(card);
        }
      }
      for (const {image,destination} of result.thumbnails) {
        const thumbnail=element('img');
        thumbnail.alt='';
        thumbnail.src='data:image/png;base64,'+image;
        entries.get(destination)?.replaceChildren(thumbnail);
      }
      offset+=result.thumbnails.length;
      more.hidden=!result.more;
      status.textContent=local('已预览 ','Pages ready ')+result.pages.length;
    } catch (error) {
      if (!cancelWork.aborted) { status.textContent=error instanceof Error ? error.message : String(error); retry.hidden=false }
    } finally {
      busy=false;
      more.disabled=false;
      commit.disabled=firstPage===undefined;
    }
  }
  if (signal.aborted) return;
  document.body.append(dialog);
  dialog.showModal();
  app.act(load);
}
