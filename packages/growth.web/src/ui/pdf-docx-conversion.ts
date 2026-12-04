import { button, element } from './dom.js';
import { numeric, object, officeLabel, stringValue } from './office-ribbon.js';
import type { Fields } from './office-ribbon.js';
import type { Workbench } from './web.js';

export function showPdfDocxConversion(app:Workbench,result:Fields,lifetime:AbortSignal,
  download:(blob:Blob,filename:string)=>void,render:(word:Fields,viewport:HTMLElement)=>HTMLElement[]) {
  if(lifetime.aborted) return;
  const local=(zh:string,en:string)=>officeLabel(app,[zh,en]);
  const title=local('PDF 文字转 Word','PDF text to Word');
  const preview=element('dialog','pdf-scan-preview pdf-docx-conversion');
  preview.setAttribute('aria-label',title);
  const header=element('header');
  header.append(element('strong','',title),button(local('关闭','Close'),()=>preview.close(),'x'));
  const tools=element('div','pdf-pptx-conversion-tools');
  const count=numeric(result.estimatedPages);
  if(count>0) tools.append(element('span','muted',local(count+' 页的阅读顺序根据位置推断',
    'Reading order inferred from position on '+count+(count===1?' page':' pages'))));
  const save=button(local('下载 DOCX','Download DOCX'),()=>app.act(async()=>{
    const blob=await app.resourceBlob(stringValue(result.resource));
    if(preview.open && !lifetime.aborted) download(blob,stringValue(result.filename));
  }),'download');
  save.append(element('span','',local('下载 DOCX','Download DOCX')));
  tools.append(save);
  const layout=element('div','pdf-docx-conversion-layout');
  const viewport=element('div','document-pages pdf-docx-conversion-pages');
  layout.append(viewport);
  preview.append(header,tools,layout);
  const cancel=()=>preview.close();
  lifetime.addEventListener('abort',cancel,{once:true});
  preview.addEventListener('close',()=>{
    lifetime.removeEventListener('abort',cancel);
    preview.remove();
  },{once:true});
  document.body.append(preview);
  preview.showModal();
  try {
    viewport.replaceChildren(...render(object(result.word),viewport));
  } catch(error) {
    preview.close();
    throw error;
  }
}
