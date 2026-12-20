import { downloadFile } from '@mokrew/workbench/ui/download';
import { button, element } from '@mokrew/workbench/ui/elements';
import { numeric, object, records, stringValue } from '@mokrew/contracts/field-values';
import { officeLabel } from '@mokrew/workbench/ui/values';
import type { Fields } from '@mokrew/contracts/field-values';
import type { Workbench } from '@mokrew/growth.web/ui/web';

export function showPdfDocxConversion(app:Workbench,result:Fields,lifetime:AbortSignal,
  render:(word:Fields,viewport:HTMLElement)=>HTMLElement[]) {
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
    if(preview.open && !lifetime.aborted) downloadFile(blob,stringValue(result.filename));
  }),'download');
  save.append(element('span','',local('下载 DOCX','Download DOCX')));
  tools.append(save);
  const report=object(result.report);
  const details=element('details','pdf-conversion-details');
  const summary=element('summary','',report.mode==='fixed'?local('固定版面，整页图片不可直接改字','Fixed layout. Page images contain no editable text.'):
    local('流式排版，文字可能重新分页','Flow layout. Pagination may change.'));
  const counts=[report.paragraphs,report.tables,report.cells,report.pictures].map(n=>numeric(n));
  details.append(summary,element('p','',local(`原生段落 ${counts[0]}，表格 ${counts[1]}，单元格 ${counts[2]}，图片 ${counts[3]}`,
    `${counts[0]} paragraphs, ${counts[1]} tables, ${counts[2]} cells, ${counts[3]} pictures`)));
  const reasons:Record<string,string>={
    'no-text-layer':local('无文字层','No text layer'),'fixed-layout':local('固定版面','Fixed layout'),
    'image-without-text':local('扫描图像尚未识别','Image has no OCR text'),'flow-layout':local('流式排版不保留绘图路径','Flow omits drawing paths'),
    'not-body':local('未迁移批注或控件','Annotation or widget omitted'),
    'unavailable-image-codec':local('无法直接迁移图像编码','Image codec could not be transferred')};
  for(const [key,name] of [['rasterized',local('整页图片','Page images')],['missingText',local('文字缺失','Missing text')],
    ['omitted',local('未迁移','Omissions')]] as const){
    const rows=records(report[key]);
    if(rows.length)summary.append(' · '+name+' '+rows.length);
    for(const row of rows)details.append(element('p','',name+' · '+numeric(row.page)+' · '+
      (reasons[stringValue(row.reason)]??stringValue(row.reason))));
  }
  const urls:string[]=[];
  const layout=element('div','pdf-docx-conversion-layout');
  layout.append(details);
  const attachImages=async()=>{
    const media=new Map(records(result.media).map(item=>[stringValue(item.key),stringValue(item.resource)]));
    const resources=new Map<string,string>();
    for(const img of viewport.querySelectorAll<HTMLImageElement>('img[data-word-page-image]')){
      const key=img.dataset.wordPageImage??'';
      const id=media.get(key);
      if(!id)continue;
      let url=resources.get(id);
      if(!url){
        const blob=await app.resourceBlob(id);
        if(!preview.open||lifetime.aborted)return;
        url=URL.createObjectURL(blob);urls.push(url);resources.set(id,url);
      }
      img.src=url;
    }
  };
  const viewport=element('div','document-pages pdf-docx-conversion-pages');
  layout.append(viewport);
  preview.append(header,tools,layout);
  const cancel=()=>preview.close();
  lifetime.addEventListener('abort',cancel,{once:true});
  preview.addEventListener('close',()=>{
    lifetime.removeEventListener('abort',cancel);
    for(const url of urls)URL.revokeObjectURL(url);
    preview.remove();
  },{once:true});
  document.body.append(preview);
  preview.showModal();
  try {
    viewport.replaceChildren(...render(object(result.word),viewport));
    app.act(attachImages);
  } catch(error) {
    preview.close();
    throw error;
  }
  return preview;
}
