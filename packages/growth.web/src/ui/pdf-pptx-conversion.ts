import { button, element } from './dom.js';
import { numeric, object, officeLabel, records, stringValue } from './office-ribbon.js';
import type { Fields } from './office-ribbon.js';
import type { Workbench } from './web.js';

export function showPdfPptxConversion(app:Workbench,result:Fields,lifetime:AbortSignal,
  download:(blob:Blob,filename:string)=>void) {
  if(lifetime.aborted) return;
  const local=(zh:string,en:string)=>officeLabel(app,[zh,en]);
  const title=local('PDF 转 PowerPoint','PDF to PowerPoint');
  const preview=element('dialog','pdf-scan-preview pdf-pptx-conversion');
  preview.setAttribute('aria-label',title);
  const header=element('header');
  header.append(element('strong','',title),button(local('关闭','Close'),()=>preview.close(),'x'));
  const tools=element('div','pdf-pptx-conversion-tools');
  const limits=object(result.dimensions);
  const slides=records(result.slides);
  const width=numeric(limits.width), height=numeric(limits.height);
  const paper=element('div','pdf-pptx-conversion-paper');
  const status=element('p','muted');
  const pageLabel=element('span');
  status.setAttribute('role','status');
  const layout=element('div','pdf-pptx-conversion-layout');
  const previous=button(local('上一张幻灯片','Previous slide'),()=>void show(current-1),'chevron-left');
  const next=button(local('下一张幻灯片','Next slide'),()=>void show(current+1),'chevron-right');
  const save=button(local('下载 PPTX','Download PPTX'),()=>app.act(async()=>{
    const blob=await app.resourceBlob(stringValue(result.resource));
    if(preview.open && !lifetime.aborted) download(blob,stringValue(result.filename));
  }),'download');
  save.append(element('span','',local('下载 PPTX','Download PPTX')));
  let current=0, request=0;
  let imageUrl:string|undefined;
  function releaseImage() {
    paper.replaceChildren();
    if(imageUrl) URL.revokeObjectURL(imageUrl);
    imageUrl=undefined;
  }
  async function show(index:number) {
    const slide=slides[index];
    if(!slide || !width || !height) return;
    const revision=++request;
    current=index;
    previous.disabled=index===0;
    next.disabled=index===slides.length-1;
    pageLabel.textContent=[(index+1)+' / '+slides.length,local('PDF 第','PDF page')+' '+numeric(slide.page)].join(' · ');
    status.textContent=local('正在读取转换后的幻灯片','Loading converted slide');
    releaseImage();
    try {
      const data=await app.resourceBlob(stringValue(slide.resource));
      if(lifetime.aborted || revision!==request || !preview.open) return;
      const editable=numeric(slide.editableLabels);
      const box=editable?{x:0,y:0,width,height}:object(slide.bounds);
      const image=element('img');
      image.alt=local('转换后的幻灯片','Converted slide')+' '+(index+1);
      image.style.insetInlineStart=numeric(box.x)/width*100+'%';
      image.style.insetBlockStart=numeric(box.y)/height*100+'%';
      image.style.inlineSize=numeric(box.width)/width*100+'%';
      image.style.blockSize=numeric(box.height)/height*100+'%';
      image.dataset.pdfConvertedSourcePage=stringValue(slide.page);
      imageUrl=URL.createObjectURL(data);
      image.src=imageUrl;
      paper.append(image);
      status.textContent=editable?local('可编辑文本框 '+editable+' 个，其余内容保留为图片。',
        editable+' editable text boxes. Other content is a picture.'):local('此页以图片保留。','This page is kept as a picture.');
    } catch {
      if(revision===request && preview.open) status.textContent=local('无法读取生成的幻灯片。','The generated slide could not be loaded.');
    }
  }
  paper.style.aspectRatio=width+' / '+height;
  tools.append(previous,pageLabel,next,save);
  layout.append(paper,status);
  preview.append(header,tools,layout);
  const cancel=()=>preview.close();
  lifetime.addEventListener('abort',cancel,{once:true});
  preview.addEventListener('close',()=>{
    request++;
    lifetime.removeEventListener('abort',cancel);
    releaseImage();
    preview.remove();
  },{once:true});
  document.body.append(preview);
  preview.showModal();
  void show(0);
}
