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
import { downloadFile } from '@mokrew/workbench/ui/download';
import { button, element } from '@mokrew/workbench/ui/elements';
import { numeric, object, records, stringValue } from '@mokrew/contracts/field-values';
import { officeLabel } from '@mokrew/workbench/ui/values';
import type { Fields } from '@mokrew/contracts/field-values';
import type { Workbench } from '@mokrew/growth.web/ui/web';

export function showPdfPptxConversion(app:Workbench,result:Fields,lifetime:AbortSignal,
  render:(slide:Fields,container:HTMLElement,signal:AbortSignal)=>Promise<void>) {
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
    if(preview.open && !lifetime.aborted) downloadFile(blob,stringValue(result.filename));
  }),'download');
  save.append(element('span','',local('下载 PPTX','Download PPTX')));
  let current=0, request=0;
  let imageUrl:string|undefined,active:AbortController|undefined;
  const report=object(result.report);
  const details=element('details','pdf-conversion-details');
  const raster=records(report.rasterized),omitted=records(report.omitted);
  const counts=[numeric(report.text),numeric(report.paths),numeric(report.pictures),raster.length,omitted.length];
  details.append(element('summary','',local(
    `文本框 ${counts[0]} · 路径 ${counts[1]} · 图片 ${counts[2]} · 图像回退 ${counts[3]} · 省略 ${counts[4]}`,
    `${counts[0]} text boxes · ${counts[1]} paths · ${counts[2]} pictures · ${counts[3]} rasterized · ${counts[4]} omitted`)));
  const reasons:Record<string,string>={
    'dependent-compositing':local('依赖整页合成','Page compositing'),'affine-image':local('图片斜切或翻转','Skewed or flipped image'),
    'fixed-layout':local('选择整页图片','Page images selected'),'unsupported-glyph-placement':local('复杂字形定位','Complex glyph positioning'),
    'dashed-stroke':local('虚线描边','Dashed stroke'),clip:local('局部裁剪','Clipping'),
    'page-boundary':local('跨越页面边界','Crosses a page edge'),'object-limit':local('对象数量超限','Object limit'),
    'no-visible-pixels':local('无可见像素','No visible pixels')};
  for(const row of [...raster,...omitted]){
    const reason=stringValue(row.reason);
    details.append(element('p','',local('第 '+numeric(row.page)+' 页','Page '+numeric(row.page))+' · '+
      (reasons[reason]??reason)+' · '+(row.bounds?local('绘制位置','Paint order'):'')+' #'+(numeric(row.index)+1)));
  }
  function releaseImage() {
    active?.abort();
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
      if(slide.model){
        active=new AbortController();
        await render(slide,paper,AbortSignal.any([active.signal,lifetime]));
        if(revision===request)status.textContent='';
        return;
      }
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
  layout.append(details,paper,status);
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
  return preview;
}
