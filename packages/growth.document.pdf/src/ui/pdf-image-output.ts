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
import { pdfPageRange } from '@mokrew/document/ui/page-range';
import { decodeBase64, officeLabel } from '@mokrew/workbench/ui/values';
import type { Workbench } from '@mokrew/growth.web/ui/web';
import type { ScanExport } from './pdf-scan-panel.js';

export function showPdfImageOutput(app:Workbench,initial:number[],total:number,signal:AbortSignal,
  generate:(options:Record<string,unknown>,signal:AbortSignal)=>Promise<ScanExport>,save:(data:Blob,name:string)=>void,scan=false) {
  const local=(zh:string,en:string)=>officeLabel(app,[zh,en]);
  const dialog=element('dialog','pdf-scan-preview pdf-image-output');
  const title=scan?local('转为扫描版 PDF','Convert to scanned PDF'):local('导出页面图像','Export page images');
  dialog.setAttribute('aria-label',title);
  const header=element('header');
  header.append(element('strong','',title),button(local('关闭','Close'),()=>dialog.close(),'x'));
  const area=element('div','pdf-output-settings');
  const options=element('div','pdf-scan-fields');
  function add(label:string,value:string,type='text') {
    const node=input(label,value,type);
    node.setAttribute('aria-label',label);
    options.append(field(label,node));
    return node;
  }
  const range=add(local('页码范围','Page range'),initial.join(','));
  const dpi=add(local('分辨率 (dpi)','Resolution (dpi)'),'144','number');
  dpi.min='36'; dpi.max='600';
  const turn=element('select');
  const angle=local('顺时针旋转','Rotate clockwise');
  turn.setAttribute('aria-label',angle);
  for (const value of [0,90,180,270]) turn.add(new Option(value+'°',String(value)));
  options.append(field(angle,turn));
  function choose(label:string,choices:[string,string][]) {
    const select=element('select');
    select.setAttribute('aria-label',label);
    for (const [value,caption] of choices) select.add(new Option(caption,value));
    options.append(field(label,select));
    return select;
  }
  const format=choose(local('图像格式','Image format'),[['png','PNG'],['jpeg','JPEG']]);
  const quality=add(local('JPEG 品质','JPEG quality'),'92','number');
  quality.min='1';quality.max='100';quality.step='1';
  const background=choose(local('页面背景','Page background'),[
    ['white',local('白色','White')],['transparent',local('透明','Transparent')],
  ]);
  const color=choose(local('输出颜色','Output color'),[['sRGB','sRGB'],['gray',local('灰度','Grayscale')]]);
  const margins=[local('左裁剪','Crop left'),local('上裁剪','Crop top'),local('右裁剪','Crop right'),local('下裁剪','Crop bottom')]
    .map(label=>{const node=add(label+' (pt)','0','number');node.min='0';node.step='.1';return node});
  const toggle=(caption:string)=>{
    const box=input('','','checkbox');
    box.checked=true;
    box.setAttribute('aria-label',caption);
    const label=element('label','pdf-print-comment-switch',caption);
    label.prepend(box); options.append(label);
    return box;
  };
  const forms=toggle(local('表单外观','Form appearances'));
  const comments=toggle(local('真实批注','Document annotations'));
  const textLayer=scan?toggle(local('添加可搜索的 OCR 文字层','Add searchable OCR text')):undefined;
  if(textLayer){
    textLayer.checked=false;
    if(format.parentElement)format.parentElement.hidden=true;
    if(background.parentElement)background.parentElement.hidden=true;
    options.append(element('p','muted',local(
      '选 1 至 64 页另存图像副本。默认不能检索文字。勾选后仅识别导出的可见图像，结果可能有误。图像化不能替代安全脱敏。',
      'Save 1–64 pages as a separate image-only PDF. Optional OCR recognizes visible pixels and may contain errors. Use redaction to remove sensitive data.')));
  }
  const preview=element('img');
  preview.alt=local('第一页输出预览','First selected page');
  const box=element('figure');
  const caption=element('figcaption','muted');
  box.append(preview,caption);
  area.append(options,box);
  const footer=element('footer');
  const status=element('span','muted');
  status.setAttribute('role','status');
  const submit=textButton(local('导出 PNG','Export PNG'),()=>void run(true),'download');
  let pngBackground=background.value;
  function syncFormat(){
    const jpeg=format.value==='jpeg';
    quality.disabled=!jpeg;
    if(quality.parentElement)quality.parentElement.hidden=!jpeg;
    if(jpeg&&!background.disabled)pngBackground=background.value;
    if(background.disabled&&!jpeg)background.value=pngBackground;
    background.disabled=jpeg;
    if(jpeg)background.value='white';
    const label=scan?local('另存扫描版 PDF','Save scanned PDF'):local('导出 ','Export ')+format.value.toUpperCase();
    submit.setAttribute('aria-label',label);
    if(submit.lastChild)submit.lastChild.textContent=label;
  }
  syncFormat();
  footer.append(status,submit);
  dialog.append(header,area,footer);
  let task:AbortController|undefined,timer=0;
  function close() {
    window.clearTimeout(timer);task?.abort();
    signal.removeEventListener('abort',close);
    dialog.remove();
  }
  async function run(download=false) {
    task?.abort();
    task=new AbortController();
    const cancel=AbortSignal.any([task.signal,signal]);
    submit.disabled=true;
    status.textContent=local('正在渲染…','Rendering…');
    try {
      const pages=pdfPageRange(range.value,total,scan?64:200,true);
      if (!pages.length) throw new Error(local('页码范围无效','Invalid page range'));
      if(format.value==='jpeg'&&(!quality.value||!quality.validity.valid))throw new Error(local('请输入 1 到 100 的整数品质。','Enter an integer quality from 1 to 100.'));
      const file=await generate({pageNumbers:download ? pages : pages.slice(0,1),dpi:dpi.valueAsNumber,imageFormat:format.value,
        ...(scan&&download?{mode:'scan',textLayer:!!textLayer?.checked}:{}),
        ...(format.value==='jpeg'?{quality:quality.valueAsNumber}:{}),
        background:background.value,color:color.value,turn:Number(turn.value),crop:margins.map(node=>node.valueAsNumber),printComments:comments.checked,printForms:forms.checked},cancel);
      cancel.throwIfAborted();
      if (download) {
        if(scan&&file.mimeType!=='application/pdf')throw new Error(local('扫描版副本生成失败','Scanned PDF creation failed'));
        save(new Blob([decodeBase64(file.base64)],{type:file.mimeType}),file.name);
        dialog.close();
        return;
      }
      if(file.mimeType!=='image/'+format.value)throw new Error(local('预览格式不符，请重试。','Preview format mismatch. Please retry.'));
      preview.src='data:'+file.mimeType+';base64,'+file.base64;
      await preview.decode();
      cancel.throwIfAborted();
      preview.hidden=false;
      caption.textContent=local('第 ','Page ')+pages[0]+' · '+preview.naturalWidth+' × '+preview.naturalHeight+' px';
      status.textContent=pages.length+local(' 页',' pages')+' · '+(scan?'PDF':(pages.length>1?'ZIP · ':'')+format.value.toUpperCase());
      submit.disabled=false;
    } catch (error) {
      if (!cancel.aborted) {
        status.textContent=error instanceof Error ? error.message : String(error);
        if (download) submit.disabled=false;
      }
    }
  }
  function refresh() {
    syncFormat();
    task?.abort();window.clearTimeout(timer);preview.hidden=true;submit.disabled=true;caption.textContent='';
    timer=window.setTimeout(()=>void run(),180);
  }
  options.addEventListener('input',refresh);
  options.addEventListener('change',refresh);
  signal.addEventListener('abort',close,{once:true});
  dialog.addEventListener('close',close,{once:true});
  document.body.append(dialog);
  dialog.showModal();
  void run();
}

export function showPdfPageCapture(app:Workbench,page:number,lifetime:AbortSignal,
  render:(signal:AbortSignal)=>Promise<ScanExport>,save:(data:Blob,name:string)=>void) {
  const local=(zh:string,en:string)=>officeLabel(app,[zh,en]);
  const dialog=element('dialog','pdf-scan-preview pdf-image-output pdf-page-capture');
  const title=local('页面截图','Capture page region');
  dialog.setAttribute('aria-label',title);
  const header=element('header');
  header.append(element('strong','',title+' · '+page),button(local('关闭','Close'),()=>dialog.close(),'x'));
  const preview=element('img'),box=element('figure');
  preview.alt=local('选区预览','Selected area');
  preview.hidden=true;
  const caption=element('figcaption','muted');
  box.append(preview,caption);
  const status=element('span','muted',local('正在渲染…','Rendering…'));
  status.setAttribute('role','status');
  const controller=new AbortController();
  const signal=AbortSignal.any([lifetime,controller.signal]);
  let image:Blob|undefined,name='';
  const copy=textButton(local('复制图片','Copy image'),()=>app.act(async()=>{
    if(!image || signal.aborted)return;
    await navigator.clipboard.write([new ClipboardItem({'image/png':image})]);
    status.textContent=local('已复制','Copied');
  }),'copy');
  const download=textButton(local('保存图片','Save image'),()=>{
    if(!image || signal.aborted)return;
    save(image,name);
    dialog.close();
  },'download');
  copy.disabled=download.disabled=true;
  const footer=element('footer');
  footer.append(status,copy,download);
  dialog.append(header,box,footer);
  function close() {
    controller.abort();
    lifetime.removeEventListener('abort',close);
    dialog.remove();
  }
  lifetime.addEventListener('abort',close,{once:true});
  dialog.addEventListener('close',close,{once:true});
  document.body.append(dialog);
  dialog.showModal();
  void render(signal).then(async file=>{
    signal.throwIfAborted();
    if(file.mimeType!=='image/png')throw new Error(local('无法生成页面截图。','Unable to render this region.'));
    preview.src='data:image/png;base64,'+file.base64;
    await preview.decode();
    signal.throwIfAborted();
    image=new Blob([Uint8Array.from(atob(file.base64),c=>c.charCodeAt(0))],{type:'image/png'});
    name=file.name;
    preview.hidden=false;
    caption.textContent=preview.naturalWidth+' × '+preview.naturalHeight+' px';
    status.textContent='PNG · 144 dpi';
    copy.disabled=download.disabled=false;
  }).catch((error: unknown) =>{if(!signal.aborted)status.textContent=error instanceof Error?error.message:String(error)});
}
