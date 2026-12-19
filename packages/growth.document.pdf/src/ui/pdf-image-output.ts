import { button, element, field, input, textButton } from '@mokrew/workbench/ui/elements';
import { pdfPageRange } from '@mokrew/document/ui/page-range';
import { officeLabel } from '@mokrew/workbench/ui/values';
import type { Workbench } from '@mokrew/growth.web/ui/web';
import type { ScanExport } from './pdf-scan-panel.js';

export function showPdfImageOutput(app:Workbench,initial:number[],total:number,signal:AbortSignal,
  generate:(options:Record<string,unknown>,signal:AbortSignal)=>Promise<ScanExport>,save:(data:Blob,name:string)=>void) {
  const local=(zh:string,en:string)=>officeLabel(app,[zh,en]);
  const dialog=element('dialog','pdf-scan-preview pdf-image-output');
  const title=local('导出页面图像','Export page images');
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
      const pages=pdfPageRange(range.value,total,200);
      if (!pages.length) throw new Error(local('页码范围无效','Invalid page range'));
      const file=await generate({pageNumbers:download ? pages : pages.slice(0,1),dpi:dpi.valueAsNumber,
        background:background.value,color:color.value,turn:Number(turn.value),crop:margins.map(node=>node.valueAsNumber),printComments:comments.checked,printForms:forms.checked},cancel);
      cancel.throwIfAborted();
      if (download) {
        save(new Blob([Uint8Array.from(atob(file.base64),letter=>letter.charCodeAt(0))],{type:file.mimeType}),file.name);
        dialog.close();
        return;
      }
      preview.src='data:image/png;base64,'+file.base64;
      await preview.decode();
      cancel.throwIfAborted();
      preview.hidden=false;
      caption.textContent=local('第 ','Page ')+pages[0]+' · '+preview.naturalWidth+' × '+preview.naturalHeight+' px';
      status.textContent=pages.length+local(' 页',' pages')+' · '+(pages.length>1?'ZIP · PNG':'PNG');
      submit.disabled=false;
    } catch (error) {
      if (!cancel.aborted) {
        status.textContent=error instanceof Error ? error.message : String(error);
        if (download) submit.disabled=false;
      }
    }
  }
  function refresh() {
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
