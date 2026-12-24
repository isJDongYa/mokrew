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
import { itemAt } from '@mokrew/contracts/field-values';
import {button, element, field, input, textButton} from '@mokrew/workbench/ui/elements';
import { officeLabel } from '@mokrew/workbench/ui/values';
import type {ScanExport} from './pdf-scan-panel.js';
import type {Workbench} from '@mokrew/growth.web/ui/web';

// A median along the inside edge avoids sampling the glyph under the centre.
function borderColour(image: HTMLImageElement): string {
  const canvas=element('canvas');
  const w=canvas.width=Math.min(image.naturalWidth,256);
  const h=canvas.height=Math.min(image.naturalHeight,256);
  const ctx=canvas.getContext('2d');
  if(!ctx)return '#ffffff';
  ctx.fillStyle='#fff';
  ctx.fillRect(0,0,w,h);
  ctx.drawImage(image,0,0,w,h);
  const data=ctx.getImageData(0,0,w,h).data;
  const edge:number[]=[];
  for(let i=0;i<w;i++)edge.push(i,(h-1)*w+i);
  for(let j=1;j<h-1;j++)edge.push(j*w,(j+1)*w-1);
  return '#'+[0,1,2].map(k=>{
    const channel=edge.map(i=>itemAt(data, i*4+k)).sort((a,b)=>a-b);
    return itemAt(channel, Math.floor(channel.length/2)).toString(16).padStart(2,'0');
  }).join('');
}

export function showPdfVisualErase(app:Workbench,page:number,lifetime:AbortSignal,
  render:(signal:AbortSignal)=>Promise<ScanExport>,apply:(colour:[number, number, number])=>Promise<void>) {
  const local=(zh:string,en:string)=>officeLabel(app,[zh,en]);
  const dialog=element('dialog','pdf-scan-preview pdf-visual-erase');
  const title=local('擦除区域','Erase area');
  dialog.setAttribute('aria-label',title);
  const header=element('header');
  const close=()=>dialog.close();
  header.append(element('strong','',title+' · '+local('第 '+page+' 页','Page '+page)),button(local('关闭','Close'),close,'x'));
  const body=element('div');
  const notice=element('p','',local(
    '只在本页选区上添加实色矩形。不会删除任何文字、图片或批注。保存后原内容仍可提取，文件未经脱敏。永久移除请使用「保护」中的「标记待遮盖区域」并应用遮盖。',
    'Adds a solid rectangle on this page only. Text, pictures and comments are not removed and remain recoverable after saving. This is not redaction. For permanent removal use Protect, mark the area and apply redactions.'));
  const picture=element('img');
  picture.alt=local('覆盖前的选区','Selection before covering');
  const autoLabel=local('自动取色','Sample edge colour');
  const auto=input(autoLabel,'','checkbox');
  auto.checked=true;
  const fillLabel=local('覆盖颜色','Cover colour');
  const fill=input(fillLabel,'#ffffff','color');
  const colour=element('output');
  const status=element('span','muted',local('正在读取选区…','Reading selection…'));
  status.setAttribute('role','status');
  const footer=element('footer');
  const submit=textButton(local('覆盖选区','Cover area'),()=>app.act(async()=>{
    if (submit.disabled||lifetime.aborted) return;
    submit.disabled=true;
    try {
      const channel = (i: number) => parseInt(fill.value.slice(i, i+2), 16)/255;
      await apply([channel(1), channel(3), channel(5)]);
      close();
    } finally { submit.disabled=false }
  }),'check');
  const controls=element('div');
  controls.append(field(autoLabel,auto),field(fillLabel,fill),colour);
  body.append(notice,picture,controls,status);
  footer.append(textButton(local('取消','Cancel'),close,'x'),submit);
  dialog.append(header,body,footer);
  const controller=new AbortController();
  const signal=AbortSignal.any([controller.signal,lifetime]);
  dialog.addEventListener('close',()=>{
    controller.abort();
    lifetime.removeEventListener('abort',close);
    dialog.remove();
  },{once:true});
  lifetime.addEventListener('abort',close,{once:true});
  let sampled:string|undefined,manual='#ffffff';
  function sync() {
    fill.disabled=auto.checked;
    submit.disabled=auto.checked&&!sampled;
    fill.value=auto.checked ? sampled??'#ffffff' : manual;
    colour.value=fill.value.toUpperCase();
  }
  auto.onchange=sync;
  fill.onchange=fill.oninput=()=>{manual=fill.value;sync()};
  sync();
  document.body.append(dialog);
  dialog.showModal();
  void render(signal).then(async file=>{
    signal.throwIfAborted();
    picture.src='data:image/png;base64,'+file.base64;
    await picture.decode();
    signal.throwIfAborted();
    sampled=borderColour(picture);
    status.textContent=local('选区边缘取色 ','Edge sample ')+sampled.toUpperCase();
    sync();
  }).catch(()=>{
    if(signal.aborted)return;
    auto.checked=false;
    auto.disabled=true;
    status.textContent=local('无法自动取色，请手动选择覆盖颜色。','Select a colour manually. Sampling failed.');
    sync();
  });
}
