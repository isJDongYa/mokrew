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
import { button, element, input } from '@mokrew/workbench/ui/elements';
import { isList, numeric, object, stringValue } from '@mokrew/contracts/field-values';
import { officeLabel } from '@mokrew/workbench/ui/values';
import type { Fields } from '@mokrew/contracts/field-values';
import type { Workbench } from '@mokrew/growth.web/ui/web';

const possibleChannels = new Map([['GRAY',1],['RGB',3],['CMYK',4]]);
export function pdfProofableOutputIntent(intent: Fields): boolean {
  const profile = object(intent.destinationOutputProfile);
  return profile.validHeader === true && possibleChannels.get(stringValue(profile.colorSpace).trim()) === profile.colorComponents;
}

export function showPdfOutputProof(app: Workbench, intents: Fields[], page: number, total: number, signal: AbortSignal,
  overprintAvailable:boolean,
  load: (intentId: string, page: number, overprint:boolean, signal: AbortSignal,colorant?:string) => Promise<Fields>): void {
  const local = (zh: string,en: string) => officeLabel(app,[zh,en]);
  const title = local('输出意图预览','Output intent preview');
  const dialog = element('dialog','pdf-scan-preview pdf-output-proof');
  dialog.setAttribute('aria-label',title);
  const header = element('header');
  header.append(element('strong','',title),button(local('关闭','Close'),()=>dialog.close(),'x'));
  const controls = element('div','office-row pdf-output-proof-controls');
  const pageInput = input(local('页码','Page'),String(page),'number');
  pageInput.min = '1';
  pageInput.max = String(total);
  const profiles = element('select','office-select');
  profiles.setAttribute('aria-label',local('输出意图','Output intent'));
  const overprintTitle=local('模拟叠印','Simulate overprint');
  const overprint=input(overprintTitle,'','checkbox');
  overprint.disabled=!overprintAvailable;
  const toggle=element('label','office-scope');
  toggle.append(overprint,overprintTitle);
  if(!overprintAvailable)toggle.title=local('当前文件不允许打印。','Printing is restricted.');
  const inks=element('select','office-select');
  inks.setAttribute('aria-label',local('印刷色版','Print plate'));
  inks.hidden=true;
  const stage = element('div','pdf-output-proof-paper');
  const status = element('footer','muted');
  status.setAttribute('role','status');
  const choices = intents.filter(pdfProofableOutputIntent);
  let busy: AbortController | undefined;
  controls.append(pageInput,profiles,toggle,inks);
  dialog.append(header,controls,stage,status);

  function updateProfiles() {
    inks.replaceChildren();
    inks.hidden=true;
    const previous = profiles.value;
    const selected = pageInput.valueAsNumber;
    const available = choices.filter(item=>!item.pageNumber || numeric(item.pageNumber)===selected);
    const next = available.find(item=>item.id===previous)
      ?? available.find(item=>numeric(item.pageNumber)===selected) ?? available[0];
    profiles.replaceChildren(...available.map(item=>new Option(
      [stringValue(item.outputConditionIdentifier || item.info || item.subtype),
        stringValue(object(item.destinationOutputProfile).colorSpace).trim()].filter(Boolean).join(' · '),stringValue(item.id))));
    profiles.value = stringValue(next?.id);
    profiles.disabled = !next;
  }
  async function refresh() {
    busy?.abort();
    const current = new AbortController();
    busy=current;
    const cancel = AbortSignal.any([signal,current.signal]);
    stage.replaceChildren();
    if (!profiles.value || !pageInput.checkValidity()) {
      stage.setAttribute('aria-busy','false');
      status.textContent=local('当前页没有可预览的嵌入 ICC 配置。','This page has no supported embedded ICC profile.');
      return;
    }
    stage.setAttribute('aria-busy','true');
    status.textContent=local('正在预览…','Rendering proof…');
    try {
      const colorant=overprint.checked?inks.value||undefined:undefined;
      const result = await load(profiles.value,pageInput.valueAsNumber,overprint.checked,cancel,colorant);
      if (cancel.aborted || !dialog.open) return;
      const names=isList(result.colorants)?result.colorants.filter((n):n is string=>typeof n==='string'):[];
      inks.hidden=!names.length;
      inks.replaceChildren(new Option(local('合成预览','Composite'),''),...names.map(n=>new Option(n,n)));
      inks.value=colorant??'';
      const image = element('img');
      image.src='data:image/png;base64,'+stringValue(result.image);
      image.alt=local('当前页印刷预览','Current page output proof');
      stage.append(image);
      status.textContent = [result.overprint ? local('Mokrew 叠印模拟','Mokrew overprint simulation')
        : local('设备色彩模拟','Device color simulation'),numeric(result.page)+' / '+numeric(result.total)].join(' · ');
    } catch (error) {
      if (!cancel.aborted) status.textContent=error instanceof Error ? error.message : local('无法生成预览','Could not render the proof');
    } finally {
      if (busy===current) stage.setAttribute('aria-busy','false');
    }
  }
  const abort = () => { if (dialog.open) dialog.close(); };
  pageInput.addEventListener('change',()=>{ updateProfiles(); app.act(refresh); });
  inks.addEventListener('change',()=>app.act(refresh));
  for(const control of [profiles,overprint])control.addEventListener('change',()=>{
    inks.replaceChildren();
    inks.hidden=true;
    app.act(refresh);
  });
  dialog.addEventListener('close',()=>{
    busy?.abort(); signal.removeEventListener('abort',abort); dialog.remove();
  },{once:true});
  signal.addEventListener('abort',abort,{once:true});
  document.body.append(dialog);
  dialog.showModal();
  updateProfiles();
  app.act(refresh);
}
