import {button,element,input} from './dom.js';
import {numeric,object,officeLabel,stringValue} from './office-ribbon.js';
import type {Fields} from './office-ribbon.js';
import type {Workbench} from './web.js';

const possibleChannels = new Map([['GRAY',1],['RGB',3],['CMYK',4]]);
export function pdfProofableOutputIntent(intent: Fields): boolean {
  const profile = object(intent.destinationOutputProfile);
  return profile.validHeader === true && possibleChannels.get(stringValue(profile.colorSpace).trim()) === profile.colorComponents;
}

export function showPdfOutputProof(app: Workbench, intents: Fields[], page: number, total: number, signal: AbortSignal,
  overprintAvailable:boolean,
  load: (intentId: string, page: number, overprint:boolean, signal: AbortSignal) => Promise<Fields>): void {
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
  if (!overprintAvailable) toggle.title=local('在管理中心环境中配置 MuPDF mutool。','Configure MuPDF mutool under Environment.');
  const stage = element('div','pdf-output-proof-paper');
  const status = element('footer','muted');
  status.setAttribute('role','status');
  const choices = intents.filter(pdfProofableOutputIntent);
  let busy: AbortController | undefined;
  controls.append(pageInput,profiles,toggle);
  dialog.append(header,controls,stage,status);

  function updateProfiles() {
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
      const result = await load(profiles.value,pageInput.valueAsNumber,overprint.checked,cancel);
      if (cancel.aborted || !dialog.open) return;
      const image = element('img');
      image.src='data:image/png;base64,'+stringValue(result.image);
      image.alt=local('当前页印刷预览','Current page output proof');
      stage.append(image);
      status.textContent = [result.overprint ? local('MuPDF 叠印模拟','MuPDF overprint simulation')
        : local('设备色彩模拟','Device color simulation'),numeric(result.page)+' / '+numeric(result.total)].join(' · ');
    } catch (error) {
      if (!cancel.aborted) status.textContent=error instanceof Error ? error.message : local('无法生成预览','Could not render the proof');
    } finally {
      if (busy===current) stage.setAttribute('aria-busy','false');
    }
  }
  const abort = () => { if (dialog.open) dialog.close(); };
  pageInput.addEventListener('change',()=>{ updateProfiles(); app.act(refresh); });
  profiles.addEventListener('change',()=>app.act(refresh));
  overprint.addEventListener('change',()=>app.act(refresh));
  dialog.addEventListener('close',()=>{
    busy?.abort(); signal.removeEventListener('abort',abort); dialog.remove();
  },{once:true});
  signal.addEventListener('abort',abort,{once:true});
  document.body.append(dialog);
  dialog.showModal();
  updateProfiles();
  app.act(refresh);
}
