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
import type { SlideCommand } from './slide-command.js';
import { setFieldsHidden } from './pptx-field-visibility.js';
import { choice, either, finite, isObject, list, optional, reader, shape, text } from '@mokrew/contracts/response-checks';
import { button, element, field, input, textButton } from '@mokrew/workbench/ui/elements';
import { decodeBase64, officeLabel } from '@mokrew/workbench/ui/values';
import { type Fields } from '@mokrew/contracts/field-values';
import type { Workbench } from '@mokrew/growth.web/ui/web';

const readCompressionPlan = reader(shape<{content: Plan}>({
  content: shape({
    before: finite, after: finite, state: choice('ready', 'already', 'unreachable', 'unchanged'),
    skipped: finite, images: list(isObject), deletions: list(isObject), confirmation: text,
    revision: finite,
  }),
}), 'document.preview');
const pictureTarget = { slideId: text, shapeId: text };
const compressionChange = either(
  shape({ kind: choice('presentation.deleteSlideMaster'), masterPartPath: text }),
  shape({ kind: choice('presentation.deleteShape'), ...pictureTarget }),
  shape({ kind: choice('presentation.replaceImage'), ...pictureTarget, sourceResource: text, sourceHash: text,
    mimeType: text, dataBase64: text, originalResource: optional(text), compressionEditData: optional(choice('retain', 'discard')) }),
  shape({ kind: choice('presentation.setImageCrop'), ...pictureTarget,
    crop: shape({ left: finite, top: finite, right: finite, bottom: finite }) }),
);
const readCompression = reader(shape({document: shape({revision: finite}), content: shape({commands: list(compressionChange), name: text, base64: text})}), 'document.preview');

type Plan = { before: number; after: number; state: 'already'|'unreachable'|'unchanged'|'ready'; skipped: number;
  images: Fields[]; deletions: Fields[]; confirmation: string; revision: number };
type Settings = { mode: string; quality: number; ppi: number; target?: number; unusedMasters: boolean; hiddenShapes: boolean; discardImageEditData?: boolean };

export function openPresentationCompression(app: Workbench, scope: { id: string; workspace?: string }, signal: AbortSignal,
  download: (asset: Blob, name: string) => void, apply: ((commands: SlideCommand[], revision: number) => Promise<void>) | undefined) {
  signal.throwIfAborted();
  const t = (zh: string, en: string) => officeLabel(app,[zh,en]);
  const title = t('压缩演示文稿','Compress presentation');
  const dialog = element('dialog','office-dependency-bundle pptx-package-compress');
  dialog.setAttribute('aria-label',title);
  const header = element('header');
  let busy = false, serial = 0;
  let plan: { settings: Settings; confirmation: string } | undefined;
  const close = () => { if (!busy) dialog.close() };
  header.append(element('strong','',title),button(app.tr('close'),close,'x'));
  const body = element('div','office-dependency-bundle-assets');
  const options = element('div','pptx-package-options');
  const pick = (caption: string, items: [string,string][], value: string) => {
    const select = element('select');
    select.setAttribute('aria-label',caption);
    for (const [id,text] of items) select.add(new Option(text,id));
    select.value = value;
    options.append(field(caption,select));
    return select;
  };
  const mode = pick(t('压缩方式','Compression mode'),[
    ['quality',t('按品质','By quality')],['target',t('按体积','Target size')],['custom',t('自定义','Custom')]],'quality');
  const quality = pick(t('图像质量','Quality'),[['88',t('高','High')],['65',t('中','Medium')],['40',t('低','Low')]],'65');
  const ppi = pick(t('图片分辨率','Resolution'),['300','220','150','96'].map(v=>[v,v+' PPI']),'300');
  const edits = pick(t('图片编辑数据','Image editing data'),[
    ['document',t('按文稿设置','Document settings')],['retain',t('保留原图与裁剪区域','Keep originals and cropped regions')],
    ['discard',t('丢弃原图与裁剪区域','Discard originals and cropped regions')]],'document');
  const size = input(t('目标体积','Target size'),'100','number');
  size.step = 'any'; size.required = true; size.min = '0.001';
  options.append(field(size.placeholder,size));
  const unit = pick(t('体积单位','Unit'),[['1024','KB'],['1048576','MB']],'1024');
  const cleanup = element('div','pptx-package-cleanup');
  const check = (name: string) => {
    const control = input(name,'','checkbox');
    const row = element('label');
    row.append(control,name);
    cleanup.append(row);
    return control;
  };
  const hidden = check(t('删除未被引用的隐藏形状','Remove unreferenced hidden shapes'));
  const unused = check(t('删除未使用的母版','Remove unused masters'));
  const note = element('small','muted',t('保留隐藏页、受保护的对象和未知扩展。压缩副本包含当前修改。','Hidden slides, protected objects and unknown extensions are retained. Copies include current edits.'));
  const status = element('output');
  status.setAttribute('aria-live','polite');
  const impact = element('div','pptx-package-impact');
  const footer = element('footer');
  const confirm = element('footer');
  confirm.hidden = true;
  const cancel = button(app.tr('cancel'),close,undefined,'flat-button');
  const copy = textButton(t('另存压缩副本','Save compressed copy'),()=>void output('copy'),'download');
  const save = textButton(t('覆盖源文件','Replace original'),()=>{
    if (!plan || busy) return;
    footer.hidden = true;
    confirm.hidden = false;
    options.inert = cleanup.inert = true;
    back.focus();
  },'save');
  const back = button(t('返回试算','Back to preview'),()=>{
    confirm.hidden = true;
    footer.hidden = options.inert = cleanup.inert = false;
    save.focus();
  },undefined,'flat-button');
  confirm.append(element('span','',t('替换源文件并保存当前修改？','Replace the original and save your edits?')),
    back,button(t('确认覆盖','Confirm replacement'),()=>void output('apply'),undefined,'primary-button'));
  const reset = () => {
    plan = undefined; copy.disabled = save.disabled = true;
    impact.replaceChildren();
    delete dialog.dataset.before;
    delete dialog.dataset.after;
    delete dialog.dataset.state;
    const target = mode.value === 'target', custom = mode.value === 'custom';
    setFieldsHidden(!custom, ppi);
    setFieldsHidden(target, quality);
    setFieldsHidden(!target, size, unit);
    status.textContent = t('设置已更改，请重新试算。','Settings changed. Recalculate to continue.');
    serial++;
  };
  async function calculate() {
    reset();
    const attempt = serial;
    const target = Math.floor(Number(unit.value)*size.valueAsNumber);
    if (mode.value === 'target' && (!size.validity.valid || !Number.isSafeInteger(target) || target < 1)) {
      status.textContent = t('请输入有效的目标体积。','Enter a valid target size.'); return;
    }
    const settings: Settings = { mode:mode.value, quality:Number(quality.value),
      ppi: mode.value === 'custom' ? Number(ppi.value) : quality.value === '88' ? 220 : quality.value === '65' ? 150 : 96,
      ...(edits.value === 'document' ? {} : {discardImageEditData:edits.value === 'discard'}),
      ...(mode.value === 'target' ? {target} : {}), hiddenShapes:hidden.checked, unusedMasters:unused.checked };
    status.textContent = t('正在编译压缩预览…','Compiling preview…');
    try {
      const { content } = readCompressionPlan(await app.api('document.preview',{...scope,view:'presentation-compression',settings},signal));
      if (attempt !== serial || signal.aborted || !dialog.open) return;
      const { before, after, images, deletions, skipped, state } = content;
      const message = {
        already:t('已小于或等于目标体积，无需压缩','Already within target'),
        unchanged:t('没有体积收益，保留原稿','No size reduction, keeping the original'),
        unreachable:t('无法达到目标体积，保留原稿','Target cannot be met, keeping the original'),
        ready:t('可节省 ','Saving ')+(before-after)+' B',
      };
      Object.assign(dialog.dataset,{before:String(before),after:String(after),state});
      status.textContent = before+' B → '+after+' B · '+message[state];
      impact.append(element('strong','',t('重采样图片 ','Updated pictures ')+images.length+' · '+t('删除对象 ','Removals ')+deletions.length+' · '+t('跳过 ','Skipped ')+skipped));
      if (images.some(item=>item.discardOriginal || item.removeCrop)) {
        impact.append(element('strong','',t('将丢弃所列图片的原图或裁剪区域，共 ','Originals or cropped areas to discard: ')+
          images.filter(item=>item.discardOriginal || item.removeCrop).length));
      }
      for (const item of images) impact.append(element('div','',item.slideId+' / '+item.shapeId+' · '+item.width+' × '+item.height+' · '+item.ppi+' PPI'
        +(item.discardOriginal?t(' · 删除原图',' · Discard original'):'')+(item.removeCrop?t(' · 删除裁剪区域',' · Discard crop'):'')));
      for (const item of deletions) impact.append(element('div','',t('删除 ','Remove ')+
        (item.masterPartPath ?? item.slideId+' / '+item.shapeId)));
      if (state === 'ready') {
        plan = { settings,confirmation:content.confirmation };
        copy.disabled = false;
        save.disabled = !apply;
      }
    } catch (e) { if (serial===attempt) status.textContent = String(e) }
  }
  async function output(output: 'copy'|'apply') {
    if (!plan || busy) return;
    busy = dialog.inert = true;
    try {
      const {content, document} = readCompression(await app.api('document.preview',
        {...scope,view:'presentation-compression',...plan,output},signal));
      if (!dialog.open || signal.aborted) return;
      if (output==='apply' && apply) await apply(content.commands,document.revision);
      else download(new Blob([decodeBase64(content.base64)],{
        type:'application/vnd.openxmlformats-officedocument.presentationml.presentation',
      }),content.name);
      dialog.close();
    } catch (e) {
      confirm.hidden = true;
      footer.hidden = options.inert = cleanup.inert = false;
      reset();
      status.textContent = String(e);
    } finally { busy = dialog.inert = false }
  }
  options.oninput = cleanup.oninput = reset;
  body.append(options,cleanup,note,status,impact);
  footer.append(cancel,button(t('重新试算','Recalculate'),()=>void calculate(),undefined,'flat-button'),copy,save);
  dialog.append(header,body,footer,confirm);
  dialog.oncancel = e => { if (busy || !confirm.hidden) { e.preventDefault(); if (!busy) back.click() } };
  const abort = () => dialog.close();
  signal.addEventListener('abort',abort,{once:true});
  dialog.onclose = () => { signal.removeEventListener('abort',abort); dialog.remove() };
  document.body.append(dialog);
  dialog.showModal();
  void calculate();
}
