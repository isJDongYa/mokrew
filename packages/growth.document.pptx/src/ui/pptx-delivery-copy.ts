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
import { isList } from '@mokrew/contracts/field-values';
import { finite, optional, reader, shape, strings, text } from '@mokrew/contracts/response-checks';
import { button, element, input, textButton } from '@mokrew/workbench/ui/elements';
import { decodeBase64, officeLabel } from '@mokrew/workbench/ui/values';
import type { Workbench } from '@mokrew/growth.web/ui/web';

const readExport = reader(shape<{content: Export}>({content: shape({name: text, mime: text, base64: text})}), 'document.preview');
const readDeliveryPlan = reader(shape<{content: Plan}>({
  content: shape({
    confirmation: text, blockers: strings,
    impact: shape({
      comments: finite, notes: finite, hiddenSlides: strings, personalProperties: strings,
      croppedImages: finite, retainedSharedPictures: strings, externalLinks: finite,
      conventionalPaths: strings, fixedText: optional(strings),
    }),
  }),
}), 'document.preview');

type Plan = {
  confirmation: string; blockers: string[];
  impact: { comments: number; notes: number; hiddenSlides: string[]; personalProperties: string[];
    croppedImages: number; retainedSharedPictures: string[]; externalLinks: number; conventionalPaths: string[]; fixedText?: string[] };
};
type Export = { name: string; mime: string; base64: string };

export function openSlideDeliveryCopy(app: Workbench, scope: { id: string; workspace?: string }, signal: AbortSignal,
  download: (asset: Blob, name: string) => void) {
  signal.throwIfAborted();
  const label = (zh: string, en: string) => officeLabel(app, [zh,en]);
  const title = label('清理交付副本','Prepare a clean copy');
  const dialog = element('dialog','office-dependency-bundle');
  dialog.setAttribute('aria-label',title);
  const header = element('header');
  const close = () => dialog.close();
  header.append(element('strong','',title),button(app.tr('close'),close,'x'));
  const rows = element('div','office-dependency-bundle-assets');
  rows.append(element('p','',label('选择要清理的内容或规范包内路径。当前文稿和撤销记录将保留。','Choose content to remove or standardize the paths in the copy. The current file and undo history stay intact.')));
  const choices = [
    ['comments','批注、回复和作者','Comments, replies and authors'],
    ['notes','演讲者备注页','Speaker notes pages'],
    ['hiddenSlides','隐藏幻灯片','Hidden slides'],
    ['personalProperties','作者、最后修改者、打印时间、公司、经理和超链接基址','Author, last editor, last printed, company, manager and hyperlink base'],
    ['croppedImages','裁剪框外的图片像素','Pixels outside the crop area'],
    ['externalLinks','外部超链接（不访问链接）','External hyperlinks (no network access)'],
    ['fixedText','固定自适应文字字号（副本中的这些文本框将不再自动缩字）','Fix measured font sizes and disable automatic shrinking in the affected text boxes'],
    ['conventionalPaths','规范包内路径（兼容其他演示软件）','Use conventional package paths for compatibility'],
  ] as const;
  const status = element('p','');
  status.setAttribute('role','status');
  let serial = 0, busy = false;
  let confirmed: { selection: string[]; confirmation: string } | undefined;
  const picks = choices.map(([field,zh,en]) => {
    const row = element('section','office-dependency-bundle-row');
    const caption = element('label','office-dependency-permission');
    const count = element('small','');
    const check = input('','','checkbox');
    check.name = field;
    check.addEventListener('change',() => void refresh());
    caption.append(check,label(zh,en));
    row.append(caption,count);
    rows.append(row);
    return { field,check,count };
  });
  const submit = textButton(label('下载清理后的副本','Download clean copy'),async () => {
    if (!confirmed || busy) return;
    busy = submit.disabled = true;
    for (const {check} of picks) check.disabled = true;
    status.textContent = label('正在生成副本…','Preparing copy…');
    try {
      const { content } = readExport(await app.api('document.preview',
        { ...scope,view:'presentation-export-copy',...confirmed },signal));
      if (!signal.aborted && dialog.open) {
        download(new Blob([decodeBase64(content.base64)],{type:content.mime}),content.name);
        close();
      }
    } catch (error) {
      status.textContent = String(error);
      confirmed = undefined;
    } finally {
      busy = false;
      for (const {check} of picks) check.disabled = false;
    }
  },'download');
  async function refresh() {
    const version = ++serial;
    confirmed = undefined;
    submit.disabled = true;
    for (const {count} of picks) count.textContent = '';
    const selection = picks.filter(p=>p.check.checked).map(p=>p.field);
    status.textContent = selection.length ? label('正在检查…','Checking…') : label('选择清理范围以预览影响。','Choose items to preview the impact.');
    if (!selection.length) return;
    try {
      const {content} = readDeliveryPlan(await app.api('document.preview',
        { ...scope,view:'presentation-delivery-plan',selection },signal));
      if (version !== serial || signal.aborted || !dialog.open) return;
      for (const {field,check,count} of picks) if (check.checked) {
        const value = content.impact[field];
        const amount = isList(value) ? value.length : value;
        count.textContent = label('涉及 ','Affected ') + amount + (isList(value) && value.length ? ' · ' + value.join(', ') : '');
      }
      const shared = content.impact.retainedSharedPictures;
      status.textContent = content.blockers.length ? content.blockers.join(' · ') :
        selection.includes('croppedImages') && shared.length
          ? label('其他对象仍使用以下原图，副本会保留它们。','Other objects still use these originals. They will be retained. ') + shared.join(', ')
          : label('请确认以上范围后再下载。','Review the impact before downloading.');
      if (!content.blockers.length) {
        confirmed = { selection,confirmation:content.confirmation };
        submit.disabled = false;
      }
    } catch (error) {
      if (version === serial && !signal.aborted) status.textContent = String(error);
    }
  }
  const footer = element('footer');
  footer.append(submit);
  rows.append(status);
  dialog.append(header,rows,footer);
  dialog.addEventListener('close',() => {
    serial++;
    signal.removeEventListener('abort',close);
    dialog.remove();
  },{once:true});
  signal.addEventListener('abort',close,{once:true});
  void refresh();
  document.body.append(dialog);
  dialog.showModal();
}
