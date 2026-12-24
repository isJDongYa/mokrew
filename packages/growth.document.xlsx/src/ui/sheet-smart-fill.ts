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
import { button, element } from '@mokrew/workbench/ui/elements';
import { officeLabel } from '@mokrew/workbench/ui/values';
import type { Caption } from '@mokrew/workbench/ui/values';
import type { Workbench } from '@mokrew/growth.web/ui/web';

type Proposal = { cell: string; value: string };
type Preview = { revision: number; status: string; examples?: number; proposals: Proposal[] };
type Source = {
  range: string;
  load: (signal: AbortSignal) => Promise<Preview>;
  apply: (revision: number, proposals: Proposal[]) => Promise<boolean>;
  locate: (cell: string) => void;
};
const statusMessages: Record<string, Caption> = {
  selection: ['请选择相邻数据列右侧的单列区域。', 'Select one column to the right of the source data.'],
  examples: ['先在选区内填写至少一个示例。', 'Enter at least one example in the selection.'],
  blank: ['选区内没有可以填充的空白单元格。', 'There are no fillable blank cells in this selection.'],
  suggested: ['多个规则均匹配，以下建议取第一个词。确认后才会填充。','Several patterns match. Review the first-word suggestions before applying.'],
  ambiguous: ['找到多个不同结果，请再填写一个示例。', 'Several patterns fit. Enter another example.'],
  pattern: ['没有找到适用于整个选区的模式。', 'No pattern fits the full selection.'],
};

export function openSheetSmartFill(app: Workbench, host: HTMLElement, source: Source): HTMLDialogElement {
  const label = (caption: Caption) => officeLabel(app,caption);
  const title = label(['智能填充预览','Smart fill preview']);
  const dialog = element('dialog','sheet-find-dialog sheet-smart-fill-dialog');
  dialog.setAttribute('aria-label',title);
  const header = element('header','sheet-find-title');
  header.append(element('strong','',title),button(label(['关闭','Close']),()=>dialog.close(),'x'));
  const controls = element('div','sheet-find-form');
  const status = element('output','sheet-find-status');
  status.setAttribute('aria-live','polite');
  status.textContent = label(['正在检查示例…','Checking examples…']);
  const results = element('div','sheet-find-results sheet-smart-fill-results');
  results.setAttribute('role','list');
  results.setAttribute('aria-label',label(['填充结果','Proposed fill']));
  const actions = element('div','sheet-find-actions');
  const apply = button(label(['接受填充','Accept fill']),()=>app.act(async ()=>{
    if (!preview?.proposals.length || apply.disabled) return;
    apply.disabled = true;
    try {
      if (await source.apply(preview.revision,preview.proposals) && dialog.open) dialog.close();
    } finally { apply.disabled = false }
  }),undefined,'primary-button');
  apply.disabled = true;
  actions.append(apply,button(label(['取消','Cancel']),()=>dialog.close()));
  controls.append(element('strong','',source.range),status,results,actions);
  dialog.append(header,controls);
  host.append(dialog);
  const controller = new AbortController();
  let preview: Preview | undefined;
  app.act(async ()=>{
    try {
      const data = await source.load(controller.signal);
      if (controller.signal.aborted) return;
      preview = data;
      status.textContent = data.status === 'ready'
        ? String(data.examples) + ' ' + label(['个示例','examples']) + ' · ' + data.proposals.length + ' ' + label(['个建议值','suggestions'])
        : label(statusMessages[data.status] ?? statusMessages.pattern??['无法填充','Cannot fill']);
      status.dataset.smartFillStatus = data.status;
      status.dataset.smartFillCount = String(data.proposals.length);
      results.replaceChildren(...data.proposals.map(proposal=>{
        const item = element('div','sheet-smart-fill-proposal');
        item.setAttribute('role','listitem');
        item.dataset.sheetSmartFillCell = proposal.cell;
        item.append(button(proposal.cell,()=>source.locate(proposal.cell)),element('span','',proposal.value));
        return item;
      }));
      apply.disabled = !data.proposals.length;
    } catch (error) {
      if (!controller.signal.aborted) throw error;
    }
  });
  dialog.addEventListener('keydown',event=>{
    if (event.key === 'Escape' && !event.isComposing) {
      event.stopPropagation();
      dialog.close();
    }
  });
  dialog.addEventListener('close',()=>{ controller.abort(); dialog.remove() },{once:true});
  dialog.show();
  return dialog;
}
