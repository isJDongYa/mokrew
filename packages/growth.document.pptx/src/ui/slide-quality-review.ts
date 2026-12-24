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
import { object, records, stringValue, type Fields } from '@mokrew/contracts/field-values';
import { officeLabel, type Caption } from '@mokrew/workbench/ui/values';
import type { Workbench } from '@mokrew/growth.web/ui/web';

const labels: Record<string, Caption> = {
  'hidden-slide': ['隐藏的幻灯片', 'Hidden slide'], comments: ['批注', 'Comments'],
  'invalid-frame': ['对象尺寸或变换异常', 'Invalid size or transform'],
  outside: ['对象完全在页外', 'Off slide'], overflow: ['对象部分越界', 'Partially off slide'],
  bleed: ['可能有意出血', 'Possible intentional bleed'], 'text-overlap': ['文字框可能重叠', 'Possible text overlap'],
  'broken-link': ['跳转目标失效', 'Broken action'], 'missing-resource': ['找不到素材', 'Missing resource'],
  unsupported: ['未支持的对象', 'Unsupported object'], incomplete: ['达到重叠检查上限', 'Overlap check limit reached'],
};

export async function openSlideQualityReview(app: Workbench, signal: AbortSignal, name: string,
  read: (selector: Fields) => Promise<Fields>, jump: (page: number, shape?: string) => void,
  download: (data: Blob, name: string) => void) {
  const t = (label: Caption) => officeLabel(app, label);
  const first = await read({ scope: 'quality', limit: 50 });
  if (signal.aborted) return;
  const { snapshot, revision } = first;
  const report = object(first.pptx);
  const dialog = element('dialog', 'office-slide-comparison slide-quality');
  const title = t(['检查演示文稿内容', 'Check presentation contents']);
  dialog.setAttribute('aria-label', title);
  const heading = element('header', 'office-row');
  heading.append(element('strong', '', title), button(t(['关闭', 'Close']), () => dialog.close(), 'x'));
  const toolbar = element('div', 'office-row');
  const filter = element('select');
  filter.setAttribute('aria-label', t(['问题类型', 'Issue type']));
  function option(code: string, caption: string, count: unknown) {
    const entry = element('option', '', caption + ' (' + count + ')');
    entry.value = code;
    filter.append(entry);
  }
  option('', t(['全部', 'All']), object(report.issues).total);
  for (const [code, count] of Object.entries(object(report.totals))) {
    if (labels[code]) option(code, t(labels[code]), count);
  }
  const body = element('div', 'slide-comparison-body');
  const footer = element('div', 'office-row');
  const details = (issue: Fields) => {
    if (issue.code === 'text-overlap') return t(['与对象 ', 'With object ']) + issue.otherShapeId + ' · '
      + (Number(issue.ratio) * 100).toFixed(1) + t(['%（较小框面积）', '% of smaller frame']);
    if (issue.excess) {
      const directions: Record<string, Caption> = { left: ['左', 'Left'], right: ['右', 'Right'], top: ['上', 'Top'], bottom: ['下', 'Bottom'] };
      return Object.entries(object(issue.excess)).filter(([, amount]) => Number(amount) > 0)
        .map(([side, value]) => t(directions[side] ?? [side, side]) + ' ' + (Number(value) / 360000).toFixed(2) + ' cm').join(' · ');
    }
    return stringValue(issue.resourceId || issue.targetSlideId || issue.trigger) || (issue.count ? String(issue.count) : '');
  };
  const fetchIssues = async (offset: number, code: string) => {
    if (offset === 0 && !code) return object(report.issues);
    const response = await read({ scope: 'quality', snapshot, offset, limit: 50, ...(code ? { issueKind: code } : {}) });
    return object(object(response.pptx).issues);
  };
  let sequence = 0;
  async function render(offset: number) {
    const current = ++sequence;
    const issues = await fetchIssues(offset, filter.value);
    if (current !== sequence || signal.aborted || !dialog.open) return;
    body.replaceChildren();
    const items = records(issues.items);
    for (const issue of items) {
      const code = stringValue(issue.code);
      const row = element('div', 'slide-comparison-row');
      row.dataset.issue = code;
      row.dataset.severity = stringValue(issue.severity);
      const label = t(['第 ' + issue.page + ' 页', 'Slide ' + issue.page])
        + (issue.shapeId ? ' · ' + (issue.name || issue.shapeId) : '');
      const go = button(label, () => { dialog.close(); jump(Number(issue.page), stringValue(issue.shapeId) || undefined) });
      row.append(go, element('strong', '', labels[code] ? t(labels[code]) : code), element('span', '', details(issue)));
      body.append(row);
    }
    if (!items.length) body.append(element('p', '', t(['本次检查范围内未发现问题', 'No issues within the checked scope'])));
    const previous = button(t(['上一组', 'Previous']), () => app.act(() => render(offset - 50)));
    const next = button(t(['下一组', 'Next']), () => app.act(() => render(Number(issues.nextOffset))));
    previous.disabled = offset === 0;
    next.disabled = issues.nextOffset === undefined;
    footer.replaceChildren(previous, element('span', 'muted', (items.length ? offset + 1 : 0) + '–' + (offset + items.length) + ' / ' + issues.total), next);
    body.scrollTop = 0;
  }
  filter.onchange = () => app.act(() => render(0));
  const save = button(t(['导出检查结果', 'Export report']), () => app.act(async () => {
    const code = filter.value;
    const items: Fields[] = [];
    let offset = 0;
    do {
      const issues = await fetchIssues(offset, code);
      if (signal.aborted || !dialog.open) return;
      items.push(...records(issues.items));
      offset = Number(issues.nextOffset);
    } while (offset > 0);
    const result = { document: name, snapshot, revision, ...report, filter: code || undefined, issues: { total: items.length, items } };
    download(new Blob([JSON.stringify(result, null, 2)], { type: 'application/json' }), name + '.review.json');
  }));
  toolbar.append(filter, element('span', 'muted', t([report.pages + ' 页 · ' + report.drawings + ' 个对象',
    report.pages + ' slides · ' + report.drawings + ' objects'])), save);
  dialog.append(heading, toolbar, element('p', 'muted', t([
    '按页面对象边界检查。文字框相交不一定遮字。请另行核对字体、文字溢出、母版对象和外部文件。',
    'Checks slide object bounds. Overlapping frames may still be readable. Verify fonts, text overflow, inherited objects and external files separately.',
  ])));
  if (!report.complete) dialog.append(element('strong', '', t(['重叠检查达到上限，部分对象未比较。', 'Overlap check stopped at the comparison limit.'])));
  dialog.append(body, footer);
  const close = () => { dialog.close(); dialog.remove() };
  signal.addEventListener('abort', close, { once: true });
  dialog.addEventListener('close', () => { sequence++; signal.removeEventListener('abort', close); dialog.remove() }, { once: true });
  document.body.append(dialog);
  dialog.showModal();
  await render(0);
}
