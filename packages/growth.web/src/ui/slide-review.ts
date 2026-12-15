import { pptxReadingText } from '@mokrew/document/drawing/pptx-reading-order';
import { button, element } from './dom.js';
import { officeLabel, records, stringValue } from './office-ribbon.js';
import type { Fields } from './office-ribbon.js';
import type { Workbench } from './web.js';

export function slideReviewObjects(slide: Fields): Fields[] {
  return records(slide.elements).filter(shape => stringValue(shape.id) && shape.type !== 'content-part' && shape.hidden !== true);
}

export function slideReadingText(slide: Fields): string {
  return pptxReadingText(records(slide.elements));
}

export async function slideSpelling(app: Workbench, value: string, language: string, signal: AbortSignal): Promise<void> {
  const service = window.mokrew?.checkSpelling;
  if (!service) return;
  const words = [...new Set(value.match(/\p{L}[\p{L}\p{M}\p{N}'’\-]*/gu) ?? [])].filter(word => word.length <= 128);
  const local = (chinese: string, english: string) => officeLabel(app, [chinese, english]);
  const title = local('当前页拼写检查', 'Spell-check current slide');
  const dialog = element('dialog', 'office-slide-spelling');
  dialog.setAttribute('aria-label', title);
  const status = element('div', 'office-slide-spelling-status', local('正在检查…', 'Checking…'));
  status.setAttribute('role', 'status');
  const results = element('ul', 'office-slide-spelling-list');
  const close = () => dialog.close();
  dialog.append(element('strong', '', title), status, results, button(app.tr('close'), close));
  const own = new AbortController();
  dialog.addEventListener('close', () => { own.abort(); dialog.remove() }, { once: true });
  signal.addEventListener('abort', close, { signal: own.signal });
  document.body.append(dialog);
  dialog.showModal();
  let count = 0;
  try {
    for (let from = 0; from < words.length; from += 96) {
      const found = await service(words.slice(from, from + 96), language);
      if (own.signal.aborted || signal.aborted) return;
      count += found.length;
      for (const issue of found) {
        const row = element('li');
        row.append(element('strong', '', issue.word), element('span', 'muted', issue.suggestions.join(' · ')));
        results.append(row);
      }
    }
    status.textContent = count ? local(`发现 ${count} 个待校对词`, `${count} words to review`) : local('本页未发现拼写问题', 'No spelling issues on this slide');
  } catch (error) {
    if (!own.signal.aborted) status.textContent = error instanceof Error ? error.message : String(error);
  }
}
