import { button, element } from './dom.js';
import { object, officeLabel, records, stringValue, type Caption, type Fields } from './office-ribbon.js';
import type { Workbench } from './web.js';
import { slideTargets } from './slide-canvas-controls.js';

const finalProperty = '_MarkAsFinal';
export const finalPresentation = (presentation: Fields) =>
  records(object(object(presentation.package).properties).custom).some(item => item.name === finalProperty && item.value === true);
export const finalCommand = (final: boolean) => ({
  kind: 'presentation.setCustomProperty', name: finalProperty, ...(final ? { valueType: 'bool', value: true } : { remove: true }),
});
export const clearsFinal = (mutation: Fields) =>
  mutation.kind === 'presentation.setCustomProperty' && mutation.name === finalProperty && mutation.remove === true;

function contents(page: Fields | undefined) {
  const objects = new Map<string, { name: string; text: string }>();
  for (const { shape } of slideTargets(records(page?.elements))) {
    const table = records(shape.rows).map(row => records(row.cells).map(cell => stringValue(cell.text)).join(' · ')).join('\n');
    const series = records(shape.series).map(s => [s.name, ...(Array.isArray(s.values) ? s.values : [])].join(' · ')).join('\n');
    const text = [shape.text, shape.title, table, series].map(stringValue).filter(Boolean).join('\n');
    if (text) objects.set(stringValue(shape.id), { name: stringValue(shape.name || shape.id), text });
  }
  if (object(page?.notes).text) objects.set('notes', { name: '', text: stringValue(object(page?.notes).text) });
  return objects;
}

export function compareSlideText(app: Workbench, local: Fields, source: Fields, name: string, signal: AbortSignal,
  jump: (page: number, shapeId: string) => void) {
  const translate = (caption: Caption) => officeLabel(app, caption);
  const pages = records(local.slides);
  const other = records(source.slides);
  const dialog = element('dialog', 'office-slide-comparison');
  const title = translate(['文档比对', 'Compare presentations']);
  dialog.setAttribute('aria-label', title);
  const heading = element('header', 'office-row');
  heading.append(element('strong', '', title), button(translate(['关闭', 'Close']), () => dialog.close(), 'x'));
  const body = element('div', 'slide-comparison-body');
  const header = element('div', 'slide-comparison-row');
  header.append(element('strong', '', translate(['页码与对象', 'Slide and object'])),
    element('strong', '', translate(['当前文稿', 'This presentation'])), element('strong', '', name));
  dialog.append(heading, element('p', 'muted', translate([
    '按页码与对象编号比较文字、表格、图表数值和备注。未比较版式、图片和动画。',
    'Compares text, tables, chart values and notes by slide number and object ID. Layout, pictures and animation are excluded.',
  ])), header, body);
  for (let index = 0; index < Math.max(pages.length, other.length); index++) {
    const a = contents(pages[index]), b = contents(other[index]);
    const page = index + 1;
    const ids = new Set([...a.keys(), ...b.keys()]);
    if (!pages[index] || !other[index]) ids.add('page');
    for (const id of ids) {
      const before = a.get(id), after = b.get(id);
      if (id !== 'page' && before?.text === after?.text) continue;
      const label = before?.name || after?.name || (id === 'notes' ? translate(['备注', 'Notes']) : translate(['幻灯片', 'Slide']));
      const row = element('div', 'slide-comparison-row');
      row.dataset.page = String(page);
      const go = button(page + ' · ' + label, () => { dialog.close(); jump(page, id) });
      go.disabled = !pages[index];
      const present = translate(['存在', 'Present']);
      row.append(go, element('span', '', before?.text ?? (id === 'page' && pages[index] ? present : '—')),
        element('span', '', after?.text ?? (id === 'page' && other[index] ? present : '—')));
      body.append(row);
    }
  }
  if (!body.childElementCount) body.append(element('p', '', translate(['未发现上述内容差异', 'No differences in the compared content'])));
  const close = () => { dialog.close(); dialog.remove() };
  signal.addEventListener('abort', close, { once: true });
  dialog.addEventListener('close', () => { signal.removeEventListener('abort', close); dialog.remove() }, { once: true });
  document.body.append(dialog);
  dialog.showModal();
}
