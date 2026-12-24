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
import { isList, object, records, stringValue, type Fields } from '@mokrew/contracts/field-values';
import { officeLabel, type Caption } from '@mokrew/workbench/ui/values';
import type { Workbench } from '@mokrew/growth.web/ui/web';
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
    const series = records(shape.series).map(s => [s.name, ...(isList(s.values) ? s.values : [])].join(' · ')).join('\n');
    const text = [shape.text, shape.title, table, series].map(stringValue).filter(Boolean).join('\n');
    if (text) objects.set(stringValue(shape.id), { name: stringValue(shape.name || shape.id), text });
  }
  if (object(page?.notes).text) objects.set('notes', { name: '', text: stringValue(object(page?.notes).text) });
  return objects;
}

const reviewFields: Readonly<Record<string, Caption>> = {
  defaultImageDpi: ['默认图片分辨率 (DPI)', 'Default image DPI'], chartTrackingRefBased: ['图表引用跟踪', 'Chart reference tracking'],
  discardImageEditData: ['丢弃图片编辑数据', 'Discard image editing data'],
  name: ['幻灯片名称', 'Slide name'], hidden: ['幻灯片可见性', 'Slide visibility'], transition: ['切换设置', 'Transition settings'],
  slideSize: ['页面大小', 'Slide size'], sections: ['节', 'Sections'], customShows: ['自定义放映', 'Custom shows'],
  showProperties: ['放映设置', 'Show settings'], creationId: ['创建标识', 'Creation ID'], family: ['主题族', 'Theme family'],
};
const reviewHosts: Readonly<Record<string, Caption>> = {
  presentationProperties: ['文稿属性', 'Presentation properties'], presentation: ['整份文稿', 'Presentation'],
  notes: ['备注页', 'Notes page'], viewProperties: ['视图属性', 'View properties'],
  layout: ['版式', 'Layout'], master: ['幻灯片母版', 'Slide master'], slideMaster: ['幻灯片母版', 'Slide master'],
  notesMaster: ['备注母版', 'Notes master'], handoutMaster: ['讲义母版', 'Handout master'], theme: ['主题', 'Theme'],
};

const reviewResources: Readonly<Record<string, Caption>> = {
  resourceId: ['主要资源', 'Primary resource'], posterResourceId: ['海报', 'Poster'],
  fallbackResourceId: ['嵌入回退图', 'Embedded fallback image'], vector: ['矢量原件', 'Vector source'],
  original: ['原始资源', 'Original resource'], embedded: ['嵌入资源', 'Embedded resource'],
};

function reviewValue(item: Fields, side: 'before' | 'after', t: (caption: Caption) => string) {
  const { kind, field } = item;
  const value = item[side];
  if (kind === 'inheritance') {
    const old = object(item.before), current = object(item.after);
    return ['master', 'layout', 'theme'].map(key => {
      const flag = old[key] === current[key] ? '' : t(['（已变更）', ' (changed)']);
      const path = stringValue(object(value)[key]) || t(['未设置', 'Not set']);
      return t(reviewHosts[key] ?? [key, key]) + flag + ' · ' + path;
    }).join('\n');
  }
  if (value == null) return t(['未设置', 'Not set']);
  // Resource comparison never displays an external target, query or fragment.
  // Link targets are represented only by the digest of the authored target.
  if (kind === 'resource-path' || kind === 'resource-content' || kind === 'link') {
    const { resource, sha256 } = object(value);
    const digest = typeof sha256 === 'string' && /^[0-9a-f]{64}$/u.test(sha256)
      ? 'SHA-256 · ' + sha256 : t(['摘要不可用', 'Digest unavailable']);
    if (kind === 'link') return digest;
    const path = typeof resource === 'string' && resource.split('/').every(part =>
      /^[\p{L}\p{N}_. ()-]+$/u.test(part) && part !== '.' && part !== '..') ? resource : '';
    const status = sha256 === 'missing' ? t(['资源缺失', 'Resource missing']) : digest;
    return path ? path + '\n' + status : status;
  }
  if (kind === 'slide' && field === 'hidden') return value ? t(['已隐藏', 'Hidden']) : t(['可见', 'Visible']);
  if (typeof value === 'boolean') return value ? t(['开启', 'On']) : t(['关闭', 'Off']);
  if (kind !== 'transform') return typeof value === 'object' ? JSON.stringify(value) : stringValue(value);
  const { bounds, rotation, flipHorizontal, flipVertical } = object(value);
  const box = object(bounds);
  const lines = [t(['旋转 ', 'Rotation ']) + stringValue(rotation ?? 0) + '°'];
  if (bounds) {
    lines.push(t(['位置 (EMU) ', 'Position (EMU) ']) + [box.x, box.y].join(', '),
      t(['大小 (EMU) ', 'Size (EMU) ']) + [box.width, box.height].join(' × '));
  }
  if (flipHorizontal) lines.push(t(['水平翻转', 'Flipped horizontally']));
  if (flipVertical) lines.push(t(['垂直翻转', 'Flipped vertically']));
  return lines.join('\n');
}

export function compareSlideText(app: Workbench, local: Fields, source: Fields, name: string, signal: AbortSignal,
  jump: (page: number, shapeId: string) => void, comparison: Fields, next: (offset: number) => Promise<Fields>) {
  const translate = (caption: Caption) => officeLabel(app, caption);
  const pages = records(local.slides);
  const other = records(source.slides);
  const dialog = element('dialog', 'office-slide-comparison');
  const title = translate(['文档比对', 'Compare presentations']);
  dialog.setAttribute('aria-label', title);
  const heading = element('header', 'office-row');
  heading.append(element('strong', '', title), button(translate(['关闭', 'Close']), () => dialog.close(), 'x'));
  const body = element('div', 'slide-comparison-body');
  const header = element('div', 'slide-comparison-row slide-comparison-heading');
  header.append(element('strong', '', translate(['范围与对象', 'Scope and object'])),
    element('strong', '', translate(['当前文稿', 'This presentation'])), element('strong', '', translate(['对照稿 · ', 'Baseline · ']) + name));
  dialog.append(heading, element('p', 'muted', translate([
    '左侧为当前文稿，右侧为对照稿。按页码和对象编号比较文字、表格、图表数值和备注，另列文稿设置、页面属性、继承关系、对象变换和扩展。资源按路径和内容摘要比较，外部矢量图链接仅比对地址摘要。未比较图片像素和动画效果。',
    'Current on the left, baseline on the right. Compares text, tables, chart values and notes by slide number and object ID, plus settings, slide properties, inheritance, transforms and extensions. Compares resource paths and digests, and only target digests for external vector links. Image pixels and animation effects are excluded.',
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
  const details = element('section', 'slide-comparison-details');
  const summary = element('strong');
  const rows = element('div');
  const more = button(translate(['显示更多差异', 'Show more differences']), async () => {
    more.disabled = true;
    try {
      const result = await next(offset);
      if (dialog.open) appendDetails(result);
    } catch {
      if (dialog.open) more.replaceWith(element('p', 'muted', translate(['无法继续读取，请重新比对。', 'Unable to load more. Compare the presentations again.'])));
    } finally {
      more.disabled = false;
    }
  });
  let offset = 0;
  function appendDetails(result: Fields) {
    const differences = object(result.differences);
    for (const item of records(differences.items)) {
      const kind = stringValue(item.kind), field = stringValue(item.field);
      const host = stringValue(item.hostKind) || (item.slideId ? 'slide' : 'presentation');
      const ambiguous = kind.endsWith('-ambiguous');
      const row = element('div', 'slide-comparison-row');
      row.dataset.comparisonKind = kind;
      row.dataset.hostKind = host;
      if (field) row.dataset.field = field;
      if (item.name) row.dataset.name = stringValue(item.name);
      if (item.partPath) row.dataset.partPath = stringValue(item.partPath);
      // An ID from a layout or a master can also occur on a slide. Only link a
      // current slide and a uniquely identifiable object belonging to that slide.
      const page = host === 'slide' && item.slideId ? pages.findIndex(s => s.id === item.slideId) + 1 : 0;
      const id = stringValue(item.shapeId);
      const matches = page && id ? slideTargets(records(pages[page - 1]?.elements)).filter(({ shape }) => shape.id === id) : [];
      const shape = matches[0]?.shape;
      const resourceKey = field === 'resourceId' && (item.beforeIsFallback || item.afterIsFallback) ? 'fallbackResourceId' : field;
      const role = translate(reviewResources[resourceKey] ?? ['资源', 'Resource']);
      const title = ambiguous ? translate(['无法唯一匹配', 'Ambiguous match'])
        : kind === 'link' ? translate(['外部矢量图链接 · 地址摘要', 'External vector link · target digest'])
        : kind === 'resource-path' ? role + translate([' · 路径变化', ' · path change'])
        : kind === 'resource-content' ? role + translate([' · 内容变化', ' · content change'])
        : kind === 'transform' ? translate(['位置、大小与旋转', 'Position, size and rotation'])
        : kind === 'inheritance' ? translate(['继承关系', 'Inheritance'])
        : Object.hasOwn(reviewFields, field) ? translate(reviewFields[field] ?? [field, field])
        : kind === 'extension' && ['a16:creationId', 'p14:creationId'].includes(stringValue(item.name))
          ? translate(reviewFields.creationId ?? ['创建标识', 'Creation ID']) : field || translate(['扩展属性', 'Extension']);
      const label = element('div');
      if (page && !ambiguous && (!id || matches.length === 1)) {
        row.dataset.slideId = stringValue(item.slideId);
        row.dataset.page = String(page);
        if (id) row.dataset.shapeId = id;
        const name = stringValue(shape?.name);
        const shapeName = /[:?#@%]/u.test(name) ? '' : name;
        const scope = translate(['第 ' + page + ' 页', 'Slide ' + page]) + (id ? ' · ' + (shapeName || '#' + id) : '');
        label.append(button(scope, () => { dialog.close(); jump(page, id || 'page') }));
      } else {
        const scope = host === 'slide' ? translate(['幻灯片', 'Slide']) : Object.hasOwn(reviewHosts, host)
          ? translate(reviewHosts[host] ?? [host, host]) : host;
        const owner = stringValue(item.hostShapeId ?? item.shapeId);
        label.append(element('strong', '', scope + (owner ? ' · #' + owner : '')));
        if (item.partPath) label.append(element('div', 'muted', stringValue(item.partPath)));
      }
      label.append(element('div', '', title));
      if (item.name) label.append(element('div', 'muted', stringValue(item.name)));
      if (kind === 'extension' && [item.before, item.after].some(v => typeof v === 'string' && /^[0-9a-f]{64}$/u.test(v))) {
        label.append(element('div', 'muted', translate(['内容摘要 (SHA-256)', 'Content digest (SHA-256)'])));
      }
      row.append(label, element('span', '', reviewValue(item, 'after', translate)),
        element('span', '', reviewValue(item, 'before', translate)));
      rows.append(row);
    }
    const count = rows.childElementCount + ' / ' + stringValue(differences.total);
    summary.textContent = translate(['设置、页面属性、继承、变换、扩展与资源 · ', 'Settings, slides, inheritance, transforms, extensions and resources · ']) + count;
    offset = Number(differences.nextOffset);
    more.hidden = !Number.isSafeInteger(offset) || offset <= 0;
  }
  if (object(comparison.differences).total) {
    appendDetails(comparison);
    details.append(summary, rows, more);
    dialog.append(details);
  } else if (!body.childElementCount) {
    body.append(element('p', '', translate(['未发现上述内容差异', 'No differences in the compared content'])));
  }
  const close = () => { dialog.close(); dialog.remove() };
  signal.addEventListener('abort', close, { once: true });
  dialog.addEventListener('close', () => { signal.removeEventListener('abort', close); dialog.remove() }, { once: true });
  document.body.append(dialog);
  dialog.showModal();
  return dialog;
}
