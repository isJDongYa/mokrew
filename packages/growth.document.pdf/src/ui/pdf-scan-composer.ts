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
import { optionalField, itemAt } from '@mokrew/contracts/field-values';
import { choice, finite, list, reader, shape, text } from '@mokrew/contracts/response-checks';
import { scanPageLayout } from '@mokrew/contracts/scan-layout';
import type { ScanPdfOptions } from '@mokrew/contracts/document-engine';
import { toolOwnerArgs } from '@mokrew/workbench/workbench';
import type { ToolOwner } from '@mokrew/workbench/workbench';
import { button, element, field, input, textButton } from '@mokrew/workbench/ui/elements';
import { officeLabel } from '@mokrew/workbench/ui/values';
import { openPathPicker } from '@mokrew/workbench/ui/path-picker';
import type { Workbench } from '@mokrew/growth.web/ui/web';

const readScan = reader(shape({id: text, name: text}), 'document.open');
const readScanId = reader(shape({id: text}), 'document.scanCreate');
const readSources = reader(list(shape({name: text, path: text, version: text, width: finite, height: finite, thumbnail: text})), 'document.scanSources');

const validPaper=choice('image','a4','letter');
const validOrientation=choice('auto','portrait','landscape');
type ScanSource = { name: string; path: string; version: string; width: number; height: number; thumbnail: string };

export function openPdfScanComposer(app: Workbench, workspace: string | undefined, owner: ToolOwner) {
  const local = (zh: string, en: string) => officeLabel(app, [zh, en]);
  const scope = { workspace, ...toolOwnerArgs(owner) };
  let sources: ScanSource[] = [];
  const limit = 64;
  const pick = (accepted: () => void) => openPathPicker(app, {
    kind: 'file', multiple: true, ...(workspace !== undefined && { workspace }), title: local('选择扫描图像', 'Choose scan images'), accept: app.tr('confirm'),
    async confirm(paths) {
      if (sources.length + paths.length > limit) throw new Error(local('最多可添加 64 张图像', 'Add up to 64 images'));
      const selected = readSources(await app.api('document.scanSources', { ...scope, paths }));
      sources = [...sources, ...selected];
    },
    accepted,
  });
  pick(show);

  function show() {
    let request: AbortController | undefined;
    const dialog = element('dialog', 'pdf-compose-dialog');
    const title = local('图像转 PDF', 'Images to PDF');
    dialog.setAttribute('aria-label', title);
    const heading = element('header', 'pdf-compose-heading');
    heading.append(element('strong', '', title), button(local('关闭转换', 'Close conversion'), () => dialog.close(), 'x'));
    const nameLabel = local('文件名', 'Filename');
    const name = input(nameLabel, (sources[0]?.name.replace(/\.[^.]+$/u, '') || 'Scan') + '-scan.pdf');
    name.maxLength = 140;
    const select = (label: string, choices: [string, string][]) => {
      const control = element('select');
      control.setAttribute('aria-label', label);
      control.append(...choices.map(([value, caption]) => new Option(caption, value)));
      return control;
    };
    const paperLabel = local('纸张', 'Paper size');
    const paper = select(paperLabel, [['image', local('随图像尺寸', 'Match images')], ['a4', 'A4'], ['letter', 'Letter']]);
    const orientationLabel = local('方向', 'Orientation');
    const orientation = select(orientationLabel, [['auto', local('随图像方向', 'Match image orientation')],
      ['portrait', local('纵向', 'Portrait')], ['landscape', local('横向', 'Landscape')]]);
    const dpiLabel = local('图像 DPI', 'Image DPI');
    const dpi = input(dpiLabel, '150', 'number');
    dpi.min = '36';
    dpi.max = '1200';
    dpi.required = true;
    const marginLabel = local('边距（pt）', 'Margin (pt)');
    const margin = input(marginLabel, '0', 'number');
    margin.min = '0';
    margin.max = '120';
    margin.step = 'any';
    margin.required = true;
    const controls = element('div', 'pdf-compose-controls');
    controls.append(field(nameLabel, name), field(paperLabel, paper), field(orientationLabel, orientation),
      field(dpiLabel, dpi), field(marginLabel, margin));
    const list = element('ol', 'pdf-compose-pages');
    const status = element('span', 'pdf-compose-status muted');
    status.setAttribute('role', 'status');
    const add = textButton(local('添加图像', 'Add images'), () => pick(paint), 'image-plus');
    const create = textButton(local('生成并打开 PDF', 'Create and open PDF'), () => app.act(convert), 'file-text', 'primary-button');
    const footer = element('footer', 'pdf-compose-footer');
    footer.append(add, status, create);
    dialog.append(heading, controls, list, footer);

    function options(): ScanPdfOptions {
      if(!validPaper(paper.value)||!validOrientation(orientation.value))throw new TypeError('无效的扫描页面选项。');
      return { paper: paper.value, orientation: orientation.value,
        dpi: dpi.valueAsNumber, margin: margin.valueAsNumber };
    }

    function move(index: number, delta: number) {
      const next = index + delta;
      if (next < 0 || next >= sources.length) return;
      [sources[index], sources[next]] = [itemAt(sources, next), itemAt(sources, index)];
      paint();
      list.children[next]?.querySelector<HTMLElement>('button:not(:disabled)')?.focus();
    }

    function paint() {
      if (!dialog.open) return;
      const setting = options();
      if (!Number.isFinite(setting.margin) || setting.margin < 0 || setting.margin > 120) setting.margin = 0;
      if (!Number.isFinite(setting.dpi) || setting.dpi < 36 || setting.dpi > 1200) setting.dpi = 150;
      list.replaceChildren(...sources.map((source, index) => {
        const row = element('li', 'pdf-compose-page');
        row.dataset.source = source.name;
        const art = element('div', 'pdf-compose-paper');
        const layout = scanPageLayout(source, setting);
        const scale = 146 / Math.max(layout.paperWidth, layout.paperHeight);
        art.style.inlineSize = layout.paperWidth * scale + 'px';
        art.style.blockSize = layout.paperHeight * scale + 'px';
        const image = element('img');
        image.alt = source.name;
        image.src = 'data:image/png;base64,' + source.thumbnail;
        image.style.left = layout.x / layout.paperWidth * 100 + '%';
        image.style.top = layout.y / layout.paperHeight * 100 + '%';
        image.style.inlineSize = layout.drawnWidth / layout.paperWidth * 100 + '%';
        image.style.blockSize = layout.drawnHeight / layout.paperHeight * 100 + '%';
        art.append(image);
        const preview = element('div', 'pdf-compose-preview');
        preview.append(art);
        const detail = element('div', 'pdf-compose-detail');
        const label = element('strong', '', (index + 1) + '. ' + source.name);
        label.title = source.name;
        detail.append(label, element('span', 'muted', source.width + ' × ' + source.height));
        const actions = element('div', 'pdf-compose-actions');
        const up = button(local('上移', 'Move up') + ' · ' + source.name, () => move(index, -1), 'arrow-up');
        const down = button(local('下移', 'Move down') + ' · ' + source.name, () => move(index, 1), 'arrow-down');
        const remove = button(local('移除此页', 'Remove page') + ' · ' + source.name, () => {
          sources.splice(index, 1);
          paint();
          add.focus();
        }, 'x');
        up.disabled = Boolean(request) || index === 0;
        down.disabled = Boolean(request) || index === sources.length - 1;
        remove.disabled = Boolean(request);
        actions.append(up, down, remove);
        row.append(preview, detail, actions);
        return row;
      }));
      const busy = Boolean(request);
      for (const control of [name, paper, margin]) control.disabled = busy;
      orientation.disabled = busy || paper.value === 'image';
      dpi.disabled = busy || paper.value !== 'image';
      create.disabled = busy || !sources.length;
      add.disabled = busy || sources.length >= limit;
      list.setAttribute('aria-busy', String(busy));
      if (!busy) status.textContent = String(sources.length) + (sources.length === 1 ? local(' 页', ' page') : local(' 页', ' pages'));
    }

    async function convert() {
      if (request || !sources.length) return;
      if (!name.value.trim() || !margin.reportValidity() || paper.value === 'image' && !dpi.reportValidity()) return;
      const configured = options();
      const current = new AbortController();
      request = current;
      paint();
      status.textContent = local('正在生成 PDF', 'Creating PDF');
      try {
        const { id: asset } = readScanId(await app.api('document.scanCreate', {
          ...scope, name: name.value.trim(), sources: sources.map(({ path, version }) => ({ path, version })),
          options: { ...configured, dpi: paper.value === 'image' ? configured.dpi : 150 },
        }, current.signal));
        const document = readScan(await app.api('document.open', { ...scope, resource: asset }, current.signal));
        current.signal.throwIfAborted();
        dialog.close();
        // A ribbon invocation passes the source tab as owner. Inherit only its
        // session scope so the new resource cannot be replaced by the source.
        app.open({ type: 'document', name: document.name, resource: document.id, ...optionalField('workspaceId', workspace),
          ...optionalField('sessionId', owner.sessionId), ...optionalField('homeWorkspaceId', owner.homeWorkspaceId) });
      } catch (error) {
        if (!current.signal.aborted) {
          request = undefined;
          paint();
          status.textContent = error instanceof Error ? error.message : String(error);
        }
      } finally {
        if (request === current) request = undefined;
      }
    }

    for (const control of [paper, orientation, dpi, margin]) control.addEventListener('change', paint);
    dialog.addEventListener('close', () => { request?.abort(); dialog.remove(); }, { once: true });
    document.body.append(dialog);
    dialog.showModal();
    paint();
  }
}
