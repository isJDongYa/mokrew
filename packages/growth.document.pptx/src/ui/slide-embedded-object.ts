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
import { choice, either, finite, list as checkedList, reader, shape as fields, text as checkText } from '@mokrew/contracts/response-checks';
import type { SlideCommand } from './slide-command.js';
import { object as obj, records as list, stringValue as text, type Fields } from '@mokrew/contracts/field-values';
import { downloadFile, safeFilename } from '@mokrew/workbench/ui/download';
import { button, element } from '@mokrew/workbench/ui/elements';
import { pointerSurfaceDeactivated } from '@mokrew/workbench/ui/pointer-gesture';
import { decodeBase64, officeLabel, type Caption } from '@mokrew/workbench/ui/values';
import type { Workbench } from '@mokrew/growth.web/ui/web';
import { slideGroupTarget } from './slide-canvas-controls.js';

const readCells = reader(checkedList(fields({
  sheet: checkText, cell: checkText, value: either(checkText, finite, choice(null)), writable: choice(true),
})), 'PPTX workbook values');

interface SlideAttachment {
  app: Workbench;
  anchor: HTMLElement;
  surface: HTMLElement;
  page: Fields;
  shape: Fields;
  signal: AbortSignal;
  isCurrent(): boolean;
  session(): { mode: string } | undefined;
  activate(): void;
  get(fields: Fields, signal: AbortSignal): Promise<{ content: Fields }>;
  apply(command: SlideCommand): Promise<void>;
}

export function mountSlideEmbeddedObject(options: SlideAttachment): void {
  const { anchor, signal } = options;
  anchor.setAttribute('aria-haspopup', 'dialog');
  anchor.addEventListener('dblclick', event => {
    if (slideGroupTarget(anchor, event.altKey) !== anchor) return;
    event.preventDefault();
    event.stopPropagation();
    openAttachment(options);
  }, { signal });
  anchor.addEventListener('keydown', event => {
    if (event.target !== anchor || event.key !== 'Enter' || event.isComposing || event.repeat) return;
    event.preventDefault();
    event.stopImmediatePropagation();
    openAttachment(options);
  }, { signal });
}

function openAttachment({ app, anchor, surface, page, shape, signal, isCurrent, session, activate, get, apply }: SlideAttachment): void {
  if (signal.aborted || !anchor.isConnected || !isCurrent()) return;
  const local = (caption: Caption) => officeLabel(app, caption);
  const embedded = obj(shape.embeddedObject);
  const linked = embedded.kind === 'linked';
  const target = text(embedded.externalTarget);
  const hasSource = !linked && typeof embedded.byteLength === 'number';
  const caption = text(embedded.name || shape.name) || local(['嵌入对象', 'Embedded object']);
  const panel = element('div', 'menu office-slide-embedded-panel');
  panel.setAttribute('aria-label', caption);
  panel.append(element('strong', '', caption));
  const reason = linked ? target
    ? local(['此对象引用外部文件。复制地址后可在对应应用中打开。', 'This object refers to an external file. Copy its address to open it in the corresponding app.'])
    : local(['找不到此链接对象的文件地址。', 'The file address for this linked object is unavailable.'])
    : hasSource
      ? local(['画布只能显示此 OLE 对象的预览。下载附件后可在对应应用中打开。', 'The canvas can display a preview of this OLE object. Download its attachment to open it in the corresponding app.'])
      : local(['文稿中找不到嵌入源文件。', 'The embedded source file is missing from this presentation.']);
  panel.append(element('p', '', reason));
  const actions = element('div', 'office-slide-embedded-actions');
  const lifetime = new AbortController();
  if (hasSource) actions.append(button(local(['下载附件', 'Download attachment']), () => app.act(async () => {
    const { content } = await get({ view: 'presentation-attachment', slideId: text(page.id), shapeId: text(shape.id) }, lifetime.signal);
    lifetime.signal.throwIfAborted();
    const bytes = decodeBase64(text(content.base64));
    downloadFile(new Blob([bytes], { type: 'application/octet-stream' }), safeFilename(text(content.name), 'attachment.bin'));
  })));
  const current = session();
  if (current?.mode === 'edit' && embedded.editableWorkbook && !obj(shape.locks).noSelect) {
    const picker = element('select', 'office-select');
    picker.setAttribute('aria-label', local(['嵌入单元格', 'Embedded cell']));
    const input = window.document.createElement('input');
    input.setAttribute('aria-label', local(['单元格新值', 'New cell value']));
    const note = element('p');
    const controls = element('div', 'office-slide-embedded-actions');
    let snapshotId: string | undefined;
    let cells: ReturnType<typeof readCells> = [];
    let offset = 0;
    function select() {
      const item = cells[picker.selectedIndex];
      input.type = typeof item?.value === 'number' ? 'number' : 'text';
      input.step = 'any';
      input.value = String(item?.value ?? '');
      input.disabled = submit.disabled = !item;
    }
    picker.addEventListener('change', select);
    const submit = button(local(['应用数据', 'Apply value']), () => app.act(async () => {
      const item = cells[picker.selectedIndex];
      if (!item || current !== session() || !isCurrent() || lifetime.signal.aborted) return;
      const numeric = typeof item.value === 'number';
      if (numeric && !Number.isFinite(input.valueAsNumber)) throw new Error(local(['请输入有效数字', 'Enter a valid number']));
      const change = { sheet:item.sheet, cell:item.cell, expected:item.value, value:numeric ? input.valueAsNumber : input.value };
      await apply({ kind: 'presentation.setEmbeddedWorkbookCells',
        slideId:text(page.id), shapeId:text(shape.id), changes:[change] });
      close();
    }));
    const back = button(local(['上一组', 'Previous cells']), () => app.act(() => load(offset - 64)));
    const next = button(local(['下一组', 'Next cells']), () => app.act(() => load(offset + 64)));
    controls.append(back, next, submit);
    async function load(start: number) {
      const selector = { scope:'shape', slideId:text(page.id), shapeId:text(shape.id), detail:true, offset:start, limit:64, snapshot:snapshotId };
      const {content} = await get({view:'pptx-agent-ast', selector}, lifetime.signal);
      lifetime.signal.throwIfAborted();
      snapshotId = typeof content.snapshot === 'string' ? content.snapshot : undefined;
      const object = obj(obj(obj(content.pptx).shape).embeddedObject);
      const data = obj(obj(object.workbook).cells);
      cells = readCells(list(data.items).filter(item => item.writable));
      offset = start;
      back.disabled = start === 0;
      next.disabled = data.nextOffset === undefined;
      note.textContent = local(['预览显示修改处附近的值，公式由表格软件重新计算。', 'The preview shows nearby values. Recalculate formulas in the spreadsheet application.'])
        + ' ' + (start + 1) + '–' + Math.min(start + 64, Number(data.total)) + ' / ' + data.total;
      picker.replaceChildren(...cells.map(item => new Option(String(item.sheet) + '!' + item.cell + '  ' + String(item.value).slice(0,48))));
      if (!cells.length) picker.append(new Option(local(['本组无可编辑值', 'No editable values in this group'])));
      select();
      picker.focus();
    }
    const edit = button(local(['编辑嵌入数据', 'Edit workbook values']), () => app.act(async () => {
      edit.disabled = true;
      try {
        await load(0);
        actions.before(note);
        actions.before(picker, input, controls);
        edit.remove();
        picker.focus();
      } finally { edit.disabled = false; }
    }));
    actions.append(edit);
  }
  if (linked && target) actions.append(button(local(['复制源地址', 'Copy source address']), () => app.act(async () => {
    await navigator.clipboard.writeText(target);
    close();
  })));
  actions.append(button(local(['关闭', 'Close']), () => close()));
  panel.append(actions);
  // Let the popup observe its content after the asynchronous workbook
  // controls are mounted, including when the initial panel was shorter.
  const content=element('div','office-slide-embedded-content');
  content.append(...Array.from(panel.childNodes));
  panel.append(content);
  activate();
  anchor.focus({ preventScroll: true });
  anchor.dataset.slideEmbeddedOpen = '';
  const close = app.popups.dialog(anchor, panel, () => {
    delete anchor.dataset.slideEmbeddedOpen;
    lifetime.abort();
    if (!signal.aborted && anchor.isConnected && isCurrent() && panel.contains(window.document.activeElement))
      anchor.focus({ preventScroll: true });
  });
  surface.addEventListener(pointerSurfaceDeactivated, close, { once: true, signal: lifetime.signal });
  signal.addEventListener('abort', close, { once: true, signal: lifetime.signal });
}
