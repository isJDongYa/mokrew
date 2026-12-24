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
import { list as arrayOf, either, choice, shape, text as stringCheck, flag, reader } from '@mokrew/contracts/response-checks';
import type { SlideCommand } from './slide-command.js';
import { itemAt, numeric as number, object as obj, records as list, stringValue as text, type Fields } from '@mokrew/contracts/field-values';
import { captureDocumentRevision, type OutputHost } from '@mokrew/document/ui/document-output';
import type { OfficeFile } from '@mokrew/document/ui/office-workbench';
import type { Workbench } from '@mokrew/growth.web/ui/web';
import { button, element } from '@mokrew/workbench/ui/elements';
import { officeLabel, type Caption } from '@mokrew/workbench/ui/values';
import { openSlideImportPicker } from './slide-insert-pickers.js';
import { compareSlideText } from './slide-local-review.js';
import type { createPresentationMedia } from './slide-media-frame.js';
import { slideTitle } from './slide-navigation.js';
import type { SlideAssetScope } from './slide-resources.js';
import { readSlideSource } from './slide-source-preview.js';

interface SlideFileHost extends Pick<OutputHost, 'lifetime' | 'document'> {
  app: Workbench;
  signal: AbortSignal;
  deck: Fields;
  page: Fields;
  position: number;
  revision: number;

  target: { check(): void; restoreFocus(acceptSelection?: boolean): void };
  choose(label: Caption, anchor: HTMLElement, extensions: readonly string[], run: (file: OfficeFile) => Promise<void>): void;
  read: Parameters<typeof readSlideSource>[0];
  assets: ReturnType<typeof createPresentationMedia>['resources']['assets'];
  render(deck: Fields, page: Fields, work: SlideAssetScope): HTMLElement;
  select(page: number, id: string): void;
  apply(command: SlideCommand): Promise<void>;
  insert(command: SlideCommand): Promise<boolean>;
}

export function openSlideSource(anchor: HTMLElement, kind: 'comparison' | 'design' | 'template' | 'slides', host: SlideFileHost) {
  const { choose, target } = host;
  const local = (caption: Caption) => officeLabel(host.app, caption);
  const title: Caption = kind === 'comparison' ? ['选择对照演示文稿', 'Choose comparison presentation']
    : kind === 'design' ? ['选择本机演示文稿或模板', 'Choose presentation or template']
      : kind === 'template' ? ['选择本机演示模板', 'Choose local presentation template'] : ['选择源演示文稿', 'Choose source presentation'];
  const version = captureDocumentRevision(host, local(['文稿已修改，请重新选择', 'Choose a file again after editing']));
  const check = () => {
    version.check();
    target.check();
  };
  choose(title, anchor, kind === 'design' ? ['pptx', 'potx'] : [kind === 'template' ? 'potx' : 'pptx'], async file => {
    check();
    if (kind === 'comparison') return showComparison(host, file, check, version);
    if (kind === 'design') return showDesign(host, file, check);
    return showImport(host, file, check);
  });
}

async function showComparison(host: SlideFileHost, file: OfficeFile, check: () => void,
    version: ReturnType<typeof captureDocumentRevision>) {
  const { app, read, deck } = host;
  const { signal } = version;
  const changed = officeLabel(app, ['文稿已更新，请重新比对', 'The presentation changed. Compare it again.']);
  const source = await readSlideSource(read, file.base64, { reviewComparison: true }, signal);
  let paged = false;
  try {
    check();
    const { content } = source;
    source.checkComparison(version.check, changed);
    const comparison = obj(content.comparison);
    const dialog = compareSlideText(app, deck, obj(content.presentation), file.name, signal, (page, id) => {
      try { check() } catch { return app.alert(changed) }
      host.select(page, id);
    }, comparison, async offset => {
      check();
      const { snapshot } = obj(comparison.current);
      const { snapshot: baseline } = obj(comparison.baseline);
      if (typeof snapshot !== 'string' || typeof baseline !== 'string') throw new Error(changed);
      const next = await source.compare(offset, snapshot, baseline);
      check();
      return obj(next.comparison);
    });
    if (obj(comparison.differences).nextOffset !== undefined) {
      dialog.addEventListener('close', source.release, { once: true });
      paged = true;
    }
  } finally {
    if (!paged) source.release();
  }
}

async function showDesign(host: SlideFileHost, file: OfficeFile, check: () => void) {
  const { app, target, deck, revision } = host;
  const local = (caption: Caption) => officeLabel(app, caption);
  const title = local(['从文件套用主题', 'Apply theme from file']);
  const dialog = element('dialog', 'office-dependency-bundle pptx-theme-source');
  dialog.setAttribute('aria-label', title);
  const header = element('header');
  header.append(element('strong', '', title), button(app.tr('close'), () => dialog.close(), 'x'));
  const body = element('div', 'office-dependency-bundle-assets');
  const controls = element('div', 'pptx-assembly-controls');
  const masters = element('select');
  masters.setAttribute('aria-label', local(['来源母版', 'Source master']));
  const range = element('select');
  range.setAttribute('aria-label', local(['应用范围', 'Apply to']));
  range.add(new Option(local(['当前幻灯片', 'Current slide']), 'page'));
  range.add(new Option(local(['使用当前母版的页面', 'Slides using this master']), 'master'));
  range.add(new Option(local(['整份文稿', 'All slides']), 'all'));
  controls.append(masters, range);
  const explanation = element('p', 'muted', local([
    '沿用来源母版的背景、配色和字体，依次匹配同名和同类型版式。所选页将恢复继承背景和母版配色。',
    'Use the source background, colours and fonts. Layouts match by name and type. Selected slides inherit the new background and colour mapping.',
  ]));
  const samples = element('div', 'pptx-theme-source-preview');
  const status = element('output');
  status.setAttribute('aria-live', 'polite');
  let work: AbortController | undefined;
  const readSourceChanges = reader(arrayOf(either(
    shape({ kind: choice('presentation.setSlideLayout'), slideId: stringCheck, layoutPartPath: stringCheck, resetColorMap: flag }),
    shape({ kind: choice('presentation.setSlideBackground'), slideId: stringCheck, background: choice(null) }),
    shape({ kind: choice('presentation.setSlideMasterShapes'), slideId: stringCheck, showMasterShapes: flag }),
  )), 'PPTX source theme');
  let pending: SlideCommand[] = [];
  const close = () => dialog.close();
  let applying = false;
  const apply = button(local(['应用主题', 'Apply theme']), () => app.act(async () => {
    if (!pending.length || apply.disabled) return;
    applying = true;
    apply.disabled = range.disabled = masters.disabled = true;
    try {
      check();
      await host.apply({
        kind: 'document.batch', commands: [
          { kind: 'presentation.importSlides', theme: 'source', mastersOnly: true, dataBase64: file.base64 }, ...pending,
        ]
      });
      close();
    } catch (error) {
      status.textContent = error instanceof Error ? error.message : String(error);
      applying = apply.disabled = range.disabled = masters.disabled = false;
    }
  }), undefined, 'primary-button');
  const footer = element('footer');
  footer.append(status, button(app.tr('cancel'), close), apply);
  body.append(controls, explanation, samples);
  dialog.append(header, body, footer);
  const refresh = async () => {
    work?.abort();
    pending = [];
    const controller = work = new AbortController();
    const signal = AbortSignal.any([controller.signal, host.signal]);
    apply.disabled = true;
    samples.replaceChildren();
    status.textContent = local(['正在预览…', 'Preparing preview…']);
    try {
      check();
      const source = await readSlideSource(host.read, file.base64, {
        designFor: host.page.id, scope: range.value, masterIndex: Number(masters.value) || 0,
      }, signal);
      const { content } = source;
      signal.throwIfAborted();
      check();
      if (!masters.options.length) list(content.masters).forEach((source, index) => {
        masters.add(new Option(text(source.name) || text(source.theme) || String(index + 1), String(index)));
      });
      for (const [next, label] of [[false, local(['套用前', 'Before'])], [true, local(['套用后', 'After'])]] as const) {
        const page = next ? obj(content.page) : host.page;
        const side = element('section');
        const assets = host.assets(signal, revision, undefined, next ? source.resource(signal) : undefined);
        side.append(element('strong', '', label), host.render(deck, page, assets));
        samples.append(side);
        await assets.ready();
        signal.throwIfAborted();
      }
      check();
      pending = readSourceChanges(content.changes);
      status.textContent = number(content.count) + local([' 页', ' slides']);
      apply.disabled = !pending.length;
    } catch (error) {
      if (!signal.aborted) status.textContent = error instanceof Error ? error.message : String(error);
    }
  };
  range.onchange = masters.onchange = () => {
    if (!applying) void refresh();
  };
  host.signal.addEventListener('abort', close, { once: true });
  dialog.onclose = () => {
    work?.abort(); host.signal.removeEventListener('abort', close);
    dialog.remove(); target.restoreFocus(true);
  };
  window.document.body.append(dialog);
  dialog.showModal();
  await refresh();
}

async function showImport(host: SlideFileHost, file: OfficeFile, check: () => void) {
  const { app, target, revision, position, signal, read } = host;
  const local = (caption: Caption) => officeLabel(app, caption);
  const destination = slideTitle(host.page);
  const { content, resource, release } = await readSlideSource(read, file.base64, { position }, signal);
  const base = obj(content.presentation);
  const pages = list(base.slides);
  const matches = list(content.layoutMatches);
  try {
    check();
    if (!pages.length) throw new Error(local(['所选演示文稿没有可插入的幻灯片', 'The selected presentation has no slides to insert']));
    openSlideImportPicker(app, {
      source: file.name,
      destination: local([`插入到第 ${position} 页之后`, `Insert after slide ${position}`]) + (destination ? ' · ' + destination : ''),
      pages: pages.map((page, index) => {
        const match = matches[index] ?? {};
        const label = (entry: Fields) => text(entry.name) || text(entry.type) || '—';
        const from = label(obj(match.source)), to = label(obj(match.target));
        const unmatched = number(match.unmatched);
        const warning = !match.target ? local(['没有目标版式', 'No destination layout']) :
          unmatched ? local([unmatched + ' 个占位符未匹配', unmatched + ' unmatched placeholders']) :
            match.reason === 'fallback' ? local(['使用备用版式', 'Fallback layout']) : '';
        return {
          title: slideTitle(page), hidden: page.hidden === true, sourceLayout: from,
          destinationLayout: [from + ' → ' + to, warning].filter(Boolean).join(' · ')
        };
      }),
      signal,
      render: (index, frame, signal) => {
        const item = itemAt(pages, index);
        const work = host.assets(signal, revision, undefined, resource(signal));
        const paper = host.render(base, item, work);
        paper.setAttribute('aria-hidden', 'true');
        frame.append(paper);
        void work.ready().catch(() => { });
      },
      apply: async (slideNumbers, theme) => {
        check();
        const changed = await host.insert({
          kind: 'presentation.importSlides', position, slideNumbers,
          theme, dataBase64: file.base64
        });
        if (!changed) throw new Error(local(['未能插入所选幻灯片', 'The selected slides could not be inserted']));
      },
      closed: () => { release(); target.restoreFocus() },
    });
  } catch (error) { release(); throw error }
}
