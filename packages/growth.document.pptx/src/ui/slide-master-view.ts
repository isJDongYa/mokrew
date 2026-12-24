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
import type { SlideCommand, SlidePatch } from './slide-command.js';
import { trackPointer } from '@mokrew/workbench/ui/pointer-gesture';
import { configureHandoutGrid } from './slide-handout-layout.js';
import { button, cursor, element } from '@mokrew/workbench/ui/elements';
import { omitUndefined, itemAt, isList, numeric, object, records, stringValue } from '@mokrew/contracts/field-values';
import { officeLabel } from '@mokrew/workbench/ui/values';
import type { Caption } from '@mokrew/workbench/ui/values';
import type { Fields } from '@mokrew/contracts/field-values';
import type { OfficeField, OfficeOption, OfficeTab, OfficeTools } from '@mokrew/document/ui/office-ribbon';
import { navigationItem } from '@mokrew/document/ui/office-workbench';
import type { OfficeView } from '@mokrew/document/ui/office-workbench';
import { slideTitle } from './slide-navigation.js';
import type { Workbench } from '@mokrew/growth.web/ui/web';

const emuPerPoint = 12700;
const boundsLabels: [string, Caption][] = [
  ['x', ['左（pt）', 'Left (pt)']], ['y', ['上（pt）', 'Top (pt)']],
  ['width', ['宽（pt）', 'Width (pt)']], ['height', ['高（pt）', 'Height (pt)']],
];
const fontLabels: [string, Caption][] = [
  ['majorLatin', ['标题西文字体', 'Heading Latin font']], ['minorLatin', ['正文西文字体', 'Body Latin font']],
  ['majorEastAsian', ['标题东亚文字体', 'Heading East Asian font']], ['minorEastAsian', ['正文东亚文字体', 'Body East Asian font']],
  ['majorComplexScript', ['标题复杂文字体', 'Heading complex script font']], ['minorComplexScript', ['正文复杂文字体', 'Body complex script font']],
];
const placeholderTypes: readonly OfficeOption[] = [
  ['title', ['标题', 'Title']], ['body', ['正文', 'Text']], ['obj', ['内容', 'Content']],
  ['pic', ['图片', 'Picture']], ['chart', ['图表', 'Chart']], ['tbl', ['表格', 'Table']],
  ['dgm', ['图示', 'Diagram']], ['media', ['媒体', 'Media']], ['ctrTitle', ['居中标题', 'Centered title']],
  ['subTitle', ['副标题', 'Subtitle']], ['dt', ['日期', 'Date']], ['ftr', ['页脚', 'Footer']],
  ['sldNum', ['页码', 'Slide number']], ['hdr', ['页眉', 'Header']], ['clipArt', ['剪贴画', 'Clip art']],
  ['sldImg', ['幻灯片图像', 'Slide image']],
];

const insertTypes: readonly [string, Caption, boolean?][] = [
  ['obj', ['内容', 'Content']], ['obj', ['竖排内容', 'Vertical content'], true],
  ['body', ['文本', 'Text']], ['body', ['竖排文本', 'Vertical text'], true],
  ['pic', ['图片', 'Picture']], ['chart', ['图表', 'Chart']], ['tbl', ['表格', 'Table']],
  ['media', ['媒体', 'Media']], ['dgm', ['SmartArt 图形', 'SmartArt graphic']],
];
export type SlideMasterSelection = {
  partPath: string;
  shapeId?: string;
  insert?: (type: string, vertical?: boolean) => void;
  preview?: (card?: HTMLElement) => void;
  background?: () => void;
};
export type SlideMasterKind = 'slide' | 'notes' | 'handout';

function masterLayouts(presentation: Fields, master: Fields): Fields[] {
  const order = isList(master.layoutPartPaths) ? master.layoutPartPaths : [];
  const byPart = new Map(records(presentation.layouts).map(layout => [layout.partPath, layout]));
  return order.map(part => byPart.get(part)).filter((layout): layout is Fields => Boolean(layout));
}

function designTarget(presentation: Fields, selection: SlideMasterSelection) {
  const notesMasters = records(presentation.notesMasters);
  const handoutMasters = records(presentation.handoutMasters);
  const notes = notesMasters.find(part => part.partPath === selection.partPath);
  const handout = handoutMasters.find(part => part.partPath === selection.partPath);
  const kind: SlideMasterKind = notes ? 'notes' : handout ? 'handout' : 'slide';
  const auxiliary = notes ?? handout;
  const masters = auxiliary ? notes ? notesMasters : handoutMasters : records(presentation.masters);
  const layout = records(presentation.layouts).find(part => part.partPath === selection.partPath);
  const master = masters.find(part => part.partPath === (layout ? object(layout.master).partPath : selection.partPath)) ?? masters[0];
  const part = layout ?? master;
  const placeholder = records(part?.effectiveElements ?? part?.elements).find(shape => String(shape.id) === selection.shapeId && shape.placeholder);
  return { masters, master, layout, part, placeholder, kind };
}

export function mountSlideMasterView(app: Workbench, presentation: Fields, nav: HTMLElement, target: HTMLElement,
  selection: SlideMasterSelection, tools: OfficeTools<SlideCommand>, signal: AbortSignal, render: (item: Fields) => HTMLElement,
  navigate: (partPath: string) => void, selectPlaceholder: (shapeId: string | undefined) => void): void {
  const { masters, master, layout, part, kind } = designTarget(presentation, selection);
  const local = (caption: Caption) => officeLabel(app, caption);
  const items = element('div', 'office-master-nav');
  items.setAttribute('role', 'tree');
  items.setAttribute('aria-label', local(['母版和版式', 'Masters and layouts']));
  const rows: HTMLButtonElement[] = [];
  const parents = new Map<HTMLButtonElement, HTMLButtonElement>();
  for (const [index, owner] of masters.entries()) {
    const append = (item: Fields, prefix: string, parent?: HTMLButtonElement) => {
      const row = navigationItem(stringValue(item.name), prefix, () => navigate(stringValue(item.partPath)));
      row.dataset.masterPart = stringValue(item.partPath);
      row.dataset.masterKind = parent ? 'layout' : kind === 'slide' ? 'master' : kind;
      row.setAttribute('role', 'treeitem');
      if (kind === 'slide') row.addEventListener('contextmenu', event => {
        event.preventDefault();
        event.stopPropagation();
        const path = stringValue(item.partPath);
        const point = cursor(event);
        if (selection.partPath !== path) navigate(path);
        const referenced = records(presentation.slides).filter(slide =>
          object(parent ? slide.layout : slide.master).partPath === path);
        const entry = (caption: Caption, id: string, disabled = false) => ({
          label: local(caption), disabled,
          run: () => {
            const scope = nav.closest('.office-workbench') ?? nav.closest('.document-panel') ?? document;
            const control = scope.querySelector<HTMLButtonElement>('.document-ribbon:not([hidden]) [data-office-command-id="' + id + '"]');
            if (control && !control.disabled) control.click();
          },
        });
        const remove = entry(parent ? ['删除版式', 'Delete layout'] : ['删除母版', 'Delete master'],
          parent ? 'Delete layout' : 'Delete master', Boolean(referenced.length));
        const layouts = masterLayouts(presentation, owner);
        app.popups.menu(point, [
          entry(['插入母版', 'Insert master'], 'Add master'),
          entry(['插入版式', 'Insert layout'], 'Add layout'),
          omitUndefined({ ...remove, disabledReason: referenced.length ? local([referenced.length + ' 页正在使用', 'Used by ' + referenced.length + ' slides']) : undefined }),
          entry(['重命名', 'Rename'], parent ? 'Rename layout' : 'Rename master'),
          { ...entry(['保留母版', 'Preserve master'], 'Preserve master', Boolean(parent)), checked: owner.preserve === true,
            checkedRole: 'menuitemcheckbox' },
          { label: local(['母版版式', 'Master layouts']), disabled: !layouts.length,
            children: layouts.map(value => ({ label: stringValue(value.name) || stringValue(value.partPath),
              run: () => navigate(stringValue(value.partPath)), checked: item.partPath === value.partPath })), run() {} },
          entry(['插入占位符', 'Insert placeholder'], 'Insert placeholder', !parent),
          entry(['设置背景格式', 'Format background'], 'Format background'),
        ]);
      });
      row.setAttribute('aria-level', parent ? '2' : '1');
      if (item.partPath === part?.partPath) row.setAttribute('aria-current', 'page');
      row.tabIndex = item.partPath === part?.partPath ? 0 : -1;
      if (parent) parents.set(row, parent);
      rows.push(row);
      items.append(row);
      return row;
    };
    const parent = append(owner, String(index + 1));
    for (const [order, child] of masterLayouts(presentation, owner).entries()) append(child, String(order + 1), parent);
  }
  items.addEventListener('keydown', event => {
    if (event.isComposing || event.altKey || event.ctrlKey || event.metaKey || event.shiftKey
      || !(event.target instanceof HTMLButtonElement)) return;
    const row = event.target;
    const index = rows.indexOf(row);
    if (index < 0) return;
    const step = event.key === 'ArrowUp' ? -1 : event.key === 'ArrowDown' ? 1 : 0;
    const next = step ? rows[index + step] : event.key === 'Home' ? rows[0] : event.key === 'End' ? rows.at(-1)
      : event.key === 'ArrowLeft' ? parents.get(row) : event.key === 'ArrowRight' && parents.get(itemAt(rows, index + 1)) === row ? rows[index + 1] : undefined;
    if (!next) return;
    event.preventDefault();
    event.stopPropagation();
    row.tabIndex = -1;
    next.tabIndex = 0;
    next.focus();
  });
  nav.append(items);
  if (!part) return;
  const inheritedElements = layout && layout.showMasterShapes !== false ? records(master?.elements).filter(shape => !shape.placeholder) : [];
  const scheme = object(part.headerFooter);
  const renderedElements = records(part.effectiveElements ?? part.elements).filter(shape => !shape.hidden && scheme[stringValue(object(shape.placeholder).type)] !== false);
  const size = object(kind === 'slide' ? presentation.slideSize : presentation.notesSize);
  const width = numeric(size.width) || (kind === 'slide' ? 12_192_000 : 6_858_000);
  const height = numeric(size.height) || (kind === 'slide' ? 6_858_000 : 9_144_000);
  const paper = render({ ...part, width, height, elements: renderedElements, inheritedElements, background: part.background ?? master?.background });
  paper.classList.add('office-master-paper');
  paper.dataset.masterCanvas = kind;
  const captions: Record<SlideMasterKind, Caption> = {
    slide: layout ? ['版式画布', 'Layout canvas'] : ['母版画布', 'Master canvas'],
    notes: ['备注母版画布', 'Notes master canvas'],
    handout: ['讲义母版画布', 'Handout master canvas'],
  };
  paper.setAttribute('aria-label', local(captions[kind]));
  if (kind === 'handout') {
    const count = numeric(object(part.printLayout).count) || 6;
    const thumbnails = element('div', 'office-handout-master-layout');
    const slideSize = object(presentation.slideSize);
    configureHandoutGrid(thumbnails, count, numeric(slideSize.width) || 12_192_000, numeric(slideSize.height) || 6_858_000,
      object(part.printLayout).order);
    for (const slide of records(presentation.slides).filter(slide => slide.hidden !== true).slice(0, count)) {
      thumbnails.append(render({ ...slide, paperThumbnail: true }));
    }
    paper.append(thumbnails);
  }
  const stage = element('div', 'office-master-stage');
  let sample: HTMLElement | undefined;
  selection.background = () => {
    const paint = object(object(part.background ?? master?.background).fill);
    const initial = stringValue(paint.color) || '#ffffff';
    app.form(paper.getBoundingClientRect(), [
      { id: 'style', label: local(['背景填充', 'Background fill']), value: 'solid', options: [
        { value: 'solid', label: local(['纯色', 'Solid']) }, { value: 'gradient', label: local(['渐变', 'Gradient']) },
        { value: 'pattern', label: local(['图案', 'Pattern']) },
      ] },
      { id: 'color', label: local(['背景颜色', 'Background color']), type: 'color', value: initial },
      { id: 'end', label: local(['渐变终点或图案底色', 'Gradient end or pattern base']), type: 'color', value: '#ffffff' },
    ], values => tools.dispatch({ kind: 'presentation.setSlideBackground',
      ...(layout ? { layoutPartPath: stringValue(part.partPath) } : { masterPartPath: stringValue(part.partPath) }),
      background: values.style === 'gradient' ? { kind: 'gradient', angle: 90,
        stops: [{ position: 0, color: stringValue(values.color) }, { position: 1, color: stringValue(values.end) }] }
        : values.style === 'pattern' ? { kind: 'pattern', preset: 'pct20',
          foreground: { color: stringValue(values.color) }, background: { color: stringValue(values.end) } }
        : { kind: 'solid', color: stringValue(values.color) },
    }), local(['确定', 'OK']), undefined, { label: local(['设置背景格式', 'Format background']) });
  };
  selection.preview = card => {
    sample?.remove();
    sample = card;
    if (card && !signal.aborted) {
      card.classList.add('office-master-preview');
      card.setAttribute('aria-hidden', 'true');
      paper.append(card);
    }
  };
  stage.append(paper);
  target.append(stage);
  if (!layout && kind === 'slide') return;
  if (layout) {
    selection.insert = (type, vertical) => {
      if (signal.aborted || !paper.isConnected) return;
      const layer = element('div', 'office-master-draw-layer');
      layer.tabIndex = -1;
      layer.dataset.placeholderTool = type;
      const draft = element('div', 'office-master-draw-preview');
      layer.append(draft);
      paper.querySelector('.office-master-draw-layer')?.remove();
      paper.append(layer);
      layer.focus({ preventScroll: true });
      layer.addEventListener('keydown', event => {
        if (event.key !== 'Escape') return;
        event.preventDefault();
        event.stopPropagation();
        layer.remove();
      });
      layer.addEventListener('pointerdown', start => {
        if (start.button || !start.isPrimary) return;
        start.preventDefault();
        const frame = paper.getBoundingClientRect();
        const x = (event: PointerEvent) => Math.min(width, Math.max(0, Math.round((event.clientX - frame.left) * width / frame.width)));
        const y = (event: PointerEvent) => Math.min(height, Math.max(0, Math.round((event.clientY - frame.top) * height / frame.height)));
        const rectangle = (to: PointerEvent) => ({
          x: Math.min(x(start), x(to)), y: Math.min(y(start), y(to)),
          width: Math.abs(x(to) - x(start)), height: Math.abs(y(to) - y(start)),
        });
        trackPointer(start, signal, (to, preview) => preview(() => {
          const area = rectangle(to);
          Object.assign(draft.style, { left: area.x / width * 100 + '%', top: area.y / height * 100 + '%',
            width: area.width / width * 100 + '%', height: area.height / height * 100 + '%' });
        }), to => {
          const active = layer.isConnected;
          layer.remove();
          if (!active || !to || signal.aborted) return;
          const bounds = rectangle(to);
          if (bounds.width < width * 4 / frame.width || bounds.height < height * 4 / frame.height) return;
          app.act(() => tools.dispatch({ kind: 'presentation.addLayoutPlaceholder', layoutPartPath: stringValue(layout.partPath),
            type, ...(vertical ? { vertical } : {}), bounds }));
        });
      });
    };
  }
  for (const shape of renderedElements.filter(shape => shape.placeholder)) {
    const id = String(shape.id);
    const placeholder = object(shape.placeholder);
    const position = object(shape.bounds);
    const sizeValue = numeric(position.width) * numeric(position.height);
    const title = placeholderTypes.find(([type]) => type === placeholder.type)?.[1] ?? ['占位符', 'Placeholder'];
    const label = local(title) + ' · ' + stringValue(shape.name);
    const select = button(label, () => {
      for (const other of paper.querySelectorAll<HTMLButtonElement>('.office-master-placeholder')) other.setAttribute('aria-pressed', String(other === select));
      selectPlaceholder(id);
    }, undefined, 'office-master-placeholder');
    select.replaceChildren(element('span', 'office-master-placeholder-label', local(title)));
    if (placeholder.orientation === 'vert') select.style.writingMode = 'vertical-rl';
    select.dataset.placeholderId = id;
    select.dataset.placeholderType = stringValue(placeholder.type);
    select.setAttribute('aria-pressed', String(selection.shapeId === id));
    if (sizeValue) {
      Object.assign(select.style, {
        left: numeric(position.x) / width * 100 + '%', top: numeric(position.y) / height * 100 + '%',
        width: numeric(position.width) / width * 100 + '%', height: numeric(position.height) / height * 100 + '%',
      });
    } else {
      select.classList.add('office-master-placeholder-positionless');
    }
    paper.append(select);
  }
  paper.addEventListener('click', event => {
    if (!(event.target instanceof Element) || event.target.closest('.office-master-placeholder')) return;
    for (const select of paper.querySelectorAll('.office-master-placeholder')) select.setAttribute('aria-pressed', 'false');
    selectPlaceholder(undefined);
  });
}

export function slideMasterRibbon(view: OfficeView<SlideCommand>, presentation: Fields, selection: SlideMasterSelection,
  close: () => void, exportBackground: (part: Fields) => Promise<void>, preview: (command?: SlidePatch) => void): OfficeTab[] {
  const tools = view.tools;
  // Build only from master commands. Normal-slide callbacks and their pinned shortcuts must
  // never survive the change of editing context.
  const withTabs = (special: OfficeTab): OfficeTab[] => {
    const closeGroup = special.groups.at(-1);
    if (!closeGroup) return [special];
    const groups = special.groups.slice(0, -1);
    const disabled = (caption: Caption, glyph: string) => {
      const control = tools.command(caption, glyph, undefined);
      control.title = tools.label(['请先关闭母版视图', 'Close master view to use this command']);
      return tools.group(caption, control);
    };
    const regular = [
      tools.tab('home', ['开始', 'Home'], ...groups),
      tools.tab('insert', ['插入', 'Insert'], ...groups.slice(-1)),
      tools.tab('design', ['设计', 'Design'], ...groups.slice(0, 2)),
      tools.tab('transition', ['切换', 'Transitions'], disabled(['切换效果', 'Transition effect'], 'layers')),
      tools.tab('animation', ['动画', 'Animations'], disabled(['添加动画', 'Add animation'], 'sparkles')),
      tools.tab('show', ['放映', 'Slide show'], disabled(['从当前页放映', 'From current slide'], 'presentation')),
      tools.tab('review', ['审阅', 'Review'], disabled(['新建批注', 'New comment'], 'message-square')),
      tools.tab('view', ['视图', 'View'], tools.group(['演示文稿视图', 'Presentation views'],
        tools.action(['普通', 'Normal'], 'panels-top-left', close, { pressed: false }))),
      tools.tab('tools', ['工具', 'Tools'], disabled(['导出幻灯片', 'Export slide'], 'download')),
    ];
    return [{ ...special, contextual: true }, ...regular.map(tab => ({ ...tab, groups: [...tab.groups, closeGroup] }))];
  };
  const { master, layout, placeholder, kind: masterKind } = designTarget(presentation, selection);
  const options = master ? masterLayouts(presentation, master) : [];
  const position = options.findIndex(part => part.partPath === layout?.partPath);
  const masterPartPath = stringValue(master?.partPath);
  const layoutPartPath = stringValue(layout?.partPath);
  const kind = (name: string, args: SlidePatch = {}): SlideCommand => ({ kind: 'presentation.' + name, ...args });
  const masterCommand = (name: string, args: SlidePatch = {}) => kind(name, { masterPartPath, ...args });
  const layoutCommand = (name: string, args: SlidePatch = {}) => kind(name, { layoutPartPath, ...args });
  const schemeGallery = () => {
    const active = object(master?.theme);
    const themes = records(presentation.themes);
    const gallery = (component: 'theme' | 'colors' | 'fonts' | 'effects', caption: Caption, glyph: string) => {
      const property = { theme: 'name', colors: 'colorSchemeName', fonts: 'fontSchemeName', effects: 'formatSchemeName' }[component];
      const fields = { theme: 'partPath', colors: 'colors', fonts: 'fonts', effects: 'effectStyles' }[component];
      const signature = (theme: Fields) => JSON.stringify([theme[property], theme[fields]]);
      const activeTheme = themes.find(theme => theme.partPath === active.partPath) ?? active;
      const options = [...new Map(themes.map(theme => [signature(theme), theme])).values()];
      const control = tools.action(caption, glyph, anchor => {
        const list = element('div', 'menu office-master-schemes');
        list.dataset.scheme = component;
        list.setAttribute('role', 'menu');
        list.setAttribute('aria-label', tools.label(caption));
        const items = options.map((theme, index) => {
          const checked = signature(activeTheme) === signature(theme);
          const label = stringValue(theme[property]) || tools.label(caption) + ' ' + (index + 1);
          const item = button(label, () => {
            tools.app.popups.closeAll();
            if (!checked) tools.app.act(() => tools.dispatch(masterCommand('setPresentationTheme', {
              themePartPath: stringValue(theme.partPath), ...(component === 'theme' ? {} : { component }),
            })));
          });
          item.dataset.themePart = stringValue(theme.partPath);
          item.setAttribute('role', 'menuitemradio');
          item.setAttribute('aria-checked', String(checked));
          const card = element('span', 'office-master-swatch');
          const colors = object((component === 'theme' || component === 'colors' ? theme : activeTheme).colors);
          const fonts = object((component === 'theme' || component === 'fonts' ? theme : activeTheme).fonts);
          card.style.backgroundColor = stringValue(colors.lt1);
          card.style.color = stringValue(colors.dk1);
          const heading = element('strong', '', stringValue(fonts.majorLatin) || 'Aa');
          const body = element('span', '', stringValue(fonts.minorLatin) || 'Aa');
          heading.style.fontFamily = stringValue(fonts.majorLatin);
          body.style.fontFamily = stringValue(fonts.minorLatin);
          const palette = element('span', 'office-master-palette');
          for (let i = 1; i <= 6; i++) {
            const swatch = element('i');
            swatch.style.backgroundColor = stringValue(colors['accent' + i]);
            palette.append(swatch);
          }
          const effects = records((component === 'effects' || component === 'theme' ? theme : activeTheme).effectStyles);
          if (effects.some(style => records(style.effects).length)) palette.classList.add('has-effects');
          card.append(heading, body, palette);
          item.replaceChildren(element('span', '', checked ? '✓' : ''), card, element('span', '', label));
          const sample = () => {
            selection.preview?.(card.ownerDocument.importNode(card, true));
            preview(checked ? undefined : { masterPartPath, themePartPath: stringValue(theme.partPath),
              ...(component === 'theme' ? {} : { component }) });
          };
          item.addEventListener('pointerenter', sample);
          item.addEventListener('pointerleave', () => { selection.preview?.(); preview() });
          item.addEventListener('focus', sample);
          list.append(item);
          return item;
        });
        list.addEventListener('keydown', event => {
          const i = items.findIndex(node => node === document.activeElement);
          const target = { ArrowDown: i + 1, ArrowUp: i - 1, Home: 0, End: items.length - 1 }[event.key];
          if (target === undefined) return;
          event.preventDefault();
          items[(target + items.length) % items.length]?.focus();
        });
        tools.app.popups.open(anchor, list, true, false, 'bottom', () => { selection.preview?.(); preview() });
        items.find(item => item.getAttribute('aria-checked') === 'true')?.focus();
      }, { disabled: options.length === 0 || !masterPartPath || !active.partPath, compact: true });
      control.setAttribute('aria-haspopup', 'menu');
      return control;
    };
    return tools.group(['母版主题', 'Master theme'], tools.rows([
      ...(masterKind === 'slide' ? [gallery('theme', ['主题', 'Themes'], 'layers')] : []),
      gallery('colors', ['颜色', 'Colors'], 'palette'),
    ], [gallery('fonts', ['字体', 'Fonts'], 'type'), gallery('effects', ['效果', 'Effects'], 'sparkles')]));
  };
  const named = (label: Caption, initial = '') => [{ id: 'name', label, value: initial }] as const;
  const masterName = ['母版名称', 'Master name'] as const;
  const layoutName = ['版式名称', 'Layout name'] as const;
  const slides = records(presentation.slides);
  const masterInUse = slides.some(slide => object(slide.master).partPath === masterPartPath);
  const selectedBounds = object(placeholder?.bounds);
  const dimensions = object(masterKind === 'slide' ? presentation.slideSize : presentation.notesSize);
  const width = numeric(dimensions.width) || 12_192_000;
  const height = numeric(dimensions.height) || 6_858_000;
  const initialBounds = { x: width * .12, y: height * .24, width: width * .55, height: height * .38 };
  const boundsFields = (bounds: Fields): OfficeField[] => boundsLabels.map(([id, label]) => ({ id, label, type: 'number',
    value: String(Math.round(numeric(bounds[id]) / emuPerPoint * 1000) / 1000) }));
  const typeField = (value = 'body'): OfficeField & { id: 'type' } => ({ id: 'type', label: ['占位符类型', 'Placeholder type'], value, options: placeholderTypes });
  const boundsValue = (values: Record<string, string>) => {
    const coordinate = (key: string) => values[key]?.trim() ? Math.round(Number(values[key]) * emuPerPoint) : NaN;
    return { x: coordinate('x'), y: coordinate('y'), width: coordinate('width'), height: coordinate('height') };
  };
  if (masterKind !== 'slide') {
    const caption: Caption = masterKind === 'notes' ? ['备注母版', 'Notes Master'] : ['讲义母版', 'Handout Master'];
    const counts: readonly OfficeOption[] = [1, 2, 3, 4, 6, 9].map(count => [
      String(count), [`每页 ${count} 张`, `${count} slides per page`],
    ]);
    const bounds: Fields = numeric(selectedBounds.width) > 0 && numeric(selectedBounds.height) > 0 ? selectedBounds : initialBounds;
    const fields = boundsFields(bounds);
    const visibility = (role: string) => {
      const shape = records(master?.elements).find(item => object(item.placeholder).type === role);
      const visible = shape && shape.hidden !== true && object(master?.headerFooter)[role] !== false;
      const label: Caption = placeholderTypes.find(([key]) => key === role)?.[1] ?? ['占位符', 'Placeholder'];
      return tools.command(label, visible ? 'check-square' : 'square', shape ? masterCommand('setAuxiliaryMasterPlaceholder',
        { shapeId: stringValue(shape.id), visible: !visible }) : undefined, { pressed: Boolean(visible) });
    };
    const activeSize = object(presentation.slideSize);
    const slideSize = tools.menu(['幻灯片大小', 'Slide size'], 'ratio', [
      tools.item(['标准 4:3', 'Standard 4:3'], { kind: 'presentation.setSlideSize', width: 9_144_000, height: 6_858_000, type: 'screen4x3' }),
      tools.item(['宽屏 16:9', 'Widescreen 16:9'], { kind: 'presentation.setSlideSize', width: 12_192_000, height: 6_858_000, type: 'screen16x9' }),
      { label: tools.label(['自定义幻灯片大小', 'Custom slide size']), run: () => {
        tools.app.form({ x: 50, y: 100, width: 0, height: 1 }, [
          { id: 'width', label: tools.label(['宽（厘米）', 'Width (cm)']), value: String(numeric(activeSize.width) / 360000), type: 'number', step: 'any' },
          { id: 'height', label: tools.label(['高（厘米）', 'Height (cm)']), value: String(numeric(activeSize.height) / 360000), type: 'number', step: 'any' },
        ], values => tools.dispatch(kind('setSlideSize', { width: Math.round(Number(values.width) * 360000),
          height: Math.round(Number(values.height) * 360000), type: 'custom' })),
        tools.label(['确定', 'OK']), undefined, { label: tools.label(['自定义幻灯片大小', 'Custom slide size']) });
      } },
    ]);
    return withTabs(tools.tab('slide-master', caption,
      tools.group(['占位符', 'Placeholder'], tools.form(['移动占位符', 'Move placeholder'], 'move',
        fields,
        placeholder ? values => masterCommand('setAuxiliaryMasterPlaceholder', {
          shapeId: String(placeholder.id), bounds: {
            ...boundsValue(values),
            ...Object.fromEntries(fields.filter(field => values[field.id]?.trim() === field.value)
              .map(field => [field.id, bounds[field.id]])),
          },
        }) : undefined)),
      tools.group(masterKind === 'handout' ? ['讲义布局', 'Handout layout'] : ['备注布局', 'Notes layout'],
        ...(masterKind === 'handout' ? [tools.select(['每页幻灯片数', 'Slides per page'], String(numeric(object(master?.printLayout).count) || 6), counts,
          value => { tools.app.act(() => tools.dispatch(masterCommand('setHandoutLayout', { count: Number(value) }))) }),
          tools.select(['讲义排列顺序', 'Handout order'], stringValue(object(master?.printLayout).order) || 'row',
            [['row', ['先行后列', 'Rows first']], ['column', ['先列后行', 'Columns first']]], handoutOrder =>
              tools.app.act(() => tools.dispatch(masterCommand('setHandoutLayout', {
                count: numeric(object(master?.printLayout).count) || 6, handoutOrder,
              }))))] : []),
        tools.select(['纸面方向', 'Paper orientation'], width > height ? 'landscape' : 'portrait',
          [['portrait', ['纵向', 'Portrait']], ['landscape', ['横向', 'Landscape']]], value => {
            if ((width > height) === (value === 'landscape')) return;
            tools.app.act(() => tools.dispatch(masterCommand('setHandoutPaper', { width: height, height: width })));
          }), tools.form(['调整纸面尺寸', 'Set paper size'], 'ruler', [
            { id: 'width', label: ['宽（英寸）', 'Width (in)'], type: 'number', value: String(width / 914400) },
            { id: 'height', label: ['高（英寸）', 'Height (in)'], type: 'number', value: String(height / 914400) },
          ], values => masterCommand('setHandoutPaper', { width: Math.round(Number(values.width) * 914400),
            height: Math.round(Number(values.height) * 914400) })), slideSize),
      tools.group(['显示', 'Show'], tools.rows([visibility('hdr'), visibility('dt')], [visibility('ftr'), visibility('sldNum')]),
        ...(masterKind === 'notes' ? [tools.rows([visibility('sldImg')], [visibility('body')])] : [])),
      schemeGallery(),
      tools.group(['关闭', 'Close'], tools.action(['关闭母版视图', 'Close master view'], 'x', () => close())),
    ));
  }
  const currentName = stringValue(master?.name);
  const renameMaster = !layout && masterPartPath;
  const theme = object(master?.theme);
  const fontScheme = object(theme.fonts);
  const references = layoutPartPath ? slides.flatMap((slide, index) =>
    object(slide.layout).partPath === layoutPartPath ? [{ slide, page: index + 1 }] : []) : [];
  const insert = tools.menu(['插入占位符', 'Insert placeholder'], 'plus', insertTypes.map(([type, label, vertical]) => ({
    label: tools.label(label), run: () => selection.insert?.(type, vertical),
  })));
  insert.disabled = !layoutPartPath;
  const deleteLayout = tools.command(['删除版式', 'Delete layout'], 'trash-2',
    layoutPartPath && !references.length ? layoutCommand('deleteSlideLayout') : undefined, { compact: true });
  const referenceCaption = ['引用此版式的幻灯片', 'Slides using this layout'] as const;
  const showReferences = references.length ? tools.action(referenceCaption, 'link', anchor => {
    tools.app.popups.menu(anchor, references.map(({ slide, page }) => ({
      label: tools.label([`第 ${page} 页`, `Slide ${page}`]) + ' · ' + slideTitle(slide),
      run: () => { close(); view.navigate(page) },
    })), { caption: tools.label(referenceCaption) });
  }, { compact: true }) : undefined;
  if (showReferences) {
    const reason = tools.label([`有 ${references.length} 页使用此版式`, `${references.length} slides use this layout`]);
    deleteLayout.title = reason;
    deleteLayout.setAttribute('aria-description', reason);
    showReferences.setAttribute('aria-haspopup', 'menu');
  }
  return withTabs(tools.tab('slide-master', ['幻灯片母版', 'Slide Master'],
    tools.group(['母版', 'Master'], tools.rows([
      tools.form(['新增母版', 'Add master'], 'plus', named(masterName), ({ name }) => masterCommand('addSlideMaster', { name, sampleLanguage: tools.label(['zh', 'en']) })),
      tools.form(['复制母版', 'Duplicate master'], 'copy', named(masterName, currentName + tools.label([' 副本', ' Copy'])), masterPartPath
        ? ({ name }) => masterCommand('duplicateSlideMaster', { name }) : undefined),
    ], [
      tools.form(['重命名母版', 'Rename master'], 'pencil', named(masterName, currentName), renameMaster
        ? ({ name }) => masterCommand('renameSlideMaster', { name }) : undefined),
      tools.command(['保留母版', 'Preserve master'], 'pin', renameMaster
        ? masterCommand('setSlideMasterPreserve', { preserve: master?.preserve !== true }) : undefined, { compact: true, pressed: master?.preserve === true }),
      tools.command(['删除母版', 'Delete master'], 'trash-2', renameMaster && !masterInUse ? masterCommand('deleteSlideMaster') : undefined, { compact: true }),
      tools.form(['母版字体方案', 'Master font scheme'], 'type', [
        { id: 'name', label: ['字体方案名称', 'Font scheme name'], value: stringValue(theme.fontSchemeName || theme.name) },
        ...fontLabels.map(([id, label]) => ({ id, label, value: stringValue(fontScheme[id]) })),
      ], masterPartPath && theme.partPath ? ({ name, ...fonts }) => masterCommand('setSlideMasterFonts', { name, fonts }) : undefined),
    ])),
    schemeGallery(),
    tools.group(['背景', 'Background'], tools.rows([
      tools.action(['设置背景格式', 'Format background'], 'paint-bucket', () => selection.background?.(), { compact: true }),
      tools.action(['背景另存为图片', 'Save background as image'], 'download', () => tools.app.act(() =>
        exportBackground({ ...(layout ?? master), background: layout?.background ?? master?.background })), { compact: true }),
    ], [
      tools.command(['恢复继承背景', 'Restore inherited background'], 'rotate-ccw',
        (layout ?? master)?.background ? (layout ? layoutCommand : masterCommand)('setSlideBackground', { background: null }) : undefined,
        { compact: true }),
    ])),
    tools.group(['版式', 'Layout'], tools.rows([
      tools.form(['新增版式', 'Add layout'], 'plus', named(layoutName), masterPartPath
        ? ({ name }) => masterCommand('addSlideLayout', { name }) : undefined),
      tools.form(['重命名版式', 'Rename layout'], 'pencil', named(layoutName, stringValue(layout?.name)), layoutPartPath
        ? ({ name }) => layoutCommand('renameSlideLayout', { name }) : undefined),
    ], [
      tools.command(['版式上移', 'Move layout earlier'], 'arrow-up', position > 0 ? layoutCommand('moveSlideLayout', { position: position - 1 }) : undefined, { compact: true }),
      tools.command(['版式下移', 'Move layout later'], 'arrow-down', position >= 0 && position + 1 < options.length
        ? layoutCommand('moveSlideLayout', { position: position + 1 }) : undefined, { compact: true }),
      deleteLayout, ...(showReferences ? [showReferences] : []),
    ])),
    tools.group(['占位符', 'Placeholder'], tools.rows([
      insert,
      tools.form(['添加占位符', 'Add placeholder'], 'square-dashed', [typeField(), ...boundsFields(initialBounds)], layoutPartPath
        ? values => layoutCommand('addLayoutPlaceholder', { type: values.type ?? 'body', bounds: boundsValue(values) }) : undefined),
    ], [
      tools.form(['调整占位符', 'Edit placeholder'], 'move', [
        typeField(stringValue(object(placeholder?.placeholder).type) || 'body'),
        ...boundsFields(numeric(selectedBounds.width) > 0 && numeric(selectedBounds.height) > 0 ? selectedBounds : initialBounds),
      ], placeholder ? values => layoutCommand('setLayoutPlaceholder', {
        shapeId: String(placeholder.id), type: values.type ?? 'body', bounds: boundsValue(values),
      }) : undefined),
    ])),
    tools.group(['关闭', 'Close'], tools.action(['关闭母版视图', 'Close master view'], 'x', () => close())),
  ));
}
