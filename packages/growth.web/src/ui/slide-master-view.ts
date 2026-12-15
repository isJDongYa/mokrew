import { configureHandoutGrid } from './slide-handout-layout.js';
import { button, element } from './dom.js';
import { numeric, object, officeLabel, records, stringValue } from './office-ribbon.js';
import type { Caption, Fields, OfficeField, OfficeOption, OfficeTab } from './office-ribbon.js';
import { navigationItem } from './office-workbench.js';
import type { OfficeView } from './office-workbench.js';
import { slideTitle } from './slide-navigation.js';
import type { Workbench } from './web.js';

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

export type SlideMasterSelection = { partPath: string; shapeId?: string };
export type SlideMasterKind = 'slide' | 'notes' | 'handout';

function masterLayouts(presentation: Fields, master: Fields): Fields[] {
  const order = Array.isArray(master.layoutPartPaths) ? master.layoutPartPaths : [];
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
  selection: SlideMasterSelection, render: (item: Fields) => HTMLElement,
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
      : event.key === 'ArrowLeft' ? parents.get(row) : event.key === 'ArrowRight' && parents.get(rows[index + 1]!) === row ? rows[index + 1] : undefined;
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
  const renderedElements = records(part.effectiveElements ?? part.elements).filter(shape => scheme[stringValue(object(shape.placeholder).type)] !== false);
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
    configureHandoutGrid(thumbnails, count, numeric(slideSize.width) || 12_192_000, numeric(slideSize.height) || 6_858_000);
    for (const slide of records(presentation.slides).filter(slide => slide.hidden !== true).slice(0, count)) {
      thumbnails.append(render({ ...slide, paperThumbnail: true }));
    }
    paper.append(thumbnails);
  }
  const stage = element('div', 'office-master-stage');
  stage.append(paper);
  target.append(stage);
  if (!layout && kind === 'slide') return;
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

export function slideMasterRibbon(view: OfficeView, presentation: Fields, selection: SlideMasterSelection, close: () => void): OfficeTab[] {
  const tools = view.tools;
  // Build only from master commands. Normal-slide callbacks and their pinned shortcuts must
  // never survive the change of editing context.
  const withTabs = (special: OfficeTab): OfficeTab[] => {
    const closeGroup = special.groups.at(-1)!;
    const groups = special.groups.slice(0, -1);
    const disabled = (caption: Caption, glyph: string) => {
      const control = tools.command(caption, glyph, undefined);
      control.title = tools.label(['请先关闭母版视图', 'Close master view to use this command']);
      return tools.group(caption, control);
    };
    const regular = [
      tools.tab('home', ['开始', 'Home'], ...groups),
      tools.tab('insert', ['插入', 'Insert'], groups.at(-1)!),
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
  const kind = (name: string, args: Fields = {}): Fields => ({ kind: 'presentation.' + name, ...args });
  const masterCommand = (name: string, args: Fields = {}) => kind(name, { masterPartPath, ...args });
  const layoutCommand = (name: string, args: Fields = {}) => kind(name, { layoutPartPath, ...args });
  const named = (label: Caption, initial = ''): OfficeField[] => [{ id: 'name', label, value: initial }];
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
  const typeField = (value = 'body'): OfficeField => ({ id: 'type', label: ['占位符类型', 'Placeholder type'], value, options: placeholderTypes });
  const boundsValue = (values: Record<string, string>) => Object.fromEntries(
    ['x', 'y', 'width', 'height'].map(key => [key, values[key]?.trim() ? Math.round(Number(values[key]) * emuPerPoint) : NaN]),
  );
  if (masterKind !== 'slide') {
    const caption: Caption = masterKind === 'notes' ? ['备注母版', 'Notes Master'] : ['讲义母版', 'Handout Master'];
    const counts: readonly OfficeOption[] = [1, 2, 3, 4, 6, 9].map(count => [
      String(count), [`每页 ${count} 张`, `${count} slides per page`],
    ]);
    const bounds: Fields = numeric(selectedBounds.width) > 0 && numeric(selectedBounds.height) > 0 ? selectedBounds : initialBounds;
    const fields = boundsFields(bounds);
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
      ...(masterKind === 'handout' ? [tools.group(['讲义布局', 'Handout layout'],
        tools.select(['每页幻灯片数', 'Slides per page'], String(numeric(object(master?.printLayout).count) || 6), counts,
          value => { tools.app.act(() => tools.dispatch(masterCommand('setHandoutLayout', { count: Number(value) }))) }),
        tools.select(['纸面方向', 'Paper orientation'], width > height ? 'landscape' : 'portrait',
          [['portrait', ['纵向', 'Portrait']], ['landscape', ['横向', 'Landscape']]], value => {
            if ((width > height) === (value === 'landscape')) return;
            tools.app.act(() => tools.dispatch(masterCommand('setHandoutPaper', { width: height, height: width })));
          }), tools.form(['调整纸面尺寸', 'Set paper size'], 'ruler', [
            { id: 'width', label: ['宽（英寸）', 'Width (in)'], type: 'number', value: String(width / 914400) },
            { id: 'height', label: ['高（英寸）', 'Height (in)'], type: 'number', value: String(height / 914400) },
          ], values => masterCommand('setHandoutPaper', { width: Math.round(Number(values.width) * 914400),
            height: Math.round(Number(values.height) * 914400) }))) ] : []),
      tools.group(['关闭', 'Close'], tools.action(['关闭母版视图', 'Close master view'], 'x', () => close())),
    ));
  }
  const currentName = stringValue(master?.name);
  const renameMaster = !layout && masterPartPath;
  const theme = object(master?.theme);
  const fontScheme = object(theme.fonts);
  const references = layoutPartPath ? slides.flatMap((slide, index) =>
    object(slide.layout).partPath === layoutPartPath ? [{ slide, page: index + 1 }] : []) : [];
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
      tools.form(['新增母版', 'Add master'], 'plus', named(masterName), ({ name }) => masterCommand('addSlideMaster', { name })),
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
      tools.form(['添加占位符', 'Add placeholder'], 'square-dashed', [typeField(), ...boundsFields(initialBounds)], layoutPartPath
        ? values => layoutCommand('addLayoutPlaceholder', { type: values.type, bounds: boundsValue(values) }) : undefined),
    ], [
      tools.form(['调整占位符', 'Edit placeholder'], 'move', [
        typeField(stringValue(object(placeholder?.placeholder).type) || 'body'),
        ...boundsFields(numeric(selectedBounds.width) > 0 && numeric(selectedBounds.height) > 0 ? selectedBounds : initialBounds),
      ], placeholder ? values => layoutCommand('setLayoutPlaceholder', {
        shapeId: String(placeholder.id), type: values.type, bounds: boundsValue(values),
      }) : undefined),
    ])),
    tools.group(['关闭', 'Close'], tools.action(['关闭母版视图', 'Close master view'], 'x', () => close())),
  ));
}
