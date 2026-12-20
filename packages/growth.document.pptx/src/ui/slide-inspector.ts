import { object as obj, records as list, stringValue as text, type Fields } from '@mokrew/contracts/field-values';
import { button, element } from '@mokrew/workbench/ui/elements';
import { officeLabel, type Caption } from '@mokrew/workbench/ui/values';
import type { Workbench } from '@mokrew/growth.web/ui/web';
import type { SlideContextControls } from './office-slides.js';
import { mountSlideDiagramPane, slideDiagramNodes } from './slide-diagram-pane.js';
import { mountSlideAnimationPane } from './slide-animation-pane.js';
import { mountSlideGeometry, mountSlideReadingOrder, slideTargets, type SlideInspector } from './slide-canvas-controls.js';
import { composeSlideComment, type SlideCommentSelection, mountSlideComments, type SlideCommentTarget } from './slide-comments.js';
import { mountSlideObjectList } from './slide-object-list.js';

type InspectorHost = {
  app: Workbench;
  documentRoot: HTMLElement;
  properties: HTMLElement;
  propertiesTitle: HTMLElement;
  inspector: HTMLElement;
  lifetime: AbortSignal;
  readonly signal?: AbortSignal;
  readonly pending: Promise<void>;
  readonly editable: boolean;
  readonly pane: SlideInspector;
  readonly master?: { partPath: string };
  readonly context?: SlideContextControls;
  readonly presentation: Fields;
  readonly fileName: string;
  readonly index: number;
  readonly selection: readonly string[];
  readonly diagram?: { slideId: unknown; shapeId: unknown; nodeId: string };
  comments: SlideCommentSelection;
  currentSlide: () => Fields;
  select: (id: string, additive: boolean) => void;
  selectDiagram: (page: Fields, shape: Fields, node: string) => void;
  locateComment: (key: string, page: number, target: SlideCommentTarget) => void;
  write: (mutation: Fields) => Promise<void>;
  showObjects: () => void;
  refresh: () => void;
  refreshRibbon: () => void;
  syncMarkers: () => void;
  animation: {
    readonly active?: string;
    preview: (effect?: Fields) => void;
    select: (id: string, target: string) => void;
    write: (mutation: Fields) => Promise<void>;
    stop: () => void;
    path: () => void;
    update: () => void;
  };
};

type Property = (caption: Caption, value: string, parent?: HTMLElement) => void;
const headings: Partial<Record<SlideInspector, Caption>> = {
  comments: ['批注', 'Comments'], 'reading-order': ['阅读顺序', 'Reading order'],
  animation: ['动画', 'Animations'], objects: ['选择窗格', 'Selection pane'],
};

// Keep transient focus, expansion and scroll state in the mounted view.
// Commands always target the current document selection at dispatch time.
export function createSlideInspector(host: InspectorHost) {
  const { app, properties, propertiesTitle, inspector, documentRoot, currentSlide,
    selectDiagram: selectSlideDiagramNode, comments: slideCommentSelection } = host;
  const local = (caption: Caption) => officeLabel(app, caption);
  const slidePropertyContext = element('span', 'slide-property-context');
  slidePropertyContext.dir = 'auto';
  slidePropertyContext.hidden = true;
  propertiesTitle.insertBefore(slidePropertyContext, propertiesTitle.lastElementChild);
  let endBackgroundPreview: (() => void) | undefined;
  let slideInfoExpanded: boolean | undefined;
  let slideObjectList: ReturnType<typeof mountSlideObjectList> | undefined;
  let slideDiagramPane: ReturnType<typeof mountSlideDiagramPane> | undefined;
  let slideObjectReveal = false;
  let slideObjectSelection = '';
  const collapsedSlideObjectGroups = new Map<string, Set<string>>();
  let slideAnimationPaneEvents: AbortController | undefined;

  function deactivate(): void {
    slideAnimationPaneEvents?.abort();
    slideAnimationPaneEvents = undefined;
  }
  function stopBackgroundPreview(): void {
    const end = endBackgroundPreview;
    endBackgroundPreview = undefined;
    end?.();
  }
  host.lifetime.addEventListener('abort', () => {
    deactivate();
    stopBackgroundPreview();
  }, { once: true });

  function render(property: Property): void {
    const animationOpen = host.editable && !host.master
      && !properties.hidden && host.pane === 'animation';
    documentRoot.toggleAttribute('data-slide-animation-open', animationOpen);
    host.animation.path();
    host.syncMarkers();
    if (animationOpen) for (const marker of documentRoot.querySelectorAll<HTMLElement>('[data-slide-animation-marker]')) {
      marker.setAttribute('aria-pressed', String(marker.dataset.slideAnimationMarker === host.animation.active));
    }
    if (!animationOpen) {
      host.animation.stop();
      deactivate();
    }
    if (properties.hidden) {
      stopBackgroundPreview();
      return;
    }
    const active = document.activeElement;
    const focusInInspector = active instanceof HTMLElement && inspector.contains(active);
    const slideInspector = host.pane;
    if (focusInInspector && slideInspector !== 'diagram' && active.matches('input,select,textarea')) return;
    const slideMasterSelection = host.master;
    const shapeIds = host.selection;
    const slideDiagramSelection = host.diagram;
    const slideContext = host.context;
    const diagramPage = host.editable && !slideMasterSelection
      && slideInspector === 'diagram' ? currentSlide() : undefined;
    const diagramShape = diagramPage && shapeIds.length === 1
      ? slideTargets(list(diagramPage.elements)).find(({ shape }) => shape.id === shapeIds[0] && shape.type === 'diagram')?.shape : undefined;
    const focusedDiagramControl = focusInInspector && active instanceof HTMLElement ? active.dataset.slideDiagramFocus : undefined;
    if (diagramShape && slideDiagramPane?.shape === diagramShape && inspector.contains(slideDiagramPane.pane)) {
      slideDiagramPane.sync(slideDiagramSelection?.nodeId ?? '');
      return;
    }
    const objectSlide = host.editable && !slideMasterSelection
      && slideInspector === 'objects' ? currentSlide() : undefined;
    const objectSelection = objectSlide ? JSON.stringify([objectSlide.id, shapeIds.at(-1)]) : '';
    const revealObject = slideObjectReveal || objectSelection !== slideObjectSelection;
    if (objectSlide && slideObjectList?.slide === objectSlide && inspector.contains(slideObjectList.root)) {
      slideObjectList.update(shapeIds, revealObject);
      slideObjectSelection = objectSelection;
      slideObjectReveal = false;
      return;
    }
    const objectScroll = objectSlide && slideObjectList?.slide.id === objectSlide.id ? properties.scrollTop : undefined;
    const focusedObjectRow = focusInInspector ? active.closest<HTMLElement>('[data-slide-object]') : undefined;
    const focusedRow = focusedObjectRow?.dataset.slideObject;
    const focusedIndex = focusedObjectRow ? [...focusedObjectRow.querySelectorAll('button')].findIndex(button => button === active) : -1;
    const focusedEffect = focusInInspector ? active.closest<HTMLElement>('[data-slide-animation]')?.dataset.slideAnimation : undefined;
    const focusedEffectControl = focusedEffect && active instanceof HTMLElement ? active.dataset.animationControl : undefined;
    const focusedPreview = focusInInspector && active instanceof HTMLElement
      ? active.closest('.office-slide-animation-preview-controls') && (active.dataset.slidePreviewStop ? 'stop' : 'play')
      : undefined;
    const heading = propertiesTitle.querySelector('span');
    slidePropertyContext.hidden = true;
    const title: Caption | undefined = slideMasterSelection ? undefined
      : diagramPage ? ['图示文本', 'SmartArt text'] : headings[slideInspector];
    if (heading) heading.textContent = local(title ?? ['属性', 'Properties']);
    stopBackgroundPreview();
    inspector.replaceChildren();
    slideObjectList = undefined;
    slideDiagramPane = undefined;
    slideObjectSelection = '';
    if (slideMasterSelection || slideInspector === 'objects') property(['文件', 'File'], host.fileName);
    if (slideMasterSelection) {
      const base = host.presentation;
      const part = [...list(base.masters), ...list(base.layouts), ...list(base.notesMasters), ...list(base.handoutMasters)]
        .find(item => item.partPath === slideMasterSelection?.partPath)
        ?? list(base.masters)[0];
      property(['母版或版式', 'Master or layout'], text(part?.name));
      return;
    }
    const item = currentSlide();
    if (slideInspector === 'background' && host.editable && slideContext) {
      if (heading) heading.textContent = local(['设置背景格式', 'Format background']);
      endBackgroundPreview = slideContext.background(inspector);
      return;
    }
    if (slideInspector === 'diagram') {
      if (!diagramShape) {
        inspector.append(element('p', 'muted', local(['请选择要编辑的图示。', 'Select a SmartArt graphic to edit.'])));
        return;
      }
      const nodes = slideDiagramNodes(diagramShape);
      const prior = slideDiagramSelection && slideDiagramSelection.slideId === item.id && slideDiagramSelection.shapeId === diagramShape.id
        ? slideDiagramSelection.nodeId : undefined;
      const selected = nodes.find(node => node.id === prior) ?? nodes[0];
      const command = async (kind: string, values: Fields) => {
        await host.pending;
        if (!host.editable || currentSlide().id !== item.id || host.selection.length !== 1 || host.selection[0] !== diagramShape.id)
          throw new Error(local(['所选图示已更改，请重新选择节点。', 'The selected SmartArt changed. Select its node again.']));
        await host.write({ kind: 'presentation.' + kind, slideId: item.id, shapeId: diagramShape.id, ...values });
        if (kind === 'insertDiagramNode' && slideDiagramPane && currentSlide().id === item.id &&
          slideDiagramPane.shape.id === diagramShape.id && host.pane === 'diagram') {
          const inserted = slideDiagramNodes(slideDiagramPane.shape).find(node => !nodes.some(old => old.id === node.id));
          if (inserted) {
            selectSlideDiagramNode(currentSlide(), slideDiagramPane.shape, text(inserted.id));
            const field = slideDiagramPane.pane.querySelector<HTMLInputElement>('[data-slide-diagram-focus="text"]');
            field?.focus();
            field?.select();
          }
        }
      };
      slideDiagramPane = mountSlideDiagramPane(app, inspector, diagramShape, nodeId =>
        selectSlideDiagramNode(item, diagramShape, nodeId), command);
      if (selected) selectSlideDiagramNode(item, diagramShape, text(selected.id));
      const focus = focusedDiagramControl && slideDiagramPane.pane.querySelector<HTMLElement>(
        '[data-slide-diagram-focus="' + CSS.escape(focusedDiagramControl) + '"]:not(:disabled)');
      if (focus) focus.focus({ preventScroll: true });
      else if (focusedDiagramControl && selected) slideDiagramPane.pane.querySelector<HTMLElement>(
        '[data-slide-diagram-focus="' + CSS.escape(text(selected.id)) + '"]')?.focus({ preventScroll: true });
      return;
    }
    if (slideInspector === 'animation') {
      deactivate();
      slideAnimationPaneEvents = new AbortController();
      mountSlideAnimationPane(app, inspector, item, host.animation.preview, host.animation.write, {
        signal: AbortSignal.any([host.signal ?? host.lifetime, slideAnimationPaneEvents.signal]), active: host.animation.active,
        select: effect => host.animation.select(text(effect.id), text(effect.targetShapeId)),
        stopPreview: host.animation.stop,
        objects: host.showObjects,
      });
      host.animation.update();
      const previewSelector = focusedPreview && '.office-slide-animation-preview-controls button'
        + (focusedPreview === 'stop' ? '[data-slide-preview-stop]:not(:disabled)' : '[data-slide-animation-preview]:not(:disabled)');
      const focusedControl = focusedEffect ? inspector.querySelector<HTMLButtonElement>(
        '[data-slide-animation="' + CSS.escape(focusedEffect) + '"] button[data-animation-control="'
          + CSS.escape(focusedEffectControl ?? 'select') + '"]:not(:disabled)') : undefined;
      (focusedControl ?? (previewSelector ? inspector.querySelector<HTMLButtonElement>(previewSelector) : undefined)
        ?? (focusedPreview ? inspector.querySelector<HTMLButtonElement>('.office-slide-animation-preview-controls button:not(:disabled)') : undefined))
        ?.focus({ preventScroll: true });
      return;
    }
    if (slideInspector === 'comments') {
      const editing = host.editable;
      if (editing) {
        const actions = element('div', 'slide-comment-controls slide-comment-actions');
        const selected = shapeIds.length === 1 ? slideTargets(list(item.elements)).find(({ shape }) => shape.id === shapeIds[0])?.shape : undefined;
        const add = (caption: Caption, useSelection = false) => button(local(caption), event => {
          const current = currentSlide();
          const slideId = text(current.id);
          const shapeId = useSelection && host.selection.length === 1 ? host.selection[0] : undefined;
          if (!slideId || useSelection && (!shapeId || !slideTargets(list(current.elements)).some(({ shape }) => shape.id === shapeId))) return;
          composeSlideComment(app, event.currentTarget as HTMLElement, slideId, { shapeId }, host.write);
        }, 'message-square-plus');
        const page = add(['新建页批注', 'New slide comment']);
        const object = add(['为所选对象添加批注', 'Comment on selected object'], true);
        page.disabled = !item.id;
        object.disabled = !item.id || !selected;
        actions.append(page, object);
        inspector.append(actions);
      }
      mountSlideComments(app, inspector, list(host.presentation.slides), slideCommentSelection, editing, {
        filter: author => { slideCommentSelection.author = author; if (editing) host.refreshRibbon(); else host.refresh() },
        showResolved: visible => { slideCommentSelection.showResolved = visible; if (editing) host.refreshRibbon(); else host.refresh() },
        locate: host.locateComment, write: host.write,
      });
      return;
    }
    if (slideInspector !== 'properties') {
      if (slideInspector === 'reading-order') mountSlideReadingOrder(app, inspector, item, shapeIds, id => host.select(id, false), host.write);
      else {
        const slideId = text(item.id);
        const collapsed = collapsedSlideObjectGroups.get(slideId) ?? new Set<string>();
        collapsedSlideObjectGroups.set(slideId, collapsed);
        slideObjectList = mountSlideObjectList(app, inspector, item, { collapsed, select: host.select, command: host.write, refresh: host.refresh });
        if (objectScroll !== undefined) properties.scrollTop = objectScroll;
        slideObjectList.update(shapeIds, revealObject);
        slideObjectSelection = objectSelection;
        slideObjectReveal = false;
      }
      if (focusedRow) {
        const row = [...inspector.querySelectorAll<HTMLElement>('[data-slide-object]')].find(item => item.dataset.slideObject === focusedRow);
        const previous = row?.querySelectorAll<HTMLButtonElement>('button')[focusedIndex];
        (previous && !previous.disabled ? previous : row?.querySelector<HTMLElement>('button:not(:disabled)'))?.focus({ preventScroll: true });
      }
      return;
    }
    const shapes = list(item.elements);
    const selected = slideTargets(shapes).map(({ shape }) => shape).filter(value => shapeIds.includes(text(value.id)));
    if (selected.length) {
      if (heading) heading.textContent = local(['对象格式', 'Object format']);
      const caption = selected.length === 1
        ? text(selected[0]?.name || selected[0]?.id)
        : local([`已选 ${selected.length} 个对象`, `${selected.length} objects selected`]);
      slidePropertyContext.textContent = slidePropertyContext.title = caption;
      slidePropertyContext.hidden = false;
      if (host.signal) mountSlideGeometry(app, inspector, item, selected, change => app.act(() => host.write(change)), host.signal);
    }
    for (const shape of selected) {
      if (selected.length > 1) property(['对象', 'Object'], text(shape.name ?? shape.id));
      const embedded = obj(shape.embeddedObject);
      if (!embedded.kind) continue;
      const fallback = obj(embedded.fallback);
      property(['兼容对象', 'Compatibility object'], embedded.kind === 'linked' ? local(['链接对象', 'Linked object'])
        : local(['嵌入对象', 'Embedded object']));
      property(['对象名称', 'Object name'], text(embedded.name));
      property(['源程序标识', 'Program ID'], text(embedded.programId));
      property(['对象来源', 'Object source'], text(embedded.sourcePartPath ?? embedded.externalTarget)
        || local(['找不到源部件', 'Source part unavailable']));
      property(['源数据类型', 'Source content type'], text(embedded.mimeType));
      if (typeof embedded.byteLength === 'number') property(['源文件大小', 'Source size'], embedded.byteLength.toLocaleString() + ' B');
      if (typeof embedded.showAsIcon === 'boolean') property(['显示方式', 'Display as'],
        embedded.showAsIcon ? local(['图标', 'Icon']) : local(['内容', 'Content']));
      if (typeof embedded.automaticUpdate === 'boolean') property(['自动更新', 'Automatic update'],
        embedded.automaticUpdate ? local(['开启', 'On']) : local(['关闭', 'Off']));
      property(['关系 ID', 'Relationship ID'], text(embedded.relationshipId));
      property(['旧式形状 ID', 'Legacy shape ID'], text(embedded.shapeIdentifier));
      if (embedded.thumbnailWidth && embedded.thumbnailHeight) property(['后备图尺寸（EMU）', 'Fallback size (EMU)'],
        embedded.thumbnailWidth + ' × ' + embedded.thumbnailHeight);
      property(['预览图', 'Preview image'], text(fallback.mimeType) || local(['没有可用后备图', 'No fallback image']));
    }
    const details = element('details', 'slide-property-details');
    details.open = slideInfoExpanded ?? !selected.length;
    const info = element('div', 'slide-property-summary');
    const summary = element('summary', '', local(['幻灯片信息', 'Slide information']));
    summary.addEventListener('click', () => { slideInfoExpanded = !details.open });
    details.append(summary, info);
    property(['文件', 'File'], host.fileName, info);
    property(['幻灯片', 'Slide'], text(item.name) || String(host.index + 1), info);
    property(['版式', 'Layout'], text(obj(item.layout).name), info);
    property(['对象数量', 'Objects'], String(shapes.length), info);
    for (const comment of list(item.comments)) property(['批注', 'Comment'], text(comment.text), info);
    inspector.append(details);
  }

  return {
    render, deactivate,
    revealObjects: () => { slideObjectReveal = true },
    diagramMenu: (event: MouseEvent) => slideDiagramPane?.menu(event),
    syncDiagram(shape: Fields, nodeId: string) {
      if (host.pane === 'diagram' && !properties.hidden && slideDiagramPane && slideDiagramPane.shape.id === shape.id)
        slideDiagramPane.sync(nodeId);
    },
  };
}
