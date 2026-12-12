import { pptxInsertableConnectorPresets, pptxInsertableShapePresets } from '@mokrew/document/drawing/pptx-drawing-presets';
import { button, element } from './dom.js';
import type { Caption, OfficeOption, OfficeTools } from './office-ribbon.js';
import type { SlideDrawingTool } from './slide-canvas-controls.js';

const catalog = [
  { label: ['基本形状', 'Basic shapes'], items: [
    ['rect', ['矩形', 'Rectangle']], ['roundRect', ['圆角矩形', 'Rounded rectangle']], ['ellipse', ['椭圆', 'Ellipse']],
    ['triangle', ['三角形', 'Triangle']], ['rtTriangle', ['直角三角形', 'Right triangle']], ['diamond', ['菱形', 'Diamond']],
    ['hexagon', ['六边形', 'Hexagon']], ['parallelogram', ['平行四边形', 'Parallelogram']],
  ] },
  { label: ['箭头', 'Block arrows'], items: [
    ['rightArrow', ['右箭头', 'Right arrow']], ['leftArrow', ['左箭头', 'Left arrow']], ['chevron', ['V 形箭头', 'Chevron']],
    ['leftRightArrow', ['双向箭头', 'Left-right arrow']],
  ] },
  { label: ['星形', 'Stars'], items: [
    ['star5', ['星形', 'Star']], ['star8', ['八角星', 'Eight-point star']],
  ] },
  { label: ['自由路径', 'Freeform paths'], items: [
    ['freeform', ['自由绘制', 'Freeform']], ['curve', ['曲线', 'Curve']],
  ] },
  { label: ['连接线', 'Connectors'], items: [
    ['straightConnector1', ['直线连接符', 'Straight connector']],
    ['bentConnector2', ['单折角连接符', 'One-bend connector']], ['bentConnector3', ['双折角连接符', 'Two-bend connector']],
    ['bentConnector4', ['三折角连接符', 'Three-bend connector']], ['bentConnector5', ['四折角连接符', 'Four-bend connector']],
    ['curvedConnector2', ['单弯曲连接符', 'One-curve connector']], ['curvedConnector3', ['双弯曲连接符', 'Two-curve connector']],
    ['curvedConnector4', ['三弯曲连接符', 'Three-curve connector']], ['curvedConnector5', ['四弯曲连接符', 'Four-curve connector']],
  ] },
] as const satisfies readonly { label: Caption; items: readonly OfficeOption[] }[];

const captions = new Map<string, Caption>(catalog.flatMap<OfficeOption>(group => [...group.items]));
const connectors = new Set(pptxInsertableConnectorPresets);
const insertable = new Set([...pptxInsertableShapePresets, ...pptxInsertableConnectorPresets]);
const recentKey = 'mokrew:pptx:recent-drawing-presets';
const namespace = 'http://www.w3.org/2000/svg';
const freeformPreview = { freeform: 'M 2,19 L 10,5 L 19,15 L 30,4', curve: 'M 2,19 C 11,0 16,0 19,13 C 22,25 26,18 30,5' };

function recentPresets(): string[] {
  try {
    const value: unknown = JSON.parse(localStorage.getItem(recentKey) ?? '[]');
    return Array.isArray(value) ? [...new Set(value.filter((id): id is string => typeof id === 'string' && insertable.has(id)))] : [];
  } catch {
    return [];
  }
}

export function rememberSlideDrawingPreset(preset: string): void {
  if (!insertable.has(preset)) return;
  try {
    localStorage.setItem(recentKey, JSON.stringify([preset, ...recentPresets().filter(id => id !== preset)].slice(0, 8)));
  } catch { /* The saved document is independent of optional workbench preferences. */ }
}

export async function openSlideShapePicker(tools: OfficeTools, anchor: HTMLElement, pick: (tool: SlideDrawingTool) => void,
  onClose: () => void): Promise<void> {
  const { resolveDrawingShapeGeometry } = await import('@mokrew/document/drawing/shape-geometry-core');
  if (!anchor.isConnected) { onClose(); return }
  const panel = element('div', 'menu office-slide-shape-picker');
  panel.setAttribute('role', 'menu');
  panel.setAttribute('aria-label', tools.label(['形状库', 'Shape gallery']));
  let dismiss: (() => void) | undefined;
  let dismissHint: (() => void) | undefined;
  let hintTimer: number | undefined;
  const hideHint = () => { clearTimeout(hintTimer); dismissHint?.(); dismissHint = undefined };

  function group(label: Caption, items: readonly OfficeOption[], recent = false): void {
    const list = element('div', 'office-slide-shape-category');
    const name = tools.label(label);
    list.setAttribute('role', 'group');
    list.setAttribute('aria-label', name);
    if (recent) list.dataset.slideRecentShapes = '';
    const heading = element('div', 'office-slide-shape-category-label', name);
    heading.setAttribute('aria-hidden', 'true');
    const grid = element('div', 'office-slide-shape-grid');
    for (const [preset, caption] of items) {
      const title = tools.label(caption);
      const custom = preset === 'freeform' || preset === 'curve' ? preset : undefined;
      const geometry = custom ? { paths: [{ d: freeformPreview[custom], fill: 'none', stroke: true }] }
        : resolveDrawingShapeGeometry({ kind: 'preset', preset, adjustments: [] }, 32, 24);
      const available = Boolean(custom || insertable.has(preset) && 'paths' in geometry);
      const tile = button(title, () => {
        if (!available) return;
        dismiss?.();
        pick(custom ? { kind: custom } : connectors.has(preset) ? { kind: 'connector', preset } : { kind: 'preset', preset });
      }, undefined, 'office-slide-shape-choice');
      tile.dataset.slideShapePreset = preset;
      tile.setAttribute('role', 'menuitem');
      tile.disabled = !available;
      const hint = available ? title : tools.label([`${title} · 暂不支持插入`, `${title} · Insertion unavailable`]);
      if (!available) tile.setAttribute('aria-description', hint);
      const vector = document.createElementNS(namespace, 'svg');
      vector.setAttribute('viewBox', '-2 -2 36 28');
      vector.setAttribute('aria-hidden', 'true');
      if ('paths' in geometry) for (const shape of geometry.paths) {
        const path = document.createElementNS(namespace, 'path');
        path.setAttribute('d', shape.d);
        path.setAttribute('fill', shape.fill === 'none' ? 'none' : 'var(--accent-fill)');
        path.setAttribute('stroke', shape.stroke ? 'currentColor' : 'none');
        vector.append(path);
      }
      tile.replaceChildren(vector);
      const schedule = () => {
        hideHint();
        hintTimer = window.setTimeout(() => {
          if (!tile.isConnected) return;
          const tooltip = element('div', 'workbench-hint', hint);
          tooltip.setAttribute('role', 'tooltip');
          dismissHint = tools.app.popups.open(tile, tooltip, false, false, 'bottom', undefined, true);
        }, 280);
      };
      tile.addEventListener('pointerenter', schedule);
      tile.addEventListener('pointerleave', hideHint);
      tile.addEventListener('focus', () => { if (tile.matches(':focus-visible')) schedule() });
      tile.addEventListener('blur', hideHint);
      grid.append(tile);
    }
    list.append(heading, grid);
    panel.append(list);
  }

  const recent = recentPresets().flatMap<OfficeOption>(preset => {
    const caption = captions.get(preset);
    return caption ? [[preset, caption]] : [];
  });
  if (recent.length) group(['最近使用', 'Recently used'], recent, true);
  for (const { label, items } of catalog) group(label, items);
  panel.addEventListener('keydown', event => {
    if (!['ArrowLeft', 'ArrowRight', 'ArrowUp', 'ArrowDown', 'Home', 'End'].includes(event.key)) return;
    const tiles = [...panel.querySelectorAll<HTMLButtonElement>('.office-slide-shape-choice:not(:disabled)')];
    const current = document.activeElement as HTMLButtonElement;
    const index = tiles.indexOf(current);
    const grid = current?.parentElement;
    const columns = grid ? getComputedStyle(grid).gridTemplateColumns.split(' ').length : 1;
    const step = { ArrowLeft: -1, ArrowRight: 1, ArrowUp: -columns, ArrowDown: columns }[event.key];
    const next = event.key === 'Home' ? 0 : event.key === 'End' ? tiles.length - 1 : index + (step ?? 0);
    event.preventDefault();
    tiles[Math.max(0, Math.min(tiles.length - 1, next))]?.focus();
  });
  dismiss = tools.app.popups.open(anchor, panel, true, false, 'bottom', () => { hideHint(); onClose() });
}
