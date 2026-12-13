import { element } from './dom.js';
import { renderWordChart } from './word-chart.js';
import { renderWordInk } from './word-ink.js';
import { wordShapeOutline } from './word-shape-geometry.js';
import { renderWordPicture } from './word-picture.js';
import { numeric, object, records, stringValue } from './office-ribbon.js';
import type { Fields, OfficeTab } from './office-ribbon.js';
import type { OfficeView } from './office-workbench.js';

const percentage = (ratio: number) => (ratio * 100) + '%';
type Rect = { x: number; y: number; width: number; height: number };
const bounds = (node: Fields): Rect => ({
  x: numeric(node.x), y: numeric(node.y), width: numeric(node.width), height: numeric(node.height),
});
const clip = new Map([
  ['rightArrow', 'polygon(0 25%,72% 25%,72% 0,100% 50%,72% 100%,72% 75%,0 75%)'],
  ['leftArrow', 'polygon(100% 25%,28% 25%,28% 0,0 50%,28% 100%,28% 75%,100% 75%)'],
  ['chevron', 'polygon(0 0,72% 0,100% 50%,72% 100%,0 100%,28% 50%)'],
  ['diamond', 'polygon(50% 0,100% 50%,50% 100%,0 50%)'],
  ['triangle', 'polygon(50% 0,100% 100%,0 100%)'],
]);

function place(node: HTMLElement, item: Rect, parent: Rect) {
  Object.assign(node.style, { position: 'absolute', left: percentage((item.x - parent.x) / parent.width),
    top: percentage((item.y - parent.y) / parent.height), width: percentage(item.width / parent.width),
    height: percentage(item.height / parent.height) });
}

function words(node: Fields, local: Rect, scaleWidth: number) {
  const label = object(node.label);
  const value = stringValue(label.text);
  if (!value) return;
  const labelNode = element('span', 'word-diagram-label', value);
  const written = bounds(object(label.frame));
  if (written.width > 0 && written.height > 0) place(labelNode, written, local);
  else labelNode.style.inset = '4%';
  const alignment = label.alignment === 'l' ? 'start' : label.alignment === 'r' ? 'end' : 'center';
  labelNode.style.textAlign = alignment;
  labelNode.style.alignItems = alignment;
  if (label.color) labelNode.style.color = stringValue(label.color);
  if (label.bold) labelNode.style.fontWeight = 'bold';
  const size = numeric(label.fontSize) || 14;
  labelNode.style.fontSize = (size * 12_700 / scaleWidth * 100) + 'cqw';
  return labelNode;
}

function surfaces(items: Fields[], extent: Rect, scaleWidth: number, picture?: (id: string) => HTMLImageElement): HTMLElement[] {
  return items.flatMap(item => {
    const local = bounds(item);
    if (!local.width || !local.height) return [];
    const node = element('span', 'word-diagram-element');
    place(node, local, extent);
    if (item.modelId) node.dataset.diagramModel = stringValue(item.modelId);
    const rotation = numeric(item.rotation);
    if (rotation || item.flipH || item.flipV) {
      node.style.transform = 'rotate(' + rotation + 'deg) scale(' + (item.flipH ? -1 : 1) + ',' + (item.flipV ? -1 : 1) + ')';
    }
    if (item.kind === 'group') {
      const children = bounds(object(item.padding));
      if (children.width && children.height) node.append(...surfaces(records(item.items), children, scaleWidth, picture));
    } else if (item.kind === 'picture' && picture) {
      const image = picture(stringValue(item.resourceId));
      image.classList.add('word-diagram-picture');
      image.alt = '';
      const frame = renderWordPicture({ crop:item.crop }, image);
      Object.assign(frame.style, { width:'100%',height:'100%' });
      node.append(frame);
    } else if (item.kind === 'chart' || item.kind === 'ink') {
      const drawing = { width:local.width / 12_700, height:local.height / 12_700 };
      const rendered = item.kind === 'chart' ? renderWordChart({ ...drawing, chart:item.model }, '')
        : renderWordInk({ ...drawing, ink:item.model }, '');
      Object.assign(rendered.style, { width:'100%', height:'100%', inlineSize:'100%', blockSize:'100%' });
      node.append(rendered);
    } else if (Array.isArray(item.vectorPaths) && item.vectorPaths.length) {
      const ns = 'http://www.w3.org/2000/svg';
      const figure = document.createElementNS(ns, 'svg');
      figure.setAttribute('viewBox', '0 0 ' + local.width + ' ' + local.height);
      figure.setAttribute('aria-hidden', 'true');
      Object.assign(figure.style, { width: '100%', height: '100%', overflow: 'visible' });
      for (const value of item.vectorPaths) {
        const path = document.createElementNS(ns, 'path');
        path.setAttribute('d', stringValue(value));
        path.setAttribute('fill', 'none');
        path.setAttribute('stroke', stringValue(item.stroke) || 'currentColor');
        path.setAttribute('stroke-width', String(numeric(item.strokeWidth) || 6_350));
        figure.append(path);
      }
      node.append(figure);
    } else {
      const shape = element('span', 'word-diagram-shape');
      const form = stringValue(item.geometry);
      shape.dataset.geometry = form;
      const geometry = object(item.geometryDetail);
      const outline = picture || geometry.kind === 'custom' || records(geometry.adjustments).length
        ? wordShapeOutline({ ...item, fill:item.fill ?? 'transparent', stroke:item.stroke ?? 'transparent' }) : undefined;
      if (outline) shape.append(outline);
      else {
        shape.style.backgroundColor = stringValue(item.fill) || 'transparent';
        if (item.stroke && item.stroke !== 'transparent') {
          shape.style.border = 'solid ' + stringValue(item.stroke);
          shape.style.borderWidth = 'max(0.3px,' + (numeric(item.strokeWidth) || 6_350) / scaleWidth * 100 + 'cqw)';
        }
        if (form === 'roundRect') shape.style.borderRadius = '12% / 18%';
        else if (form === 'ellipse') shape.style.borderRadius = '50%';
        else if (clip.has(form)) shape.style.clipPath = clip.get(form)!;
      }
      node.append(shape);
      const content = words(item, local, scaleWidth);
      if (content) node.append(content);
    }
    return [node];
  });
}

export function renderWordDiagram(drawing: Fields, unavailable: string): HTMLElement {
  const content = object(drawing.diagram);
  const frame = element('span', 'word-diagram');
  const width = numeric(drawing.width) || 432;
  const height = numeric(drawing.height) || 252;
  frame.style.width = width + 'pt';
  frame.style.height = height + 'pt';
  const labels = records(content.nodes).filter(node => node.type === 'node' || node.type === 'assistant')
    .map(node => stringValue(node.text)).filter(Boolean);
  const label = stringValue(drawing.alt || drawing.name) || unavailable;
  frame.setAttribute('role', 'img');
  frame.setAttribute('aria-label', labels.length ? label + '. ' + labels.join(' · ') : label);
  const items = records(content.cachedDrawing);
  const scaleWidth = width * 12_700;
  if (items.length) frame.append(...surfaces(items, { x: 0, y: 0, width: scaleWidth, height: height * 12_700 }, scaleWidth));
  else frame.append(element('span', 'word-diagram-fallback', labels.length ? labels.join(' · ') : unavailable));
  return frame;
}

export function renderWordShapeGroup(drawing: Fields, label: string, picture: (id: string) => HTMLImageElement): HTMLElement {
  const group = object(drawing.group);
  const viewport = bounds(object(group.viewport));
  const frame = element('span', 'word-diagram word-shape-group');
  frame.dataset.wordShapeGroup = stringValue(drawing.drawingId ?? drawing.id);
  if (group.kind === 'locked-canvas') frame.dataset.wordLockedCanvas = '';
  frame.style.width = (numeric(drawing.width) || 180) + 'pt';
  frame.style.height = (numeric(drawing.height) || 100) + 'pt';
  frame.setAttribute('role', 'img');
  frame.setAttribute('aria-label', stringValue(drawing.alt || drawing.name) || label);
  if (viewport.width > 0 && viewport.height > 0) {
    const items=records(group.items);
    const layers=surfaces(items,viewport,viewport.width,picture);
    if (group.kind!=='locked-canvas' && layers.length===1 && items[0]?.kind==='group') {
      const members=records(items[0].items);
      for (const node of layers[0]!.querySelectorAll<HTMLElement>(':scope > [data-diagram-model]')) {
        const member=members.find(m=>m.modelId===node.dataset.diagramModel);
        if(!member) continue;
        node.dataset.wordGroupChild=node.dataset.diagramModel;
        node.dataset.wordGroupLabel=stringValue(member.name || member.geometry || member.kind)+' '+node.dataset.diagramModel;
      }
    }
    frame.append(...layers);
  }
  return frame;
}

export function clearDiagramNode(frame: HTMLElement) {
  delete frame.dataset.wordDiagramNode;
  frame.querySelector('[data-word-node-active]')?.removeAttribute('data-word-node-active');
}

export function bindDiagramNodes(frame: HTMLElement, drawing: Fields, selected: (frame: HTMLElement) => void) {
  const nodes = records(object(drawing.diagram).nodes);
  const models = new Map(nodes.map(node => [stringValue(node.id), node]));
  let wasSelected = false;
  frame.addEventListener('pointerdown', () => { wasSelected = frame.hasAttribute('data-selected') });
  frame.addEventListener('click', event => {
    if (event.defaultPrevented || event.button !== 0 || !frame.hasAttribute('data-selected')) return;
    window.getSelection()?.removeAllRanges();
    frame.focus({ preventScroll: true });
    clearDiagramNode(frame);
    // A presentation shape carries a different id from the editable data node.
    if (wasSelected && event.target instanceof Element) {
      const visual = event.target.closest<HTMLElement>('[data-diagram-model]');
      const model = models.get(visual?.dataset.diagramModel ?? '');
      const source = model?.presentationAssociationId ? models.get(stringValue(model.presentationAssociationId)) : model;
      if (visual && source && (source.type === 'node' || source.type === 'assistant')) {
        visual.dataset.wordNodeActive = '';
        frame.dataset.wordDiagramNode = stringValue(source.id);
      }
    }
    selected(frame);
  });
}

export function wordDiagramRibbon(view: OfficeView, drawing: Fields, readOnly: boolean): OfficeTab {
  const tools = view.tools;
  const diagram = object(drawing.diagram);
  const drawingId = stringValue(drawing.drawingId);
  const cache = object(diagram.parts).drawing;
  const editable = !readOnly && drawingId;
  const active = records(diagram.nodes).find(node => node.id && node.id === drawing.selectedNodeId);
  const hierarchy = records(diagram.hierarchy);
  const level = (direction: 'promote' | 'demote') => {
    const promote = direction === 'promote';
    const options = hierarchy.filter(node => (!active || active.id === node.id) && node[promote ? 'canPromote' : 'canDemote'] === true).map(node => {
      const name = stringValue(node.title) || tools.label(['空节点', 'Empty node']);
      const label = '  '.repeat(Math.max(0, numeric(node.depth) - 1)) + name;
      return [stringValue(node.id), [label, label]] as const;
    });
    return tools.form(promote ? ['提升层级', 'Promote node'] : ['降低层级', 'Demote node'],
      promote ? 'arrow-up' : 'arrow-down', [{ id: 'nodeId', label: ['节点', 'Node'], options }],
      editable && options.length ? values => ({ kind: 'word.changeDiagramLevel', drawingId, nodeId: values.nodeId, direction }) : undefined);
  };
  return { ...tools.tab('word-diagram', ['SmartArt 设计', 'SmartArt Design'],
    tools.group(['图形', 'Diagram'],
      tools.form(['编辑节点文字', 'Edit node text'], 'pencil', [{ id: 'text', label: ['节点文字', 'Node text'], value: stringValue(active?.text) }],
        editable && active ? values => ({ kind: 'word.updateDiagram', drawingId, nodes: [{ id: active.id, text: values.text }] }) : undefined),
      tools.form(['添加节点', 'Add node'], 'plus', [{ id: 'text', label: ['节点文字', 'Node text'] }],
        editable && diagram.canAppendNode === true ? values => ({ kind: 'word.insertDiagramNode', drawingId, text: values.text }) : undefined),
      tools.command(['刷新图形', 'Refresh drawing'], 'rotate-cw', editable && cache
        ? { kind: 'word.refreshDiagramDrawing', drawingId } : undefined)),
    ...(hierarchy.length ? [tools.group(['层级', 'Hierarchy'], level('promote'), level('demote'))] : [])),
  contextual: true };
}
