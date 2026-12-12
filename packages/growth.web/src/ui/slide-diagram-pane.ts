import { button, element, input } from './dom.js';
import { object, officeLabel, records, stringValue } from './office-ribbon.js';
import type { Caption, Fields } from './office-ribbon.js';
import type { Workbench } from './web.js';

export function slideDiagramNodes(shape: Fields): Fields[] {
  const diagram = object(shape.diagram);
  const byId = new Map(records(diagram.nodes).filter(node => node.editable === true).map(node => [node.id, node]));
  const order: unknown[] = Array.isArray(diagram.semanticOrder) ? diagram.semanticOrder : [];
  return order.flatMap(id => {
    const node = byId.get(id);
    return node ? [node] : [];
  });
}

export function mountSlideDiagramPane(app: Workbench, host: HTMLElement, shape: Fields, select: (id: string) => void,
  write: (kind: string, values: Fields) => Promise<void>) {
  const local = (caption: Caption) => officeLabel(app, caption);
  const diagram = object(shape.diagram);
  const nodes = slideDiagramNodes(shape);
  const hierarchy = new Map(records(diagram.hierarchy).map(node => [node.id, node]));
  const pane = element('div', 'office-slide-diagram-pane');
  const list = element('div', 'office-slide-diagram-node-list');
  list.setAttribute('role', 'group');
  list.setAttribute('aria-label', local(['图示节点', 'SmartArt nodes']));
  const drafts = new Map<string, string>();
  let current: Fields | undefined;
  let composing = false;
  let pending = false;

  const rows = nodes.map((node, index) => {
    const title = stringValue(node.text) || local([`节点 ${index + 1}`, `Node ${index + 1}`]);
    const row = button(title, () => select(stringValue(node.id)), undefined, 'office-nav-item');
    row.dataset.slideDiagramFocus = stringValue(node.id);
    const depth = Number(hierarchy.get(node.id)?.depth);
    row.style.setProperty('--diagram-depth', depth > 0 ? String(Math.min(depth - 1, 7)) : '0');
    row.title = title;
    list.append(row);
    return { node, row };
  });

  const fieldLabel = local(['节点文字', 'Node text']);
  const field = input(fieldLabel);
  field.dir = 'auto';
  field.placeholder = '';
  field.required = true;
  field.maxLength = 4096;
  field.dataset.slideDiagramFocus = 'text';
  const form = element('form', 'office-slide-diagram-text');
  const apply = button(local(['应用节点文字', 'Apply node text']), () => {});
  apply.type = 'submit';
  apply.dataset.slideDiagramFocus = 'apply';
  const label = element('label', '', fieldLabel);
  label.append(field);
  form.append(label, apply);

  const options = (node: Fields) => {
    const level = hierarchy.get(node.id);
    const positions: { value: string; label: string }[] = [];
    if (diagram.canInsert === true || level?.canInsertSibling === true) positions.push(
      { value: 'after', label: local(['之后', 'After']) }, { value: 'before', label: local(['之前', 'Before']) },
    );
    if (level?.canInsertChild === true) positions.push({ value: 'child', label: local(['下一级', 'As child']) });
    return positions;
  };
  const insert = button(local(['插入节点', 'Insert node']), event => {
    if (!current) return;
    const nodeId = current.id;
    const placements = options(current);
    if (!placements.length) return;
    app.form(event.currentTarget as HTMLElement, [
      { id: 'position', label: local(['位置', 'Position']), value: placements[0]!.value, options: placements },
      { id: 'text', label: fieldLabel },
    ], values => write('insertDiagramNode', { nodeId, position: values.position, text: values.text }),
    local(['插入', 'Insert']), undefined, { label: local(['插入图示节点', 'Insert SmartArt node']) });
  }, 'plus');
  const remove = button(local(['删除节点', 'Delete node']), () => {
    const nodeId = current?.id;
    if (nodeId) app.act(() => write('deleteDiagramNode', { nodeId }));
  }, 'trash-2');
  const changeLevel = (direction: 'promote' | 'demote', caption: Caption, glyph: string) =>
    button(local(caption), () => {
      const nodeId = current?.id;
      if (nodeId) app.act(() => write('changeDiagramNodeLevel', { nodeId, direction }));
    }, glyph);
  const promote = changeLevel('promote', ['提升层级', 'Promote node'], 'indent-decrease');
  const demote = changeLevel('demote', ['降低层级', 'Demote node'], 'indent-increase');
  insert.dataset.slideDiagramFocus = 'insert';
  remove.dataset.slideDiagramFocus = 'delete';
  promote.dataset.slideDiagramFocus = 'promote';
  demote.dataset.slideDiagramFocus = 'demote';
  const actions = element('div', 'office-slide-diagram-structure');
  actions.append(insert, remove, promote, demote);

  const updateApply = () => {
    apply.disabled = pending || composing || !current || !field.value.trim() || field.value === current.text;
  };
  field.addEventListener('compositionstart', () => { composing = true; updateApply() });
  field.addEventListener('compositionend', () => { composing = false; updateApply() });
  field.addEventListener('input', () => {
    if (current) drafts.set(stringValue(current.id), field.value);
    updateApply();
  });
  form.addEventListener('submit', event => {
    event.preventDefault();
    if (!current || apply.disabled) return;
    const nodeId = stringValue(current.id);
    const value = field.value;
    pending = true;
    updateApply();
    app.act(async () => {
      try {
        await write('setDiagramNodeText', { nodeId, text: value });
        drafts.delete(nodeId);
      } finally {
        pending = false;
        updateApply();
      }
    });
  });

  function sync(nodeId: string): void {
    const next = nodes.find(node => node.id === nodeId);
    if (current !== next) field.value = next ? drafts.get(nodeId) ?? stringValue(next.text) : '';
    current = next;
    for (const { node, row } of rows) row.setAttribute('aria-pressed', String(node === current));
    field.disabled = !current;
    const level = current && hierarchy.get(current.id);
    insert.disabled = !current || !options(current).length;
    remove.disabled = !current || diagram.canDelete !== true && level?.canDelete !== true;
    promote.disabled = level?.canPromote !== true;
    demote.disabled = level?.canDemote !== true;
    remove.title = remove.disabled ? local(['当前版式必须保留此节点', 'The current layout must retain this node']) : '';
    updateApply();
  }

  pane.append(list, form, actions);
  if (!nodes.length) pane.replaceChildren(element('p', 'muted', local(['此图示版式没有可编辑的节点。', 'This SmartArt layout has no editable nodes.'])));
  host.append(pane);
  return { pane, sync, shape };
}
