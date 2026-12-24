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
import { button, cursor, element, input } from '@mokrew/workbench/ui/elements';
import { itemAt, isList, object, records, solidColor, stringValue } from '@mokrew/contracts/field-values';
import { officeLabel } from '@mokrew/workbench/ui/values';
import type { Caption } from '@mokrew/workbench/ui/values';
import type { Fields } from '@mokrew/contracts/field-values';
import type { Workbench } from '@mokrew/growth.web/ui/web';

const pendingDiagramText = new WeakMap<Fields,Map<string,string>>();

export function slideDiagramNodes(shape: Fields): Fields[] {
  const diagram = object(shape.diagram);
  const byId = new Map(records(diagram.nodes).filter(node => node.editable === true).map(node => [node.id, node]));
  const order: unknown[] = isList(diagram.semanticOrder) ? diagram.semanticOrder : [];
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
  const drafts = pendingDiagramText.get(shape) ?? new Map<string, string>();
  pendingDiagramText.set(shape,drafts);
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
    if (level?.canInsertParent === true) positions.push({ value:'parent', label:local(['上一级','As parent']) });
    return positions;
  };
  const insert = button(local(['插入节点', 'Insert node']), event => {
    if (!current) return;
    const nodeId = current.id;
    const placements = options(current);
    if (!placements.length) return;
    app.form(event.currentTarget as HTMLElement, [
      { id: 'position', label: local(['位置', 'Position']), value: itemAt(placements, 0).value, options: placements },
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
  const insertionChoices: [string, Caption][] = [
    ['child',['在下方添加项目','Add shape below']], ['parent',['在上方添加项目','Add shape above']],
    ['after',['在后面添加项目','Add shape after']], ['before',['在前面添加项目','Add shape before']],
    ['assistant',['添加助理','Add assistant']],
  ];
  const placements = insertionChoices.map(([position,caption]) => {
    const action = button(local(caption), () => {
      const nodeId = current?.id;
      if (nodeId) app.act(() => write('insertDiagramNode', { nodeId, position, text: '', emptyNode: true }));
    }, 'plus');
    action.dataset.slideDiagramFocus = position;
    if (position === 'assistant') action.title = local(['此版式不含助理分支','This layout has no assistant branch']);
    return { action, position };
  });
  actions.append(...placements.map(item => item.action));
  const alignment = element('div', 'office-slide-diagram-structure');
  alignment.setAttribute('role', 'group');
  alignment.setAttribute('aria-label', local(['对齐文本', 'Align text']));
  const anchors: [string, Caption][] = [
    ['top', ['顶端对齐', 'Align top']], ['middle', ['垂直居中', 'Align middle']], ['bottom', ['底端对齐', 'Align bottom']],
  ];
  const alignmentButtons = anchors.map(([anchor, caption]) => {
    const action = button(local(caption), () => {
      const nodeId = current?.id;
      if (nodeId && current?.anchor !== anchor) app.act(() => write('setDiagramNodeText', { nodeId, anchor }));
    });
    action.dataset.slideDiagramFocus = 'anchor-' + anchor;
    alignment.append(action);
    return { action, anchor };
  });

  const branchLayout = element('div', 'office-slide-diagram-structure');
  branchLayout.setAttribute('role', 'group');
  branchLayout.setAttribute('aria-label', local(['子级布局', 'Subordinate layout']));
  const branchStyles: [string, Caption][] = [
    ['std', ['标准', 'Standard']], ['hang', ['两者', 'Both']], ['l', ['左悬挂', 'Left hanging']], ['r', ['右悬挂', 'Right hanging']],
  ];
  const branchButtons = branchStyles.map(([value, caption]) => {
    const action = button(local(caption), () => {
      const nodeId = current?.id;
      if (nodeId && hierarchy.get(nodeId)?.branchLayout !== value)
        app.act(() => write('setDiagramLayout', { nodeId, branchLayout: value }));
    });
    action.dataset.slideDiagramFocus = 'branch-' + value;
    branchLayout.append(action);
    return { action, value };
  });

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
    const enabled = current ? options(current) : [];
    for (const {action,position} of placements) action.disabled = !enabled.some(item => item.value === position);
    for (const { action, anchor } of alignmentButtons) {
      action.disabled = !current;
      action.setAttribute('aria-pressed', String(current?.anchor === anchor));
    }
    const level = current && hierarchy.get(current.id);
    for (const { action, value } of branchButtons) {
      action.disabled = !level?.branchLayout;
      action.setAttribute('aria-pressed', String(level?.branchLayout === value));
    }
    insert.disabled = !current || !options(current).length;
    remove.disabled = !current || diagram.canDelete !== true && level?.canDelete !== true;
    promote.disabled = level?.canPromote !== true;
    demote.disabled = level?.canDemote !== true;
    remove.title = remove.disabled ? local(['当前版式必须保留此节点', 'The current layout must retain this node']) : '';
    updateApply();
  }

  function menu(event: MouseEvent, editing = false) {
    if (!current || composing) return;
    event.preventDefault();
    event.stopPropagation();
    const nodeId = stringValue(current.id);
    const anchor = cursor(event);
    const level = hierarchy.get(nodeId);
    const siblings = level ? records(diagram.hierarchy).filter(node => node.parentId === level.parentId) : nodes;
    const at = siblings.findIndex(node => node.id === nodeId);
    const movable = level || diagram.canInsert === true;
    const drawingIds = isList(current.drawingIds) ? current.drawingIds : [];
    const card = records(diagram.drawing).find(node=>drawingIds.includes(node.diagramModelId));
    const paragraph = records(object(card?.textBody).paragraphs)[0];
    const run = records(paragraph?.runs)[0];
    const draft = field.value !== current.text ? field.value : undefined;
    const applyFormat = (format:Fields) => write('setDiagramNodeText',{nodeId,format,...(draft === undefined ? {} : { text:draft })});
    const move = (caption:Caption,direction:string,enabled:boolean) => ({
      label:local(caption),disabled:!enabled || draft !== undefined && !draft.trim(),
      run:() => app.act(() => write('changeDiagramNodeLevel',{nodeId,direction,...(draft === undefined ? {} : {draftText:draft})})),
    });
    const focus = (key:string) => host.querySelector<HTMLElement>('[data-slide-diagram-focus="'+ CSS.escape(key) +'"]')?.focus();
    app.popups.menu(anchor,[
      move(['升级','Promote'],'promote',level?.canPromote === true),
      move(['降级','Demote'],'demote',level?.canDemote === true),
      move(['前移','Move earlier'],'earlier',!!movable && at>0),
      move(['后移','Move later'],'later',!!movable && at>=0 && at<siblings.length-1),
      { label:local(['字体','Font']),separated:true,run:() => app.form(anchor,[
        {id:'family',label:local(['字体','Font']),value:stringValue(run?.fontFamily)},
        {id:'size',label:local(['字号','Size']),type:'number',value:stringValue(run?.fontSize) || '18'},
      ],values=>applyFormat({fontSize:Number(values.size),...(values.family ? {fontFamily:values.family} : {})})) },
      { label:local(['段落','Paragraph']),run:() => app.form(anchor,[
        {id:'alignment',label:local(['对齐','Alignment']),value:stringValue(paragraph?.alignment) || 'left',options:[
          {value:'left',label:local(['左对齐','Left'])},{value:'center',label:local(['居中','Center'])},
          {value:'right',label:local(['右对齐','Right'])},{value:'justify',label:local(['两端对齐','Justify'])},
        ]},
      ],values=>applyFormat({alignment:values.alignment})) },
      { label:local(editing ? ['退出文本编辑','Exit text editing'] : ['编辑文字','Edit text']),run:() => focus(editing ? nodeId : 'text') },
      { label:local(['设置对象格式','Format object']),run:() => app.form(anchor,[
        {id:'fill',label:local(['节点填充','Node fill']),type:'color',value:solidColor(card?.fill)},
        {id:'outline',label:local(['节点轮廓','Node outline']),type:'color',value:solidColor(card?.line)},
      ],values=>applyFormat({fill:{color:values.fill},line:{color:values.outline}})) },
    ]);
  }
  field.addEventListener('contextmenu',event => menu(event,true));
  pane.append(list, form, alignment, actions);
  if (hierarchy.size) pane.append(branchLayout);
  if (!nodes.length) pane.replaceChildren(element('p', 'muted', local(['此图示版式没有可编辑的节点。', 'This SmartArt layout has no editable nodes.'])));
  host.append(pane);
  return { pane, sync, shape, menu };
}
