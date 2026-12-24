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
import type { Workbench } from '@mokrew/growth.web/ui/web';
import { element, icon, input } from '@mokrew/workbench/ui/elements';
import { isList, object as obj, records as list, stringValue as text, type Fields } from '@mokrew/contracts/field-values';
import { officeLabel, type Caption } from '@mokrew/workbench/ui/values';

type LayerEdit = { operation: 'setOptionalContentGroupVisibility'; groupId: string; visible: boolean };

export function createPdfLayers(app: Workbench, load: () => Promise<void>, save: (edit: LayerEdit) => Promise<unknown>) {
  const local = (caption: Caption) => officeLabel(app, caption);
  const root = element('div', 'office-side-content pdf-layers');
  const collapsed = new Set<string>();
  const overrides: Record<string, boolean> = {};
  Reflect.setPrototypeOf(overrides,null);

  function render(snapshot: Fields, editable: boolean): void {
    root.replaceChildren();
    const info = obj(snapshot.optionalContent);
    const groups = new Map(list(info.groups).map(group => [text(group.id), group]));
    const config = obj(info.defaultConfig);
    const values = obj(snapshot.layerVisibility);
    const ids = (items: unknown) => isList(items) ? items.filter((item): item is string => typeof item === 'string') : [];
    const locked = new Set(ids(config.locked));
    const on = new Set(ids(config.on));
    const off = new Set(ids(config.off));
    const radio = isList(config.radioButtonGroups) ? config.radioButtonGroups.map(ids) : [];
    const visible = (id: string) => editable ? on.has(id) || !off.has(id) && config.baseState !== 'OFF' : values[id] === true;
    const notice=element('p','pdf-layer-purpose muted',local(editable
      ? ['编辑文件中的默认图层状态。打印可见性由 PDF 设置。','Editing the saved default layer state. PDF settings determine print visibility.']
      : ['仅影响当前视图。打印可见性由 PDF 设置。','Affects the current view. PDF settings determine print visibility.']));
    if (groups.size) root.append(notice);
    function addLayer(id: string, parent: HTMLElement): void {
      const group = groups.get(id);
      if (!group) return;
      groups.delete(id);
      const name = text(group.name) || id;
      const control = input(name, '', 'checkbox');
      control.dataset.pdfLayerId=id;
      control.checked = visible(id);
      const blockedByPeer=!control.checked && radio.some(members =>
        members.includes(id) && members.some(other => other !== id && locked.has(other) && visible(other)));
      control.disabled=locked.has(id) || blockedByPeer;
      if (control.disabled) control.setAttribute('aria-description',local(locked.has(id)
        ? ['此图层已在 PDF 中锁定。','This layer is locked in the PDF.']
        : ['互斥组中的另一个图层已锁定为可见。','Another layer in this exclusive group is locked on.']));
      control.addEventListener('change', () => app.act(async () => {
        const focus=window.document.activeElement===control;
        if (!control.isConnected || !root.contains(control)) return;
        const next = control.checked;
        if (editable) {
          control.disabled = true;
          try { await save({ operation: 'setOptionalContentGroupVisibility', groupId: id, visible: next }); }
          finally { if (control.isConnected) { control.disabled = false; control.checked = visible(id) } }
        } else {
          overrides[id] = next;
          if (next) for (const members of radio) if (members.includes(id)) {
            for (const other of members) if (other !== id && !locked.has(other)) overrides[other] = false;
          }
          await load();
        }
        if (focus && root.isConnected && window.document.activeElement===window.document.body) {
          root.querySelector<HTMLInputElement>(`[data-pdf-layer-id="${CSS.escape(id)}"]:enabled`)?.focus({preventScroll:true});
        }
      }));
      const row = element('label', 'pdf-layer');
      const eye=icon(control.checked?'eye':'eye-off');
      eye.classList.add('pdf-layer-eye');
      row.append(control,eye,element('span','',name));
      if (locked.has(id)) row.append(icon('lock'));
      parent.append(row);
    }
    function addOrder(items: Fields[], parent: HTMLElement, path=''): void {
      for (const [index,item] of items.entries()) {
        if (item.kind === 'group') addLayer(text(item.groupId), parent);
        else if (item.kind === 'section') {
          const section=element('details','pdf-layer-section');
          const group=path+'/'+index;
          section.open=!collapsed.has(group);
          const heading=element('summary','pdf-layer-caption',text(item.label) || local(['图层组','Layer group']));
          heading.addEventListener('keydown',event=>{
            if (event.isComposing || !['Enter',' '].includes(event.key)) return;
            event.preventDefault();
            if (!event.repeat) section.open=!section.open;
          });
          section.append(heading);
          section.addEventListener('toggle',()=>{
            if (!root.contains(section)) return;
            if (section.open) collapsed.delete(group);
            else collapsed.add(group);
          });
          addOrder(list(item.children),section,group);
          if (section.querySelector('input')) parent.append(section);
        }
      }
    }
    addOrder(list(config.order), root);
    for (const id of groups.keys()) addLayer(id, root);
  }

  return {
    root, render,
    // Reading overrides belong to this view. Editing starts from the saved configuration.
    preview(reading: boolean) {
      return reading ? { layerVisibility: { ...overrides } } : { baseLayerConfig: true, textHitGeometry: true };
    },
  };
}
