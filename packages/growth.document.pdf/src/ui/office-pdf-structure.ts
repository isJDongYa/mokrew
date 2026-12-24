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
import { pdfId, type PdfEdit } from './pdf-edit.js';
import { isList, numeric, object, records, stringValue } from '@mokrew/contracts/field-values';
import type { Fields } from '@mokrew/contracts/field-values';
import type { OfficeTools } from '@mokrew/document/ui/office-ribbon';

export function pdfStructureControls(tools: OfficeTools<PdfEdit>, value: unknown): HTMLButtonElement[] {
  const structure = object(value);
  const elements = records(structure.elements);
  const name = (item: Fields) => [stringValue(item.type), stringValue(item.title ?? item.alternateDescription),
    typeof item.ref === 'string' ? '#' + item.ref : ''].filter(Boolean).join(' · ');
  const editable = elements.filter(item => item.ref && !item.mismatchedParent);
  const edit = tools.action(['编辑结构标签', 'Edit structure tag'], 'tags', anchor => {
    tools.app.popups.menu(anchor, editable.map(item => ({ label: name(item), run: () => {
      const current = anchor.getBoundingClientRect();
      tools.app.form(current, [
        { id: 'role', label: tools.label(['角色', 'Role']), value: stringValue(item.type) },
        { id: 'alt', label: tools.label(['替代文字', 'Alternate description']), value: stringValue(item.alternateDescription), type: 'textarea' },
      ], values => tools.dispatch({ operation: 'setStructureElement', elementId: pdfId(item.id),
        ...(values.role !== item.type ? { role: values.role } : {}),
        ...(values.alt !== stringValue(item.alternateDescription) ? { alternateDescription: values.alt || null } : {}),
      }));
    } })));
  }, { disabled: !editable.length });
  const byRef = new Map(editable.map(item => [item.ref, item]));
  const parents = editable.flatMap(item => {
    const children = records(item.kids).filter(kid => kid.kind === 'element').map(kid => byRef.get(kid.ref));
    return children.length >= 2 && children.every((child): child is Fields => child !== undefined)
      ? [{ item, children }] : [];
  });
  const order = tools.action(['结构阅读顺序', 'Structure reading order'], 'list-ordered', anchor => {
    tools.app.popups.menu(anchor, parents.map(({ item, children }) => ({ label: name(item), run: () => {
      const position = anchor.getBoundingClientRect();
      tools.app.form(position, children.map((child, index) => ({ id: String(index),
        label: name(child), value: String(index + 1), type: 'number', step: '1',
      })), values => {
        const sorted = children.map((child, index) => ({ id: child.id, position: Number(values[String(index)]) }))
          .sort((a, b) => a.position - b.position);
        if (sorted.some((entry, index) => numeric(entry.position) !== index + 1)) {
          throw new Error(tools.label(['每个位置应有一个结构标签。', 'Each position must contain exactly one structure tag.']));
        }
        return tools.dispatch({ operation: 'setStructureOrder', parentId: pdfId(item.id), order: sorted.map(entry => pdfId(entry.id)) });
      });
    } })));
  }, { disabled: !parents.length });
  function tableOf(item: Fields): Fields | undefined {
    const seen = new Set<Fields>();
    let parent = byRef.get(item.parentRef);
    while (parent && !seen.has(parent)) {
      if (object(parent.effectiveRole).role === 'Table') return parent;
      seen.add(parent);
      parent = byRef.get(parent.parentRef);
    }
    return undefined;
  }
  const headers = editable.filter(item => object(item.effectiveRole).role === 'TH');
  const cells = editable.flatMap(item => {
    if (!['TD','TH'].includes(stringValue(object(item.effectiveRole).role))) return [];
    const table = tableOf(item);
    return table && headers.some(header => header !== item && tableOf(header) === table) ? [{ item, table }] : [];
  });
  const headerLinks = tools.action(['指定表格标题单元格', 'Set table header associations'], 'table', anchor => {
    tools.app.popups.menu(anchor, cells.map(({ item, table }) => ({ label: name(item), run: () => {
      const choices = headers.filter(header => header !== item && tableOf(header) === table);
      const authored = object(records(item.attributes).findLast(attribute => attribute.owner === 'Table')?.values).Headers;
      const keys = new Set<string>(isList(authored) ? authored.filter(id => typeof id === 'string') : []);
      tools.app.form(anchor.getBoundingClientRect(), choices.map(header => ({
        id: stringValue(header.id), label: name(header), value: typeof header.structureId === 'string' && keys.has(header.structureId) ? 'yes' : 'no',
        options: [{ value:'no', label:tools.label(['不关联', 'Unlinked']) }, { value:'yes', label:tools.label(['关联', 'Linked']) }],
      })), values => tools.dispatch({ operation:'setStructureTableHeaders', elementId:pdfId(item.id),
        headerIds:choices.filter(header => values[stringValue(header.id)] === 'yes').map(header => pdfId(header.id)) }));
    } })));
  }, { disabled:!cells.length });
  return elements.length ? [edit, order, ...(cells.length ? [headerLinks] : [])] : [];
}
