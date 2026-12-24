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
import type { PdfEdit } from './pdf-edit.js';
import { numeric, records, stringValue } from '@mokrew/contracts/field-values';
import type { Fields } from '@mokrew/contracts/field-values';
import type { OfficeOption, OfficeTools } from '@mokrew/document/ui/office-ribbon';

export function pdfBookmarkTools(tools: OfficeTools<PdfEdit>, outline: unknown, currentPage: number) {
  const options: OfficeOption[] = [];
  const byId = new Map<string, Fields>();
  const parents = new Map<string, string>();
  function collect(items: Fields[], parent = '', depth = 0) {
    for (const item of items) {
      const id = stringValue(item.id);
      if (!id || byId.has(id)) continue;
      const title = stringValue(item.title) || tools.label(['未命名书签', 'Untitled bookmark']);
      const label = '\u00a0\u00a0'.repeat(depth) + title;
      options.push([id, [label, label]]);
      byId.set(id, item);
      parents.set(id, parent);
      collect(records(item.items), id, depth + 1);
    }
  }
  collect(records(outline));
  const initial = options.find(([id]) => numeric(byId.get(id)?.pageNumber) === currentPage)?.[0] ?? options[0]?.[0] ?? '';
  const bookmark = { id: 'bookmark' as const, label: ['书签', 'Bookmark'] as const, value: initial, options };
  const rootOption: OfficeOption = ['', ['顶级书签', 'Top-level bookmark']];
  return [
    tools.form(['添加书签', 'Add bookmark'], 'bookmark-plus', [
      { id: 'title', label: ['标题', 'Title'] },
      { id: 'page', label: ['目标页码', 'Destination page'], type: 'number', value: String(currentPage) },
      { id: 'parent', label: ['上级书签', 'Parent bookmark'], value: '', options: [rootOption, ...options] },
    ], values => ({ operation: 'addOutlineItem', title: values.title, pageNumber: Number(values.page), parentOutlineId: values.parent || null })),
    tools.form(['移动书签层级', 'Move bookmark in hierarchy'], 'list-tree', [bookmark,
      { id: 'parent', label: ['新上级书签', 'New parent bookmark'], value: parents.get(initial) ?? '', options: [rootOption, ...options] },
      { id: 'position', label: ['同级位置（留空放在末尾）', 'Sibling position (blank for last)'], type: 'number' },
    ], options.length ? values => ({ operation: 'moveOutlineItem', outlineId: values.bookmark,
      parentOutlineId: values.parent || null, ...(values.position ? { position: Number(values.position) } : {}) }) : undefined),
    tools.form(['更改书签目标', 'Change bookmark destination'], 'signpost', [bookmark,
      { id: 'page', label: ['新目标页码', 'New destination page'], type: 'number', value: String(currentPage) },
    ], options.length ? values => ({ operation: 'updateOutlineItem', outlineId: values.bookmark, pageNumber: Number(values.page) }) : undefined),
  ];
}
