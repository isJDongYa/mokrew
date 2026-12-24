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
import type { OoxmlXmlElement } from '@mokrew/document/opc/ooxml/index';
import { childOoxmlElements, getOoxmlAttribute } from '@mokrew/document/opc/ooxml/index';

const gridLimit = 1000;

// Table rows and cells may be wrapped, but nested tables own their own grid.
// Keep the enclosing controls so a format change can respect content locks.
export function wordTableMembers(parent: OoxmlXmlElement, kind: string, wrappers?: Map<OoxmlXmlElement, OoxmlXmlElement[]>, controls: OoxmlXmlElement[] = []): OoxmlXmlElement[] {
  const ns = parent.name.namespaceUri;
  const members: OoxmlXmlElement[] = [];
  for (const node of childOoxmlElements(parent)) {
    if (node.name.namespaceUri !== ns) continue;
    if (node.name.localName === kind) {
      if (controls.length) wrappers?.set(node, controls);
      members.push(node);
    } else if (node.name.localName === 'customXml') {
      members.push(...wordTableMembers(node, kind, wrappers, controls));
    } else if (node.name.localName === 'sdt') {
      const content = childOoxmlElements(node, ns, 'sdtContent')[0];
      if (content) members.push(...wordTableMembers(content, kind, wrappers, [...controls, node]));
    }
  }
  return members;
}

export function wordTableRowGrid(row: OoxmlXmlElement | undefined, columns?: number, members?: readonly OoxmlXmlElement[]) {
  if (!row) throw new Error('Missing DOCX table row');
  const ns = row.name.namespaceUri;
  const children = childOoxmlElements(row).filter(child => child.name.namespaceUri === ns);
  const properties = children.find(child => child.name.localName === 'trPr');
  const get = (name: string) => properties && childOoxmlElements(properties).find(child => child.name.namespaceUri === ns && child.name.localName === name);
  const gridValue = (name: string) => boundedGridCount(getOoxmlAttribute(get(name), ns, 'val')) ?? 0;
  const cells = members ?? (children.some(n => ['customXml','sdt'].includes(n.name.localName))
    ? wordTableMembers(row, 'tc') : children.filter(child => child.name.localName === 'tc'));
  const occupied = cells.reduce((sum, cell) => sum + wordTableCellSpan(cell), 0);
  const beforeValue = gridValue('gridBefore');
  const before = columns === undefined || beforeValue < columns ? beforeValue : 0;
  const afterValue = gridValue('gridAfter');
  const after = columns === undefined || before + occupied + afterValue <= columns ? afterValue : 0;
  return { cells, before, after, occupied, widthBefore: get('wBefore'), widthAfter: get('wAfter') };
}

export function wordTableCellSpan(cell: OoxmlXmlElement) {
  const ns = cell.name.namespaceUri;
  const properties = childOoxmlElements(cell).find(child => child.name.namespaceUri === ns && child.name.localName === 'tcPr');
  const span = properties && childOoxmlElements(properties).find(child => child.name.namespaceUri === ns && child.name.localName === 'gridSpan');
  return boundedGridCount(getOoxmlAttribute(span, ns, 'val')) || 1;
}

function boundedGridCount(value: string | undefined): number | undefined {
  if (value === undefined || !/^\+?\d+$/u.test(value)) return undefined;
  const count = Number(value);
  return Number.isInteger(count) && count <= gridLimit ? count : undefined;
}
