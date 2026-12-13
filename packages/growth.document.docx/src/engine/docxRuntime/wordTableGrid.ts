// @ts-nocheck
import { childOoxmlElements, getOoxmlAttribute } from '@mokrew/document/opc/ooxml/index';

const gridLimit = 1000;

export function wordTableRowGrid(row, columns?: number, members?: readonly unknown[]) {
  const ns = row.name.namespaceUri;
  const children = childOoxmlElements(row).filter(child => child.name.namespaceUri === ns);
  const properties = children.find(child => child.name.localName === 'trPr');
  const get = (name: string) => properties && childOoxmlElements(properties).find(child => child.name.namespaceUri === ns && child.name.localName === name);
  const gridValue = (name: string) => boundedGridCount(getOoxmlAttribute(get(name), ns, 'val')) ?? 0;
  const cells = members ?? children.filter(child => child.name.localName === 'tc');
  const occupied = cells.reduce((sum, cell) => sum + wordTableCellSpan(cell), 0);
  const beforeValue = gridValue('gridBefore');
  const before = columns === undefined || beforeValue < columns ? beforeValue : 0;
  const afterValue = gridValue('gridAfter');
  const after = columns === undefined || before + occupied + afterValue <= columns ? afterValue : 0;
  return { cells, before, after, occupied, widthBefore: get('wBefore'), widthAfter: get('wAfter') };
}

export function wordTableCellSpan(cell) {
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
