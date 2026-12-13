import { isGridVector } from './rowPages.js';
import { createNodeMeta } from '@mokrew/document/metadata/metadata';

export const XLSX_WORKBOOK_AST_KIND = 'xlsx.workbook-ast';

export function assertXlsxWorkbookAst(ast: unknown): void {
  if (typeof ast !== 'object' || ast === null || !('kind' in ast) || ast.kind !== XLSX_WORKBOOK_AST_KIND
      || !('workbook' in ast) || !ast.workbook || !('worksheets' in ast) || !(ast.worksheets instanceof Map)) {
    throw new TypeError('XLSX workbook AST is invalid');
  }
}

export function createXlsxNodeMeta(nodeId: string, locator: string) {
  return createNodeMeta({ nodeId, sourceAnchor: { containerId: 'xlsx-package', locator }, dirtyState: 'clean', extensionSlots: [] });
}

export function markXlsxNodeEdited(meta: ReturnType<typeof createXlsxNodeMeta>) {
  return meta.dirtyState === 'modified' ? meta : createNodeMeta({ ...meta, dirtyState: 'modified' });
}

export function freezeXlsxTree<T>(value: T): T {
  if (!value || typeof value !== 'object' || Object.isFrozen(value)) return value;
  for (const nested of Object.values(value)) freezeXlsxTree(nested);
  return Object.freeze(value);
}

// Object.freeze alone leaves Map entries writable and a shallowly frozen
// parent may still contain mutable style records. Protect retained snapshots
// when exposing them to native callers, memoizing shared subtrees.
const exposed = new WeakSet<object>();
function immutable(): never {
  throw new TypeError('A workbook snapshot is read-only');
}
export function exposeXlsxSnapshot<T>(value:T): T {
  if (!value || typeof value !== 'object' || exposed.has(value) || ArrayBuffer.isView(value) || isGridVector(value)) return value;
  exposed.add(value);
  if (value instanceof Map || value instanceof Set) {
    if (Object.isExtensible(value)) Object.defineProperties(value,{
      [value instanceof Map ? 'set' : 'add']:{value:immutable},
      delete:{value:immutable}, clear:{value:immutable},
    });
    for (const item of value.values()) exposeXlsxSnapshot(item);
  } else if (Array.isArray(value)) {
    for (const item of value) exposeXlsxSnapshot(item);
  } else {
    for (const item of Object.values(value)) exposeXlsxSnapshot(item);
  }
  return Object.freeze(value);
}
