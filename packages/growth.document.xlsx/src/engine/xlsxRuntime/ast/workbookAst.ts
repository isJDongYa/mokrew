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
