import { createNodeMeta } from '@mokrew/document/metadata/metadata';

const NATIVE_WORKBOOK_PROPERTY_FIELDS = Object.freeze(['codeName', 'defaultThemeVersion']);

export function applyXlsxWorkbookPropertiesMutation(ast: Record<string, any>, command: Record<string, any>) {
  if (command.dateSystem !== undefined || command.fileVersion !== undefined
    || command.fileRecoveryChanges !== undefined || command.functionGroups !== undefined) return undefined;
  validateCommand(command);
  const touched = NATIVE_WORKBOOK_PROPERTY_FIELDS.filter((field) => command[field] !== undefined);
  if (touched.length === 0) return noChange(ast);
  const previous = ast.workbook.properties;
  const properties = { ...previous };
  const changedFields = [];
  for (const field of touched) {
    if (command[field] === null) delete properties[field];
    else properties[field] = command[field];
    if (properties[field] !== previous[field]) changedFields.push(field);
  }
  if (changedFields.length === 0) return noChange(ast);
  const rootMeta = dirtyMeta(ast.meta);
  const nodeId = 'xlsx:workbook:properties';
  return Object.freeze({
    ast: Object.freeze({
      ...ast,
      meta: rootMeta,
      workbook: Object.freeze({ ...ast.workbook, properties: Object.freeze(properties), meta: rootMeta }),
      dirtyWorkbookPropertyFields: Object.freeze([...new Set([
        ...ast.dirtyWorkbookPropertyFields, ...changedFields,
      ])]),
      dirtyNodeIds: Object.freeze([...new Set([...ast.dirtyNodeIds, nodeId])]),
    }),
    changed: true,
    changedNodeIds: Object.freeze([nodeId]),
    structuralChanges: Object.freeze(changedFields.map((property) => Object.freeze({
      kind: 'property', nodeId, property, before: previous[property], after: properties[property],
    }))),
    inverse: Object.freeze({
      kind: 'workbook.setProperties',
      ...Object.fromEntries(changedFields.map((field) => [field, previous[field] ?? null])),
    }),
  });
}

export function xlsxWorkbookPropertiesCommand(ast: Record<string, any>) {
  if (ast.dirtyWorkbookPropertyFields.length === 0) return undefined;
  return {
    kind: 'workbook.setProperties',
    ...Object.fromEntries(ast.dirtyWorkbookPropertyFields.map((field: any) => [
      field, ast.workbook.properties[field] ?? null,
    ])),
  };
}

function validateCommand(command: Record<string, any>) {
  if (command.codeName !== undefined && command.codeName !== null && typeof command.codeName !== 'string') {
    throw new TypeError('XLSX workbook codeName must be a string or null');
  }
  const version = command.defaultThemeVersion;
  if (version !== undefined && version !== null
    && (!Number.isSafeInteger(version) || version < 0 || version > 0xFFFF_FFFF)) {
    throw new TypeError(`XLSX workbook defaultThemeVersion is invalid: ${version}`);
  }
}

function dirtyMeta(meta: Record<string, any>) {
  return meta.dirtyState === 'modified' ? meta : createNodeMeta({ ...meta, dirtyState: 'modified' });
}

function noChange(ast: Record<string, any>) {
  return Object.freeze({ ast, changed: false, changedNodeIds: Object.freeze([]), structuralChanges: Object.freeze([]) });
}
