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
import { optionalField } from '@mokrew/contracts/field-values';
import {markXlsxNodeEdited} from './workbookAst.js';
import type {SpreadsheetSnapshot} from '../spreadsheet/spreadsheetTypes.js';
import type {WorkbookPropertiesEdit} from '../spreadsheet/workbookModel.js';

const NATIVE_WORKBOOK_PROPERTY_FIELDS = Object.freeze(['codeName', 'defaultThemeVersion'] as const);

export function applyXlsxWorkbookPropertiesMutation(ast: SpreadsheetSnapshot, command: WorkbookPropertiesEdit) {
  if (command.dateSystem !== undefined || command.fileVersion !== undefined
    || command.fileRecoveryChanges !== undefined || command.functionGroups !== undefined) return undefined;
  validateCommand(command);

  const previous = ast.workbook.properties;
  const properties = { ...previous };
  const changedFields: SpreadsheetSnapshot['dirtyWorkbookPropertyFields'][number][] = [];
  for (const field of NATIVE_WORKBOOK_PROPERTY_FIELDS) {
    if (command[field] === undefined) continue;
    if (command[field] === null) delete properties[field];
    else if (field === 'codeName') {
      if (command.codeName != null) properties.codeName = command.codeName;
    }
    else if (command.defaultThemeVersion != null) properties.defaultThemeVersion = command.defaultThemeVersion;
    if (properties[field] !== previous[field]) changedFields.push(field);
  }
  if (changedFields.length === 0) return noChange(ast);
  const rootMeta = markXlsxNodeEdited(ast.meta);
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
      kind: 'property', nodeId, property, ...optionalField('before', previous[property]), ...optionalField('after', properties[property]),
    }))),
    inverse: Object.freeze({
      kind: 'workbook.setProperties' as const,
      ...propertyValues(previous,changedFields),
    }),
  });
}

export function xlsxWorkbookPropertiesCommand(ast: SpreadsheetSnapshot) {
  if (ast.dirtyWorkbookPropertyFields.length === 0) return undefined;
  return {
    kind: 'workbook.setProperties' as const,
    ...propertyValues(ast.workbook.properties,ast.dirtyWorkbookPropertyFields),
  };
}

function propertyValues(properties: SpreadsheetSnapshot['workbook']['properties'], fields: SpreadsheetSnapshot['dirtyWorkbookPropertyFields']) {
  return {
    ...(fields.includes('codeName') ? {codeName: properties.codeName ?? null} : {}),
    ...(fields.includes('defaultThemeVersion') ? {defaultThemeVersion: properties.defaultThemeVersion ?? null} : {}),
  };
}

function validateCommand(command: WorkbookPropertiesEdit) {
  if (command.codeName !== undefined && command.codeName !== null && typeof command.codeName !== 'string') {
    throw new TypeError('XLSX workbook codeName must be a string or null');
  }
  const version = command.defaultThemeVersion;
  if (version !== undefined && version !== null
    && (!Number.isSafeInteger(version) || version < 0 || version > 0xFFFF_FFFF)) {
    throw new TypeError(`XLSX workbook defaultThemeVersion is invalid: ${version}`);
  }
}

function noChange(ast: SpreadsheetSnapshot) {
  return Object.freeze({ ast, changed: false, changedNodeIds: Object.freeze([]), structuralChanges: Object.freeze([]) });
}
