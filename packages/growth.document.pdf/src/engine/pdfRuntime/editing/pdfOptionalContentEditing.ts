import type { PdfEditParameters, PdfOptionalContentConfigSnapshot } from '../pdfTypes.js';
import type { PdfRefValue, PdfValue } from '@mokrew/document/pdf/syntax/pdfValues';
import type { PdfDocumentModel } from '../document/pdfDocumentModel.js';
import { extractPdfOptionalContent } from '../document/pdfOptionalContentStructure.js';
import { isPdfDict, isPdfRef } from '@mokrew/document/pdf/syntax/pdfValues';
import { samePdfRef as sameRef } from './pdfSessionMutationValues.js';
import { pdfDict as dict, pdfName as name } from '@mokrew/document/pdf/syntax/pdfObjectValues';

const OPTIONAL_CONTENT_BASE_STATES = new Set(['ON', 'OFF', 'Unchanged']);
const OPTIONAL_CONTENT_COMMAND_KINDS = new Set([
  'pdf.setOptionalContentGroupVisibility',
  'pdf.setOptionalContentGroupLocked',
  'pdf.setOptionalContentBaseState',
  'pdf.applyOptionalContentConfiguration',
]);
const OPTIONAL_CONTENT_CONFIGURATION_STATE_KEYS = [
  'BaseState', 'ON', 'OFF', 'Order', 'RBGroups', 'Locked', 'AS', 'Intent', 'ListMode',
];

function groupRefFromId(groupId: string) {
  const match = /^ocg:(\d+):(\d+)$/u.exec(groupId ?? '');
  return match ? {
    kind: 'ref' as const,
    objectNumber: Number(match[1]),
    generationNumber: Number(match[2]),
  } : null;
}

function resolvedRefArray(model: PdfDocumentModel, value: PdfValue) {
  const resolved = isPdfRef(value) ? model.resolve(value) : value;
  return Array.isArray(resolved) ? resolved.filter(isPdfRef) : [];
}

function resolvedArray(model: PdfDocumentModel, value: PdfValue) {
  const resolved = isPdfRef(value) ? model.resolve(value) : value;
  return Array.isArray(resolved) ? resolved : [];
}

function alternateConfigValue(model: PdfDocumentModel, properties: Record<string, any>, configId: string) {
  const entries = resolvedArray(model, properties.entries.Configs);
  const refMatch = /^occonfig:(\d+):(\d+)$/u.exec(configId ?? '');
  if (refMatch) {
    const target = { kind: 'ref' as const, objectNumber: Number(refMatch[1]), generationNumber: Number(refMatch[2]) };
    return entries.find((entry) => isPdfRef(entry) && sameRef(entry, target));
  }
  const indexMatch = /^occonfig:index:(\d+)$/u.exec(configId ?? '');
  return indexMatch ? entries[Number(indexMatch[1])] : undefined;
}

function replaceRefState(refs: PdfRefValue[], target: Record<string, any>, include: boolean) {
  const next = refs.filter((entry) => !sameRef(entry, target as PdfValue | undefined));
  if (include) next.push(target as PdfRefValue);
  return next;
}

function snapshotGroupVisible(config: PdfOptionalContentConfigSnapshot | undefined, groupId: string) {
  if (config?.on?.includes(groupId)) return true;
  if (config?.off?.includes(groupId)) return false;
  return config?.baseState !== 'OFF';
}

export function isPdfOptionalContentCommand(kind: string) {
  return OPTIONAL_CONTENT_COMMAND_KINDS.has(kind);
}

export function validatePdfOptionalContentGroupVisibilityCommand(model: PdfDocumentModel, command: PdfEditParameters) {
  if (typeof command.groupId !== 'string' || !groupRefFromId(command.groupId)) {
    throw new TypeError('PDF optional-content groupId must identify an indirect OCG');
  }
  if (typeof command.visible !== 'boolean') {
    throw new TypeError('PDF optional-content visibility must be a boolean');
  }
  const optionalContent = extractPdfOptionalContent(model);
  if (!optionalContent?.groups.some(({ id }) => id === command.groupId)) {
    throw new RangeError(`PDF optional-content group was not found: ${command.groupId}`);
  }
  if (optionalContent.defaultConfig?.locked?.includes(command.groupId)) {
    throw new Error(`PDF optional-content group is locked: ${command.groupId}`);
  }
  if (command.visible) {
    const config = optionalContent.defaultConfig;
    const locked = new Set(config?.locked ?? []);
    for (const radioButtonGroup of config?.radioButtonGroups ?? []) {
      if (!radioButtonGroup.includes(command.groupId)) continue;
      const lockedVisibleSibling = radioButtonGroup.find(
        (groupId) => groupId !== command.groupId
          && locked.has(groupId)
          && snapshotGroupVisible(config, groupId),
      );
      if (lockedVisibleSibling) {
        throw new Error(`PDF optional-content radio group cannot turn off locked group: ${lockedVisibleSibling}`);
      }
    }
  }
}

export function validatePdfOptionalContentBaseStateCommand(model: PdfDocumentModel, command: PdfEditParameters) {
  if (!OPTIONAL_CONTENT_BASE_STATES.has(command.baseState)) {
    throw new TypeError('PDF optional-content base state must be ON, OFF, or Unchanged');
  }
  const config = extractPdfOptionalContent(model)?.defaultConfig;
  if (!config) throw new Error('PDF default optional-content configuration was not found');
  for (const groupId of config.locked ?? []) {
    const currentVisible = snapshotGroupVisible(config, groupId);
    const nextVisible = config.on?.includes(groupId)
      ? true
      : config.off?.includes(groupId)
        ? false
        : command.baseState !== 'OFF';
    if (currentVisible !== nextVisible) {
      throw new Error(`PDF optional-content base state cannot change locked group: ${groupId}`);
    }
  }
}

export function validatePdfOptionalContentGroupLockedCommand(model: PdfDocumentModel, command: PdfEditParameters) {
  if (typeof command.groupId !== 'string' || !groupRefFromId(command.groupId)) {
    throw new TypeError('PDF optional-content groupId must identify an indirect OCG');
  }
  if (typeof command.locked !== 'boolean') {
    throw new TypeError('PDF optional-content locked state must be a boolean');
  }
  const optionalContent = extractPdfOptionalContent(model);
  if (!optionalContent?.groups.some(({ id }) => id === command.groupId)) {
    throw new RangeError(`PDF optional-content group was not found: ${command.groupId}`);
  }
}

export function validatePdfApplyOptionalContentConfigurationCommand(model: PdfDocumentModel, command: PdfEditParameters) {
  if (typeof command.configId !== 'string' || !command.configId) {
    throw new TypeError('PDF optional-content configuration id must be a non-empty string');
  }
  const optionalContent = extractPdfOptionalContent(model);
  const candidate = optionalContent?.alternateConfigs?.find(({ id }) => id === command.configId);
  if (!candidate) throw new RangeError(`PDF optional-content configuration was not found: ${command.configId}`);
  const current = optionalContent!.defaultConfig;
  for (const groupId of current?.locked ?? []) {
    if (snapshotGroupVisible(current, groupId) !== snapshotGroupVisible(candidate, groupId)) {
      throw new Error(`PDF optional-content configuration cannot change locked group: ${groupId}`);
    }
  }
}

export function validatePdfOptionalContentCommand(model: PdfDocumentModel, command: PdfEditParameters) {
  if (command.kind === 'pdf.setOptionalContentGroupVisibility') {
    return validatePdfOptionalContentGroupVisibilityCommand(model, command);
  }
  if (command.kind === 'pdf.setOptionalContentBaseState') {
    return validatePdfOptionalContentBaseStateCommand(model, command);
  }
  if (command.kind === 'pdf.setOptionalContentGroupLocked') {
    return validatePdfOptionalContentGroupLockedCommand(model, command);
  }
  if (command.kind === 'pdf.applyOptionalContentConfiguration') {
    return validatePdfApplyOptionalContentConfigurationCommand(model, command);
  }
  throw new TypeError(`Unsupported PDF optional-content command: ${command.kind}`);
}

export function writePdfOptionalContentConfiguration(
  { model, pendingDict, replaceEntries }: Record<string, any>,
  { visibility, lockedState, baseState, configId }: Record<string, any>,
) {
  if (visibility.size === 0 && lockedState.size === 0 && baseState === undefined && configId === undefined) return;
  const catalogRef = isPdfRef(model.trailer.entries.Root) ? model.trailer.entries.Root : null;
  if (!catalogRef) throw new Error('PDF optional-content editing requires an editable indirect Catalog');
  const catalog = pendingDict(catalogRef);
  if (!catalog) throw new Error('PDF Catalog is not an editable indirect dictionary');

  const rawProperties = catalog.entries.OCProperties;
  const properties = isPdfRef(rawProperties) ? pendingDict(rawProperties) : isPdfDict(rawProperties) ? rawProperties : null;
  if (!properties) throw new Error('PDF optional-content properties are not editable');
  const rawConfig = properties.entries.D;
  const config = isPdfRef(rawConfig) ? pendingDict(rawConfig) : isPdfDict(rawConfig) ? rawConfig : null;
  if (!config) throw new Error('PDF default optional-content configuration is not editable');

  const optionalContent = extractPdfOptionalContent(model);
  const selectedConfig = configId
    ? optionalContent?.alternateConfigs?.find(({ id }) => id === configId)
    : undefined;
  const selectedValue = configId ? alternateConfigValue(model, properties, configId) : undefined;
  const selectedDict = selectedValue === undefined
    ? null
    : isPdfRef(selectedValue) ? pendingDict(selectedValue) : isPdfDict(selectedValue) ? selectedValue : null;
  if (configId && (!selectedConfig || !selectedDict)) {
    throw new RangeError(`PDF optional-content configuration was not found: ${configId}`);
  }
  const configEntries = { ...config.entries };
  if (selectedDict) {
    for (const key of OPTIONAL_CONTENT_CONFIGURATION_STATE_KEYS) {
      delete configEntries[key];
      if (selectedDict.entries[key] !== undefined) configEntries[key] = selectedDict.entries[key];
    }
  }
  let on = resolvedRefArray(model, configEntries.ON);
  let off = resolvedRefArray(model, configEntries.OFF);
  let lockedRefs = resolvedRefArray(model, configEntries.Locked);
  for (const [groupId, locked] of lockedState) {
    const groupRef = groupRefFromId(groupId);
    if (!groupRef) throw new TypeError(`Invalid PDF optional-content group id: ${groupId}`);
    lockedRefs = replaceRefState(lockedRefs, groupRef, locked);
  }
  configEntries.Locked = lockedRefs;
  const defaultConfig = selectedConfig ?? optionalContent?.defaultConfig;
  const radioButtonGroups = defaultConfig?.radioButtonGroups ?? [];
  for (const [groupId, visible] of visibility) {
    const groupRef = groupRefFromId(groupId);
    if (!groupRef) throw new TypeError(`Invalid PDF optional-content group id: ${groupId}`);
    if (visible) {
      for (const radioButtonGroup of radioButtonGroups) {
        if (!radioButtonGroup.includes(groupId)) continue;
        for (const siblingId of radioButtonGroup) {
          if (siblingId === groupId) continue;
          const siblingRef = groupRefFromId(siblingId);
          if (!siblingRef) continue;
          on = replaceRefState(on, siblingRef, false);
          off = replaceRefState(off, siblingRef, true);
        }
      }
    }
    on = replaceRefState(on, groupRef, visible);
    off = replaceRefState(off, groupRef, !visible);
  }
  configEntries.ON = on;
  configEntries.OFF = off;
  if (baseState !== undefined) configEntries.BaseState = name(baseState);

  if (isPdfRef(rawConfig)) {
    replaceEntries(rawConfig, configEntries);
  }
  else {
    const propertiesEntries = { ...properties.entries, D: dict(configEntries) };
    if (isPdfRef(rawProperties)) replaceEntries(rawProperties, propertiesEntries);
    else replaceEntries(catalogRef, { ...catalog.entries, OCProperties: dict(propertiesEntries) });
  }
}

export function createPdfOptionalContentMutation() {
  const visibility = new Map();
  const lockedState = new Map();
  let baseState: any; let configId: any;
  return {
    apply(command: PdfEditParameters) {
      if (command.kind === 'pdf.setOptionalContentGroupVisibility') visibility.set(command.groupId, command.visible);
      else if (command.kind === 'pdf.setOptionalContentGroupLocked') lockedState.set(command.groupId, command.locked);
      else if (command.kind === 'pdf.setOptionalContentBaseState') baseState = command.baseState;
      else if (command.kind === 'pdf.applyOptionalContentConfiguration') {
        configId = command.configId; visibility.clear(); lockedState.clear(); baseState = undefined;
      }
      else throw new TypeError(`Unsupported PDF optional-content command: ${command.kind}`);
    },
    write(context: Record<string, any>) {
      writePdfOptionalContentConfiguration(context, { visibility, lockedState, baseState, configId });
    },
  };
}
