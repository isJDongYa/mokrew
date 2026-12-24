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
import type { CatalogWriter, Entries } from './pdfCatalogWriter.js';
import { pdfExtensionDeclarations } from '../document/pdfDocumentHeader.js';
import { effectivePdfVersion } from '@mokrew/document/pdf/document/pdfVersion';
import { isPdfDict, isPdfRef, isPdfName } from '@mokrew/document/pdf/syntax/pdfValues';
import { pdfDict as dict, pdfName as name } from '@mokrew/document/pdf/syntax/pdfObjectValues';

const PDF_PAGE_LAYOUTS = new Set([
  'SinglePage',
  'OneColumn',
  'TwoColumnLeft',
  'TwoColumnRight',
  'TwoPageLeft',
  'TwoPageRight',
]);
const PDF_PAGE_MODES = new Set(['UseNone', 'UseOutlines', 'UseThumbs', 'FullScreen', 'UseOC', 'UseAttachments']);
const PDF_READING_DIRECTIONS = new Set(['L2R', 'R2L']);
const PDF_NON_FULL_SCREEN_PAGE_MODES = new Set(['UseNone', 'UseOutlines', 'UseThumbs', 'UseOC', 'UseAttachments']);
const PDF_PAGE_BOUNDARIES = new Set(['MediaBox', 'CropBox', 'BleedBox', 'TrimBox', 'ArtBox']);
const PDF_DUPLEX_MODES = new Set(['Simplex', 'DuplexFlipShortEdge', 'DuplexFlipLongEdge']);
const PDF_ENFORCE_NAMES = new Set(['PrintScaling']);
const PDF_VIEWER_BOOLEAN_FIELDS = [
  ['hideToolbar', 'HideToolbar'],
  ['hideMenubar', 'HideMenubar'],
  ['hideWindowUI', 'HideWindowUI'],
  ['fitWindow', 'FitWindow'],
  ['centerWindow', 'CenterWindow'],
  ['displayDocTitle', 'DisplayDocTitle'],
  ['pickTrayByPDFSize', 'PickTrayByPDFSize'],
] as const;
const PDF_VIEWER_NAME_FIELDS = [
  ['direction', 'Direction'],
  ['nonFullScreenPageMode', 'NonFullScreenPageMode'],
  ['viewArea', 'ViewArea'],
  ['viewClip', 'ViewClip'],
  ['printArea', 'PrintArea'],
  ['printClip', 'PrintClip'],
  ['printScaling', 'PrintScaling'],
  ['duplex', 'Duplex'],
] as const;
const PDF_VIEWER_PREFERENCE_FIELDS = [
  'pageLayout', 'pageMode', ...PDF_VIEWER_NAME_FIELDS.map(([field]) => field),
  ...PDF_VIEWER_BOOLEAN_FIELDS.map(([field]) => field), 'printPageRange', 'numCopies', 'enforce',
] as const;

export type ViewerPreferences = {
    pageLayout?:string; pageMode?:string; printPageRange?:number[]; numCopies?:number; enforce?:string[];
} & Partial<Record<typeof PDF_VIEWER_BOOLEAN_FIELDS[number][0],boolean>>
  & Partial<Record<typeof PDF_VIEWER_NAME_FIELDS[number][0],string>>;

export function pdfViewerPreferencesValues(command: ViewerPreferences) {
  return Object.fromEntries(PDF_VIEWER_PREFERENCE_FIELDS
    .filter((field) => command[field] !== undefined)
    .map((field) => [field, command[field]]));
}

export function validatePdfViewerPreferencesCommand(command: ViewerPreferences) {
  if (Object.keys(pdfViewerPreferencesValues(command)).length === 0) {
    throw new TypeError('PDF viewer-preferences edit must include a supported property');
  }
  if (command.pageLayout !== undefined && !PDF_PAGE_LAYOUTS.has(command.pageLayout)) {
    throw new RangeError(`Unsupported PDF PageLayout: ${command.pageLayout}`);
  }
  if (command.pageMode !== undefined && !PDF_PAGE_MODES.has(command.pageMode)) {
    throw new RangeError(`Unsupported PDF PageMode: ${command.pageMode}`);
  }
  if (command.direction !== undefined && !PDF_READING_DIRECTIONS.has(command.direction)) {
    throw new RangeError(`Unsupported PDF ViewerPreferences Direction: ${command.direction}`);
  }
  for (const [field, key] of PDF_VIEWER_BOOLEAN_FIELDS) {
    if (command[field] !== undefined && typeof command[field] !== 'boolean') {
      throw new TypeError(`PDF ViewerPreferences ${key} must be a boolean`);
    }
  }
  if (command.nonFullScreenPageMode !== undefined
    && !PDF_NON_FULL_SCREEN_PAGE_MODES.has(command.nonFullScreenPageMode)) {
    throw new RangeError(`Unsupported PDF ViewerPreferences NonFullScreenPageMode: ${command.nonFullScreenPageMode}`);
  }
  for (const field of ['viewArea', 'viewClip', 'printArea', 'printClip'] as const) {
    if (command[field] !== undefined && !PDF_PAGE_BOUNDARIES.has(command[field])) {
      throw new RangeError(`Unsupported PDF ViewerPreferences ${field}: ${command[field]}`);
    }
  }
  if (command.printScaling !== undefined
    && (typeof command.printScaling !== 'string' || command.printScaling.length === 0)) {
    throw new TypeError('PDF ViewerPreferences PrintScaling must be a non-empty name');
  }
  if (command.duplex !== undefined && !PDF_DUPLEX_MODES.has(command.duplex)) {
    throw new RangeError(`Unsupported PDF ViewerPreferences Duplex: ${command.duplex}`);
  }
  if (command.printPageRange !== undefined) {
    if (!Array.isArray(command.printPageRange) || command.printPageRange.length === 0
      || command.printPageRange.length % 2 !== 0
      || command.printPageRange.some((entry: number) => !Number.isSafeInteger(entry) || entry < 1)) {
      throw new TypeError('PDF ViewerPreferences PrintPageRange must contain positive integer pairs');
    }
    for (let index = 0; index < command.printPageRange.length; index += 2) {
      const start=command.printPageRange[index],end=command.printPageRange[index+1];
      if (start===undefined || end===undefined || start>end) {
        throw new RangeError('PDF ViewerPreferences PrintPageRange starts must not exceed ends');
      }
    }
  }
  if (command.numCopies !== undefined && (!Number.isSafeInteger(command.numCopies) || command.numCopies < 1)) {
    throw new RangeError('PDF ViewerPreferences NumCopies must be a positive integer');
  }
  if (command.enforce !== undefined && (!Array.isArray(command.enforce)
    || command.enforce.some((entry: string) => !PDF_ENFORCE_NAMES.has(entry))
    || new Set(command.enforce).size !== command.enforce.length)) {
    throw new RangeError('PDF ViewerPreferences Enforce only accepts unique standardized names');
  }
}

export function writePdfViewerPreferences({ model, pendingDict, replaceEntries }: CatalogWriter, preferences: ViewerPreferences) {
  const catalogRef = isPdfRef(model.trailer.entries.Root) ? model.trailer.entries.Root : null;
  if (!catalogRef) throw new Error('PDF viewer-preferences editing requires an editable indirect Catalog');
  const catalog = pendingDict(catalogRef);
  if (!catalog) throw new Error('PDF Catalog is not an editable indirect dictionary');
  const catalogEntries = { ...catalog.entries };
  const pending=model.resolve(catalogEntries.Version);
  const current=Math.max(Number(effectivePdfVersion(model)),Number(isPdfName(pending)?pending.value:undefined)||0);
  const extended=preferences.enforce!==undefined && pdfExtensionDeclarations(model)
    .some(entry=>entry.prefix==='ADBE' && entry.baseVersion==='1.7' && typeof entry.level==='number' && entry.level>=3 && entry.versionMatches);
  let required=PDF_VIEWER_PREFERENCE_FIELDS.some(field=>!['pageLayout','pageMode'].includes(field)
    && preferences[field]!==undefined) ? 1.2 : 1;
  if (preferences.nonFullScreenPageMode==='UseAttachments' || preferences.enforce!==undefined && !extended) required=2;
  else if ((['duplex','pickTrayByPDFSize','printPageRange','numCopies'] as const).some(k=>preferences[k]!==undefined)) required=1.7;
  else if (preferences.printScaling!==undefined || preferences.pageMode==='UseAttachments') required=1.6;
  else if (preferences.pageMode==='UseOC' || preferences.nonFullScreenPageMode==='UseOC'
    || ['TwoPageLeft','TwoPageRight'].includes(preferences.pageLayout ?? '')) required=1.5;
  else if ((['viewArea','viewClip','printArea','printClip','displayDocTitle'] as const).some(k=>preferences[k]!==undefined)) required=1.4;
  else if (preferences.direction!==undefined) required=1.3;
  if (required>current) catalogEntries.Version=name(required.toFixed(1));
  if (preferences.pageLayout !== undefined) {
    catalogEntries.PageLayout = name(preferences.pageLayout);
  }
  if (preferences.pageMode !== undefined) {
    catalogEntries.PageMode = name(preferences.pageMode);
  }
  const hasViewerPreferences = PDF_VIEWER_PREFERENCE_FIELDS
    .some((field) => !['pageLayout', 'pageMode'].includes(field) && preferences[field] !== undefined);
  if (hasViewerPreferences) {
    const currentViewerPreferences = catalogEntries.ViewerPreferences;
    const viewerPreferenceChanges: Entries = {};
    for (const [field, key] of PDF_VIEWER_NAME_FIELDS) {
      if (preferences[field] !== undefined) viewerPreferenceChanges[key] = name(preferences[field]);
    }
    for (const [field, key] of PDF_VIEWER_BOOLEAN_FIELDS) {
      if (preferences[field] !== undefined) viewerPreferenceChanges[key] = preferences[field];
    }
    if (preferences.printPageRange !== undefined) viewerPreferenceChanges.PrintPageRange = [...preferences.printPageRange];
    if (preferences.numCopies !== undefined) viewerPreferenceChanges.NumCopies = preferences.numCopies;
    if (preferences.enforce !== undefined) viewerPreferenceChanges.Enforce = preferences.enforce.map(name);
    if (isPdfRef(currentViewerPreferences)) {
      const viewerPreferencesDict = pendingDict(currentViewerPreferences);
      if (!viewerPreferencesDict) {
        throw new Error('PDF ViewerPreferences is not an editable indirect dictionary');
      }
      replaceEntries(currentViewerPreferences, {
        ...viewerPreferencesDict.entries,
        ...viewerPreferenceChanges,
      });
    }
    else {
      const viewerPreferencesEntries = isPdfDict(currentViewerPreferences)
        ? currentViewerPreferences.entries
        : {};
      catalogEntries.ViewerPreferences = dict({
        ...viewerPreferencesEntries,
        ...viewerPreferenceChanges,
      });
    }
  }
  replaceEntries(catalogRef, catalogEntries);
}
