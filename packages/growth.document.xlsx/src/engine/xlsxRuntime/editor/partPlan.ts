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
import { posix } from 'node:path';
import type { XlsxPackageSource } from '../ast/packageSource.js';
import { xlsxPivotPartPaths } from '../spreadsheet/pivotDefinitionEditor.js';

type Sheet = { partPath: string; cells?:readonly {cellMetadataIndex?:number;valueMetadataIndex?:number}[]; tables?: readonly { partPath?: string }[] };
type Candidate = {
  source: XlsxPackageSource;
  sharedStrings?: readonly unknown[];
  worksheets: ReadonlyMap<string, Sheet>;
  linkIndex?: unknown;
  metadataCatalog?: { partPath: string; indexBase?:number };
  numberFormatRanges:readonly {sheetId:string}[];
  differentialStyleEdits: readonly unknown[];
  filterEdits: readonly { database?: unknown }[];
  gridEdits: readonly { kind: string; cacheId?: number; destinationPart?: string }[];
};

function rels(path: string) {
  return posix.join(posix.dirname(path),'_rels',posix.basename(path) + '.rels');
}

// This is a conservative plan. Only the compiler compares output bytes.
export function planWorkbookParts(before: Candidate, after: Candidate, kind: string) {
  const { workbookPart, parts } = before.source;
  const paths = new Set<string>();
  if (kind.startsWith('workbook.')) paths.add(workbookPart);
  if (before.sharedStrings !== after.sharedStrings) {
    const table = parts.find(part => part.contentType?.endsWith('.sharedStrings+xml'));
    if (table) paths.add(table.path);
  }
  for (const [id, sheet] of after.worksheets) {
    const prior = before.worksheets.get(id);
    if (prior === sheet) continue;
    paths.add(sheet.partPath);
    if (before.linkIndex !== after.linkIndex) paths.add(rels(sheet.partPath));
    if (sheet.tables !== prior?.tables) {
      for (const table of sheet.tables ?? []) {
        if (table.partPath && !prior?.tables?.includes(table)) paths.add(table.partPath);
      }
    }
  }
  for (const format of after.numberFormatRanges.slice(before.numberFormatRanges.length)) {
    const sheet=after.worksheets.get(format.sheetId);
    if(sheet) paths.add(sheet.partPath);
  }
  // A Transitional workbook switches to one-based metadata indices when
  // its last zero binding disappears. Only sheets with bindings participate.
  if(before.metadataCatalog?.indexBase===0 && before.worksheets!==after.worksheets &&
      ![...after.worksheets.values()].some(sheet=>sheet.cells?.some(c=>c.cellMetadataIndex===0 || c.valueMetadataIndex===0))) {
    for(const sheet of after.worksheets.values()) {
      if(sheet.cells?.some(c=>c.cellMetadataIndex!==undefined || c.valueMetadataIndex!==undefined))paths.add(sheet.partPath);
    }
  }
  if (after.filterEdits.slice(before.filterEdits.length).some(edit => edit.database)) paths.add(workbookPart);
  if (after.metadataCatalog && after.metadataCatalog !== before.metadataCatalog) paths.add(after.metadataCatalog.partPath);
  if (after.differentialStyleEdits !== before.differentialStyleEdits || after.numberFormatRanges.length > before.numberFormatRanges.length || kind === 'sheet.setRangeStyle') {
    const styles = parts.find(part => part.contentType?.endsWith('.styles+xml'));
    paths.add(styles?.path ?? posix.join(posix.dirname(workbookPart),'styles.xml'));
    if (!styles) {
      paths.add(rels(workbookPart));
      paths.add('[Content_Types].xml');
    }
  }
  if (before.gridEdits !== after.gridEdits && !['sheet.unmergeCells','sheet.setHyperlink','sheet.deleteHyperlink'].includes(kind)) {
    paths.add(workbookPart);
    const chain = parts.find(part => part.contentType?.endsWith('.calcChain+xml'));
    if (chain) {
      paths.add(chain.path);
      paths.add(rels(workbookPart));
      paths.add('[Content_Types].xml');
    }
    if (kind === 'sheet.createPivotTable') {
      const edit = after.gridEdits.at(-1);
      if (edit?.kind === 'sheet.addPivotDefinition' && edit.destinationPart) {
        const { tablePart, cachePart, recordsPart } = xlsxPivotPartPaths(workbookPart,edit.cacheId);
        for (const path of [tablePart,cachePart,recordsPart]) {
          if (parts.some(part => part.path === path)) throw new Error('A pivot package part already uses this identifier');
          paths.add(path);
        }
        for (const part of [workbookPart,edit.destinationPart,tablePart,cachePart]) paths.add(rels(part));
        paths.add('[Content_Types].xml');
      }
    }
  }
  return Object.freeze([...paths].sort());
}
