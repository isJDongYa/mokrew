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
import { readXlsxPartTree, writeXlsxPartTree } from '../opc/partTrees.js';
import { relatedFormulaOwners, rewriteFormulaHost, visitFormulaElements } from './formulaHosts.js';
import { syncCameraReferences } from './cameraLegacy.js';
import '@mokrew/document/opc/ooxml/xmlAst';
import { rewriteXlsxMovedFormulaReferences } from './formulaReferences.js';
import type { XlsxRangeMovement } from './rangeMoveRules.js';

/** Retargets chart data sources and external-to-the-sheet table formula owners in their native parts. */
export function rewriteMovedXlsxPackageFormulas(entries:Map<string,Uint8Array>,sheets:ReadonlyMap<string,string>,_ns:string,move:XlsxRangeMovement) {
  const owners=relatedFormulaOwners(entries,sheets);
  for (const [part,owner] of owners) {
    const xml=readXlsxPartTree(entries, part);
    let changed=false;
    visitFormulaElements(xml,(node)=>{
      changed=rewriteFormulaHost(node,text=>rewriteXlsxMovedFormulaReferences(text,move,owner,owner)) || changed;
    });
    if (changed) {
      syncCameraReferences(entries,part,xml);
      writeXlsxPartTree(entries, part, xml);
    }
  }
}
