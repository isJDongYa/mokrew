import { readXlsxPartTree, writeXlsxPartTree } from '../opc/partTrees.js';
import { relatedFormulaOwners, rewriteFormulaHost, visitFormulaElements } from './formulaHosts.js';
import { syncCameraReferences } from './cameraLegacy.js';
import { getOoxmlAttribute } from '@mokrew/document/opc/ooxml/xmlAst';
import { rewriteXlsxMovedFormulaReferences } from './formulaReferences.js';
import type { XlsxRangeMovement } from './rangeMoveRules.js';

/** Retargets chart data sources and external-to-the-sheet table formula owners in their native parts. */
export function rewriteMovedXlsxPackageFormulas(entries:Map<string,Uint8Array>,sheets:ReadonlyMap<string,string>,_ns:string,move:XlsxRangeMovement) {
  const owners=relatedFormulaOwners(entries,sheets);
  for (const [part,owner] of owners) {
    const xml=readXlsxPartTree(entries, part);
    let changed=false;
    visitFormulaElements(xml,(node:Parameters<typeof getOoxmlAttribute>[0])=>{
      changed=rewriteFormulaHost(node,text=>rewriteXlsxMovedFormulaReferences(text,move,owner,owner)) || changed;
    });
    if (changed) {
      syncCameraReferences(entries,part,xml);
      writeXlsxPartTree(entries, part, xml);
    }
  }
}
