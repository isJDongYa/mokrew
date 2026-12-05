import { readXlsxPackageGraph, readXlsxPartTree, writeXlsxPartTree } from '../opc/partTrees.js';
import { OOXML_NAMESPACE } from '@mokrew/document/opc/ooxml/namespaces';
import { parseOoxmlPackageModel } from '@mokrew/document/opc/ooxml/packageModel';
import { readArchiveText,writeArchiveText } from '@mokrew/document/opc/opc/package';
import { getOoxmlAttribute,parseOoxmlXml,serializeOoxmlXml,visitOoxmlElements } from '@mokrew/document/opc/ooxml/xmlAst';
import { rewriteXlsxMovedFormulaReferences } from './formulaReferences.js';
import type { XlsxRangeMovement } from './rangeMoveRules.js';

type Relationship = { resolvedTarget: string; targetMode: string; type: string };
const charts = new Set([OOXML_NAMESPACE.chart,OOXML_NAMESPACE.strictChart,'http://schemas.microsoft.com/office/drawing/2014/chartex']);
const tableFormulas = new Set(['calculatedColumnFormula','totalsRowFormula']);

/** Retargets chart data sources and external-to-the-sheet table formula owners in their native parts. */
export function rewriteMovedXlsxPackageFormulas(entries:Map<string,Uint8Array>,sheets:ReadonlyMap<string,string>,ns:string,move:XlsxRangeMovement) {
  const pack=readXlsxPackageGraph(entries);
  const sets=new Map<string,Relationship[]>(pack.relationshipSets.map((set:{sourcePart:string;relationships:Relationship[]})=>
    [set.sourcePart,set.relationships.filter(entry=>entry.targetMode==='Internal')]));
  const owners=new Map<string,string|undefined>();
  const link=(part:string,owner:string)=>{
    if (owners.has(part) && owners.get(part)!==owner) owners.set(part,undefined);
    else if (!owners.has(part)) owners.set(part,owner);
  };
  for (const [sheet,owner] of sheets) {
    for (const related of sets.get(sheet) ?? []) {
      if (related.type.endsWith('/table')) link(related.resolvedTarget,owner);
      if (!related.type.endsWith('/drawing')) continue;
      for (const nested of sets.get(related.resolvedTarget) ?? []) {
        if (nested.type.endsWith('/chart') || nested.type.endsWith('/chartEx')) link(nested.resolvedTarget,owner);
      }
    }
  }
  for (const [part,owner] of owners) {
    const xml=readXlsxPartTree(entries, part);
    let changed=false;
    visitOoxmlElements(xml,(node:Parameters<typeof getOoxmlAttribute>[0])=>{
      const {namespaceUri,localName}=node.name;
      if (!(charts.has(namespaceUri) && localName==='f' || namespaceUri===ns && tableFormulas.has(localName))) return;
      for (const child of node.children) if (child.kind==='text' || child.kind==='cdata') {
        const text=rewriteXlsxMovedFormulaReferences(child.value,move,owner,owner);
        if (text!==child.value) { child.value=text; changed=true; }
      }
    });
    if (changed) writeXlsxPartTree(entries, part, xml);
  }
}
