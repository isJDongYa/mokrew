import { firstOoxmlElement } from '@mokrew/document/opc/ooxml/xmlAst';
import { inspectXlsxPartTree } from '../opc/partTrees.js';

type Graph = {relationshipSets: readonly {sourcePart:string;
  relationships:readonly {type:string;targetMode:string;resolvedTarget:string}[]}[]};
const ns = 'http://schemas.openxmlformats.org/officeDocument/2006/extended-properties';
const relationship = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/extended-properties';

// Limit compatibility projections to workbooks with matching extended properties. Never follow
// an external reference to infer the producer of a workbook.
export function usesLegacyWorkbookConventions(entries: ReadonlyMap<string,Uint8Array>, graph: Graph): boolean {
  const part = graph.relationshipSets.find(set => !set.sourcePart)?.relationships
    .find(link => link.type === relationship && link.targetMode === 'Internal')?.resolvedTarget;
  if (!part || !entries.has(part)) return false;
  const properties = firstOoxmlElement(inspectXlsxPartTree(entries,part),ns,'Properties');
  if (!properties) return false;
  const value = firstOoxmlElement(properties,ns,'Application')?.children;
  return value?.length === 1 && value[0]?.kind === 'text' && /^WPS (?:表格|Spreadsheets)$/iu.test(value[0].value);
}
