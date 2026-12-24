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
import { retainedOoxmlReferences } from '@mokrew/document/opc/ooxml/relationships';
import { ooxmlContentTypeForPart } from '@mokrew/document/opc/ooxml/packageModel';
import { isDeepStrictEqual } from 'node:util';
import { inspectXlsxPartTree, readXlsxPackageGraph } from '../opc/partTrees.js';
import { activeGrid } from '../spreadsheet/worksheetGridXml.js';
import { refuseChainRewrite } from '../spreadsheet/chainPayload.js';
import { opaquePayloads, refuseOpaqueValue } from '../spreadsheet/opaqueCell.js';
import type { XmlElement } from '../spreadsheet/xmlMappedFields.js';
import { OOXML_NAMESPACE } from '@mokrew/document/opc/ooxml/namespaces';
import type { CompatibilityIssue } from '@mokrew/contracts/document-engine';
import { branchSummary } from '../ast/worksheetBranches.js';
import type { XlsxReadAst } from '../ast/agentView.js';
import type { XlsxPackageSource } from '../ast/packageSource.js';

type Root=XlsxReadAst & {source:XlsxPackageSource};

// This guard is shared by incremental/full compilation, save-as relocation and
// ordinary saves. A damaged, untouched part may still be preserved verbatim.
export function saveProblems(ast:Root,changed:ReadonlySet<string>,rewrite=false) {
  const issues:CompatibilityIssue[]=[];
  const block=(code:string,object:string)=>issues.push({code,object,effect:'blocked'});
  if(changed.size||rewrite){
    for(const path of ast.source.signatureParts)block('signature-coverage',path);
    if(!ast.source.signatureParts.length)for(const link of ast.source.relationships)
      if(link.type.endsWith('/digital-signature/origin')&&link.mode==='Internal')
        block('signature-coverage',link.target);
  }
  for(const sheet of ast.workbook.sheets){
    const model=ast.worksheets.get(sheet.id);
    if(!model||!changed.has(sheet.partPath))continue;
    if(model.opaqueSource){block('unreadable-sheet',sheet.id);continue}
    const grid=branchSummary(ast.source.xmlParts.get(sheet.partPath));
    if(grid?.unavailable||grid?.competing&&!grid.sameAddresses)block('ambiguous-sheet-data',sheet.id);
  }
  for(const link of ast.source.diagnostics)
    if(changed.has(link.part) && link.issue)block('invalid-relationship',link.part+'#'+link.id);
  return issues;
}
export function checkWorkbookSave(ast:Root,changed:ReadonlySet<string>,rewrite=false) {
  const issues=saveProblems(ast,changed,rewrite);
  if(!issues.length)return;
  const signed=issues.some(item=>item.code==='signature-coverage');
  throw Object.assign(new Error(signed?'Remove digital signatures before rewriting this XLSX':
    '工作簿包含无法安全改写的数据分支或关系。请保留原件。'),{code:signed?'XLSX_SIGNED':'XLSX_UNSAFE_SAVE',issues});
}

type Archive=ReadonlyMap<string,Uint8Array>;

function protectedValues(parts:Archive,path:string) {
  const tree=inspectXlsxPartTree(parts,path);
  const nodes:readonly {kind:string}[]=tree.children;
  const root=nodes.find((node):node is XmlElement=>node.kind==='element');
  if (!root) throw new Error('工作表结构不完整，无法确认附加数据是否保留。');
  const grid=activeGrid(root,root.name.namespaceUri);
  const values=new Map<string,XmlElement[]>();
  for(const [row,cells] of grid?.columns??[]) {
    for(const [column,raw] of cells) {
      const opaque=opaquePayloads(raw);
      if(opaque.length)values.set(row+','+column,opaque);
    }
  }
  return values;
}

function linksIn(nodes:readonly XmlElement[], ids:Set<string>) {
  for(const node of nodes) {
    for(const {name,value} of node.attributes)
      if(name.namespaceUri===OOXML_NAMESPACE.relationshipAttributes ||
        name.namespaceUri===OOXML_NAMESPACE.strictRelationshipAttributes) ids.add(value);
    for(const child of node.children) if(child.kind==='element') linksIn([child],ids);
  }
}

function retainedLinks(parts:Archive, path:string, ids?:ReadonlySet<string>) {
  const graph=readXlsxPackageGraph(parts);
  const types=(name:string)=>ooxmlContentTypeForPart(graph.contentTypes,name);
  const outgoing=(source:string)=>graph.relationshipSets.find(
    (set:{sourcePart:string})=>set.sourcePart===source)?.relationships??[];
  const selected=ids??new Set<string>(outgoing(path).map((link:{id:string})=>link.id));
  const links=retainedOoxmlReferences(graph.relationshipSets,path,selected,types);
  return {...links,contentType:types(path)};
}

function preserved(parts:Archive, output:Archive, changed:Set<string>, path:string, ids?:ReadonlySet<string>) {
  const before=retainedLinks(parts,path,ids);
  return !before.targets.some(name=>changed.has(name)) && isDeepStrictEqual(before,retainedLinks(output,path,ids));
}

// Bulk edits and recalculation can change cells without going through a direct
// value edit. Compare selected source nodes and their links before publication.
export function checkOpaqueValues(opened:Root,original:Archive,output:Archive,changed:readonly string[]) {
  if (!changed.length) return;
  const paths=new Set(changed);
  const chain=opened.workbook.calculationChain;
  if(chain?.opaquePayload) {
    const path=chain.partPath;
    if(paths.has(path) || !output.has(path) || !preserved(original,output,paths,path))
      refuseChainRewrite(path);
  }
  for(const sheet of opened.workbook.sheets) {
    const cells=opened.worksheets.get(sheet.id)?.cells;
    const protectedCell=cells?.find(cell=>cell.opaqueValue);
    if(!protectedCell)continue;
    const path=sheet.partPath;
    if(!output.has(path))refuseOpaqueValue(protectedCell.reference);
    const prior=protectedValues(original,path);
    if(!prior.size || paths.has(path) && !isDeepStrictEqual(prior,protectedValues(output,path)))
      refuseOpaqueValue(protectedCell.reference);
    const ids=new Set<string>();
    for(const nodes of prior.values())linksIn(nodes,ids);
    if(!ids.size)continue;
    if(!preserved(original,output,paths,path,ids))refuseOpaqueValue(protectedCell.reference);
  }
}
