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
import { itemAt } from '@mokrew/contracts/field-values';
import { OOXML_NAMESPACE as ns } from '@mokrew/document/opc/ooxml/namespaces';
import { webBindingUri, x15Namespace } from './worksheetWebExtensions.js';
import { readXlsxPackageGraph } from '../opc/partTrees.js';

type Name = { namespaceUri: string; localName: string };
type Attribute = {name: Name; value: string};
type Text = {kind: string; value?: string};
type Element = {name: Name; attributes: Attribute[]; children: Text[]};
type Relationship = { resolvedTarget: string; targetMode: string; type: string };
const chartNamespaces = new Set<string>([ns.chart,ns.strictChart,'http://schemas.microsoft.com/office/drawing/2014/chartex']);
const sheetNamespaces = new Set<string>([ns.spreadsheetml,ns.strictSpreadsheetml,ns.spreadsheet2010DataValidation]);
const formulaNames = new Set(['f','formula','formula1','formula2','definedName','calculatedColumnFormula','totalsRowFormula']);
const xm='http://schemas.microsoft.com/office/excel/2006/main';
const attribute=(node:Element,name:string)=>node.attributes.find(a=>!a.name.namespaceUri && a.name.localName===name)?.value;

// Unknown extension data can embed a sample worksheet or an x:f element.
// Descend only through formula-bearing OOXML vocabularies and known extension
// containers. A matching leaf namespace alone does not prove ownership.
const containers=new Set<string>([...sheetNamespaces,...chartNamespaces,xm,ns.markupCompatibility,
  ns.drawingml,ns.strictDrawingml,ns.spreadsheetDrawing,ns.strictSpreadsheetDrawing,ns.drawing2010]);
const extensionData=new Set(['dataValidations','conditionalFormattings','sparklineGroups']);
import type { OoxmlXmlElement, OoxmlXmlNode } from '@mokrew/document/opc/ooxml/index';
export function visitFormulaElements(parent:{children:OoxmlXmlNode[];name?:Name;attributes?:Attribute[]},visit:(node:OoxmlXmlElement)=>void) {
  const extension=parent.name?.localName==='ext';
  for (const child of parent.children) {
    if(child.kind!=='element')continue;
    const node=child;
    const {namespaceUri,localName}=node.name;
    if(extension&&namespaceUri===x15Namespace&&localName==='webExtensions'&&
      parent.name&&sheetNamespaces.has(parent.name.namespaceUri)&&parent.attributes?.find(a=>!a.name.namespaceUri&&a.name.localName==='uri')?.value?.toUpperCase()===webBindingUri){
      for(const binding of node.children)if(binding.kind==='element'&&binding.name.namespaceUri===x15Namespace&&
        binding.name.localName==='webExtension')for(const field of binding.children)
        if(field.kind==='element'&&field.name.namespaceUri===xm&&field.name.localName==='f')visit(field);
      continue;
    }
    if(!containers.has(namespaceUri))continue;
    if(extension && !(namespaceUri===ns.spreadsheet2010DataValidation&&extensionData.has(localName)
        || namespaceUri===ns.drawing2010&&localName==='cameraTool'))continue;
    visit(node);
    visitFormulaElements(node,visit);
  }
}

export function internalHyperlinkLocation(element:Element, field:Attribute) {
  return element.name.localName==='hyperlink' && field.name.localName==='location'
    && !element.attributes.some(item=>item.name.localName==='id');
}

// A formula is one lexical unit even if split across XML text, comments and CDATA.
// Preserve all untouched XML, including opaque extensions with familiar local names.
export function rewriteFormulaHost(element:Element | undefined, rewrite:(formula:string)=>string):boolean {
  if (!element) return false;
  const {namespaceUri,localName}=element.name;
  if (namespaceUri===ns.drawing2010 && localName==='cameraTool') {
    const range=element.attributes.find(a=>!a.name.namespaceUri && a.name.localName==='cellRange');
    if (!range) return false;
    const next=rewrite(range.value);
    if (next===range.value) return false;
    range.value=next;
    return true;
  }
  const sheet=sheetNamespaces.has(namespaceUri);
  const chart=chartNamespaces.has(namespaceUri);
  if (!sheet && !chart && namespaceUri!==xm) return false;
  let changed=false;
  if (sheet ? formulaNames.has(localName) : localName==='f') {
    const nodes=element.children.filter(n=>n.kind==='text' || n.kind==='cdata');
    if (nodes.length && !element.children.some(n=>n.kind==='element')) {
      const original=nodes.map(n=>n.value).join('');
      const next=rewrite(original);
      if (next!==original) {
        const head=itemAt(nodes, 0);
        if (head.kind==='cdata' && next.includes(']]>')) head.kind='text';
        head.value=next;
        for (const rest of nodes.slice(1)) rest.value='';
        changed=true;
      }
    }
  }
  for (const field of element.attributes) {
    const name=field.name.localName;
    if (field.name.namespaceUri || !(name==='formula' || internalHyperlinkLocation(element,field)
      || (localName==='cfvo' && name==='val' && attribute(element,'type')==='formula'))) continue;
    const next=rewrite(field.value);
    if (next!==field.value) { field.value=next; changed=true; }
  }
  return changed;
}

// The vocabulary inside custom XML data, an external workbook or a revision
// history is independent of the live grid. A payload can be valid sheet XML
// at any OPC location. Resolve the part's role before looking at its tags.
export function detachedFormulaParts(entries:Parameters<typeof readXlsxPackageGraph>[0]) {
  const passive=new Set<string>();
  for(const set of readXlsxPackageGraph(entries).relationshipSets)for(const link of set.relationships) {
    if(link.targetMode==='Internal' && /\/(?:customXml|externalLink|revisionLog)$/u.test(link.type))
      passive.add(link.resolvedTarget);
  }
  return passive;
}

// Resolve unqualified chart and table formulas through package relationships,
// never by guessing a sheet from the part filename or ordinal.
export function relatedFormulaOwners(entries:Parameters<typeof readXlsxPackageGraph>[0],sheets:ReadonlyMap<string,string>) {
  const pack=readXlsxPackageGraph(entries);
  const sets=new Map<string,readonly Relationship[]>(pack.relationshipSets.map((set:{sourcePart:string;relationships:readonly Relationship[]})=>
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
      // A camera on the same sheet stores its source without a qualifier.
      link(related.resolvedTarget,owner);
      for (const nested of sets.get(related.resolvedTarget) ?? []) {
        if (nested.type.endsWith('/chart') || nested.type.endsWith('/chartEx')) link(nested.resolvedTarget,owner);
      }
    }
  }
  return owners;
}
