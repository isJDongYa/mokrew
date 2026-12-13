import { OOXML_NAMESPACE as ns } from '@mokrew/document/opc/ooxml/namespaces';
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

export function internalHyperlinkLocation(element:Element, field:Attribute) {
  return element.name.localName==='hyperlink' && field.name.localName==='location'
    && !element.attributes.some(item=>item.name.localName==='id');
}

// A formula is one lexical unit even if split across XML text, comments and CDATA.
// Preserve all untouched XML, including opaque extensions with familiar local names.
export function rewriteFormulaHost(element:Element | undefined, rewrite:(formula:string)=>string):boolean {
  if (!element) return false;
  const {namespaceUri,localName}=element.name;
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
        const head=nodes[0]!;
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

// Resolve unqualified chart and table formulas through package relationships,
// never by guessing a sheet from the part filename or ordinal.
export function relatedFormulaOwners(entries:Parameters<typeof readXlsxPackageGraph>[0],sheets:ReadonlyMap<string,string>) {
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
  return owners;
}
