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
import { inspectXlsxPartTree } from '../opc/partTrees.js';
import { ooxmlContentTypeForPart, type parseOoxmlPackageModel } from '@mokrew/document/opc/ooxml/packageModel';
import { childOoxmlElements, firstOoxmlElement, getOoxmlAttribute } from '@mokrew/document/opc/ooxml/xmlAst';

const styleNamespace = 'http://schemas.microsoft.com/office/drawing/2012/chartStyle';
// MS-ODRAWXML 2.1.1–2 defines the 2012 URI. External also writes a 2011
// relationship paired with the same 2012 vocabulary and content type.
const relationPrefixes = ['2012','2011'].map(year=>'http://schemas.microsoft.com/office/'+year+'/relationships/');
const artNamespaces = new Set(['http://schemas.openxmlformats.org/drawingml/2006/main', 'http://purl.oclc.org/ooxml/drawingml/main']);
const typeByRelation = { chartStyle: 'application/vnd.ms-office.chartstyle+xml', chartColorStyle: 'application/vnd.ms-office.chartcolorstyle+xml' } as const;
type Element = { kind: 'element'; name: { namespaceUri: string; localName: string }; children: { kind: string }[] };
type Relationship = { id:string;type: string; targetMode: string; resolvedTarget?: string };
type Package = ReturnType<typeof parseOoxmlPackageModel>;

function root(entries: import('@mokrew/document/opc/ooxml/index').OoxmlArchiveEntries, part: string): Element | undefined {
  if (!entries.has(part)) return;
  try { return inspectXlsxPartTree(entries, part).children.find(node => node.kind === 'element') }
  catch { return undefined }
}
function attr(element: Element | undefined, name: string): string | undefined { return getOoxmlAttribute(element, '', name) }
function unsigned(value: string | undefined): number | undefined {
  if (value !== undefined && /^\d+$/u.test(value) && Number(value) <= 0xffffffff) return Number(value);
  return undefined;
}
function direct(element: Element, namespace?: string, name?: string): Element[] {
  return childOoxmlElements(element, namespace, name);
}

// MS-ODRAWXML 2.2.1 and 2.7.4.1. These are built-in style numbers,
// independent of IDs in the separate chartStyle/colorStyle package parts.
export function readChartStyleChoice(space:Element) {
  const mc=ns.markupCompatibility;
  const c14='http://schemas.microsoft.com/office/drawing/2007/8/2/chart';
  const chart=space.name.namespaceUri;
  for(const wrapper of direct(space,mc,'AlternateContent')){
    const options=direct(wrapper,mc,'Choice');
    const fallback=direct(wrapper,mc,'Fallback').flatMap(n=>direct(n,chart,'style'));
    const choices=options.flatMap(branch=>direct(branch,c14,'style').map(node=>({branch,node})));
    if(!fallback.length&&!choices.length)continue;
    const selected=choices.find(({branch})=>{
      const prefixes=attr(branch,'Requires')?.trim().split(/\s+/u);
      return prefixes?.length&&prefixes.every(prefix=>[branch,wrapper,space].map(owner=>
        getOoxmlAttribute(owner,ns.xmlns,prefix)).find(value=>value!==undefined)===c14);
    });
    const modern=unsigned(attr(selected?.node,'val'));
    const classic=unsigned(attr(fallback[0],'val'));
    const choice=modern&&modern>=101&&modern<=148?modern:undefined;
    const backup=classic&&classic<=48?classic:undefined;
    const info={choice,fallback:backup,selected:choice?'choice':backup?'fallback':'unavailable'};
    const editable=!!choice&&!!backup&&options.length===1&&choices.length===1&&fallback.length===1&&
      direct(space,chart,'style').length===0;
    return {info,style:choice?choice-100:backup,editable,primary:selected?.node,backup:fallback[0]};
  }
  return undefined;
}

export function readXlsxChartStyles(entries: import('@mokrew/document/opc/ooxml/index').OoxmlArchiveEntries, model: Package, path: string) {
  const relationships: readonly Relationship[] = model.relationshipSets.find(({ sourcePart }: { sourcePart: string }) => sourcePart === path)?.relationships ?? [];
  const diagnostics:string[]=[];
  function resolve(kind: keyof typeof typeByRelation, tag: string) {
    const matches=relationships.filter(rel=>relationPrefixes.some(prefix=>rel.type===prefix+kind));
    if(!matches.length)return;
    const link=itemAt(matches, 0);
    if(matches.length===1&&link.targetMode==='Internal'&&link.resolvedTarget){
      const part=link.resolvedTarget;
      const content=ooxmlContentTypeForPart(model.contentTypes,part)?.toLowerCase()===typeByRelation[kind]&&root(entries,part);
      if(content&&content.name.namespaceUri===styleNamespace&&content.name.localName===tag)
        return {part,content,relationshipId:link.id,relationshipType:link.type};
    }
    diagnostics.push('Invalid '+kind+' relationship '+link.id);
    return undefined;
  }
  const style = resolve('chartStyle', 'chartStyle'), colors = resolve('chartColorStyle', 'colorStyle');
  if (!style && !colors && !diagnostics.length) return;
  const chartStyle = style && { part: style.part, relationshipId:style.relationshipId, relationshipType:style.relationshipType, id: unsigned(attr(style.content, 'id')), components: direct(style.content, styleNamespace).map(item => {
    const ref = (name: string) => firstOoxmlElement(item, styleNamespace, name);
    return { name: item.name.localName, fillIndex: unsigned(attr(ref('fillRef'), 'idx')), lineIndex: unsigned(attr(ref('lnRef'), 'idx')),
      fontIndex: attr(ref('fontRef'), 'idx') };
  }) };
  const baseColors = colors ? direct(colors.content).filter(color => artNamespaces.has(color.name.namespaceUri)).map(color => ({
    kind: color.name.localName, value: attr(color, 'val'),
  })) : [];
  const colorStyle = colors && { part: colors.part, relationshipId:colors.relationshipId, relationshipType:colors.relationshipType, id: unsigned(attr(colors.content, 'id')), method: attr(colors.content, 'meth'),
    colors: baseColors, variations: direct(colors.content, styleNamespace, 'variation').map(item => direct(item)
      .map(value => ({ kind: value.name.localName, value: attr(value, 'val') }))) };
  return { chartStyle, colorStyle, diagnostics };
}
