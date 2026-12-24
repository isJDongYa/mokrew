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
import { OOXML_NAMESPACE as ns, processMarkupCompatibility } from '@mokrew/document/opc/ooxml/index';
import { ooxmlSchemaProfile, validateOoxmlSchema } from '@mokrew/document/opc/ooxml/schemaValidation';
import type { DocxXmlPart } from './ast/xmlPart.js';

type Family = 'strict' | 'transitional';
type Part = {path:string;contentType?:string};
type XmlName = {namespaceUri?:string;localName:string};
type Node = {kind:string;name?:XmlName;children?:Node[];attributes?:{name:XmlName;value:string}[]};
type Rule = 'hint-cs' | 'math-empty-delete' | 'strict-number-format' | 'picture-office-lock' | 'picture-office-child' | 'graphic-word-shape';
type Difference = {part:string;rule:Rule;ecma2016:'accepted'|'rejected';iso2026:'accepted'|'rejected'};

type ExtraIssue = (kind:'structure'|'lexical', detail:string, xpath:string)=>void;

// Enforce canonical Base64 lexical forms without decoding the drawing
// payload or recording any authored binary data in diagnostics.
function validDrawingData(value:string) {
  const compact=value.replace(/[\t\n\r ]/gu,'');
  if(compact.length%4!==0||!/^[A-Za-z0-9+/]*={0,2}$/u.test(compact))return false;
  if(compact.endsWith('=='))return /[AQgw]==$/u.test(compact);
  return !compact.endsWith('=')||/[AEIMQUYcgkosw048]=$/u.test(compact);
}

function classify(detail:string){
  if (/missing child|not expected|expected is|is required but missing|not allowed|no matching global (?:element )?declaration/iu.test(detail))
    return 'structure';
  if (/facet|not a valid value|not a valid member|not an element of|pattern|enumeration|must be a value/iu.test(detail))
    return 'lexical';
  return 'xml';
}

// Identify the known rule changes on the selected MC branch only.
// A rule-level comparison does not claim full 2026 validation of the package.
function differences(tree:DocxXmlPart['tree'], family:Family, part:string, extra:ExtraIssue, signal?:AbortSignal) {
  const w=family==='strict'?ns.strictWordprocessingml:ns.wordprocessingml;
  const m=family==='strict'?ns.strictMath:ns.math;
  const drawing=family==='strict'?ns.strictDrawingml:ns.drawingml;
  const result=new Map<Rule,Difference>();
  function mark(rule:Rule,accepted:boolean){
    result.set(rule,{part,rule,ecma2016:accepted?'accepted':'rejected',iso2026:accepted?'rejected':'accepted'});
  }
  function walk(node:Node,parent?:XmlName,grandparent?:XmlName) {
    const name=node.name;
    if(family==='transitional'&&name?.namespaceUri===ns.vml&&name.localName==='shape'){
      const data=node.attributes?.find(a=>a.name.namespaceUri===ns.officeVml&&a.name.localName==='gfxdata');
      if(data&&!validDrawingData(data.value))extra('lexical','o:gfxdata is not valid xsd:base64Binary','//v:shape/@o:gfxdata');
    }
    if (name?.namespaceUri===w) {
      const matches=(localName:string,value:string)=>node.attributes?.some(attr=>
        attr.name.namespaceUri===w&&attr.name.localName===localName&&attr.value===value);
      if(name.localName==='rFonts'&&matches('hint','cs')) mark('hint-cs',false);
      if(family==='strict'&&name.localName==='pgNumType'&&matches('fmt','decimalFullWidth2')) mark('strict-number-format',true);
      if(name.localName==='del'&&parent?.namespaceUri===w&&parent.localName==='ins'&&
          grandparent?.namespaceUri===m&&grandparent.localName==='ctrlPr'&&
          !node.children?.some(child=>child.kind==='element')) mark('math-empty-delete',false);
    }
    if(name?.namespaceUri===ns.wordprocessingShape&&name.localName==='wsp'&&
        parent?.namespaceUri===drawing&&parent.localName==='graphicData') mark('graphic-word-shape',false);
    // ISO 29500:2026 removed the Office namespace wildcard from
    // CT_Picture only. The corresponding CT_Object wildcard is unchanged.
    if(family==='transitional'&&name?.namespaceUri===ns.officeVml&&
        parent?.namespaceUri===w&&parent.localName==='pict'){
      mark(name.localName==='lock'?'picture-office-lock':'picture-office-child',true);
    }
    for(const child of node.children??[])if(child.kind==='element')walk(child,name,parent);
  }
  signal?.throwIfAborted();
  const root=(tree as Node).children?.find(node=>node.kind==='element');
  if (root?.name?.namespaceUri!==w) return [];
  const selected=processMarkupCompatibility(tree,ooxmlSchemaProfile(family).namespaces,
    {ignorePreservation:true,validateOrder:true});
  walk(selected);
  return [...result.values()];
}

export function validateDocxEdition(entries:ReadonlyMap<string,Uint8Array>, parts:readonly Part[],
  family:Family, xmlParts:readonly DocxXmlPart[], signal?:AbortSignal) {
  const edition='ECMA-376:2016';
  let report:ReturnType<typeof validateOoxmlSchema>;
  try {
    report=validateOoxmlSchema(entries,parts,family,signal);
  } catch (cause) {
    signal?.throwIfAborted();
    // XML- and document-level issues are returned by validateOoxmlSchema.
    // A catalog/validator setup failure has no document verdict.
    throw Object.assign(new Error(edition+' '+family+' 模式验证器未能初始化，无法判定文档是否符合该模式。',{cause}),
      {code:'docx-schema-compiler',category:'schema-compiler',edition,family});
  }
  const paths=new Set(parts.map(p=>p.path));
  const versionDifferences:Difference[]=[];
  const issues=report.issues.map(issue=>({...issue,category:classify(issue.detail)}));
  const malformed=new Set(issues.filter(i=>!i.xpath&&i.category==='xml').map(i=>i.part));
  for(const part of xmlParts) {
    if(!paths.has(part.path)||malformed.has(part.path))continue;
    const recordIssue:ExtraIssue=(category,detail,xpath)=>{
      // Keep part counts consistent with the base validator, including
      // reports whose diagnostic list has already hit its display limit.
      if (issues.length>=100||issues.some(issue=>issue.part===part.path))return;
      report.invalidParts+=1;
      report.issueCount+=1;
      issues.push({part:part.path,category,detail,xpath});
    };
    versionDifferences.push(...differences(part.tree,family,part.path,recordIssue,signal));
  }
  return {...report,issues,edition,comparison:'ISO/IEC 29500:2026',comparisonScope:'known-rules',
    strictDefaultsAdjusted:family==='strict',versionDifferences};
}
