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
import { OOXML_NAMESPACE as ns } from '@mokrew/document/opc/ooxml/namespaces';
import { updateOoxmlPackageProperties } from '@mokrew/document/opc/ooxml/properties';
import type { parseOoxmlPackageModel } from '@mokrew/document/opc/ooxml/packageModel';
import { childOoxmlElements, getOoxmlAttribute, ooxmlName, type OoxmlPartDrafts } from '@mokrew/document/opc/ooxml/xmlAst';
import type { DocxXmlPart } from '../ast/xmlPart.js';

const dc = 'http://purl.org/dc/elements/1.1/';
const terms = 'http://purl.org/dc/terms/';
const xsi = 'http://www.w3.org/2001/XMLSchema-instance';
const allowed = new Map<string,string>();
for (const name of ['title','subject','creator','description','identifier','language']) allowed.set(name,dc);
for (const name of ['created','modified']) allowed.set(name,terms);
for (const name of ['keywords','lastModifiedBy','revision','lastPrinted','category','contentStatus','version']) allowed.set(name,ns.coreProperties);

type CoreIssue = {part:string;code:string;name:string};
type Model = ReturnType<typeof parseOoxmlPackageModel>;
type Child = {kind:string;value?:string};

// W3CDTF admits reduced precision. Calendar validation must reject February
// overflow even if a platform's Date.parse normalizes it into March.
function validDate(value:string, reduced:boolean) {
  const match = /^(\d{4})(?:-(\d{2})(?:-(\d{2})(?:T(?:[01]\d|2[0-3]):[0-5]\d(:[0-5]\d(?:\.\d+)?)?(Z|[+-](?:(?:0\d|1[0-3]):[0-5]\d|14:00))?)?)?)?$/u.exec(value);
  if (!match) return false;
  const [,year,month,day,seconds,zone] = match;
  if (reduced ? value.includes('T') && !zone : !seconds) return false;
  if (!month) return true;
  if (+month < 1 || +month > 12) return false;
  const last = new Date(0);
  last.setUTCFullYear(Number(year),+month,0);
  return !day || (+day >= 1 && +day <= last.getUTCDate());
}

export function projectCoreProperties(part:DocxXmlPart) {
  const issues:CoreIssue[] = [];
  const core:Record<string,string> = {};
  const root = childOoxmlElements(part.tree,ns.coreProperties,'coreProperties')[0];
  if (!root) issues.push({part:part.path,code:'invalid-core-root',name:'coreProperties'});
  for (const node of root ? childOoxmlElements(root,undefined,undefined) : []) {
    const name:string = node.name.localName;
    const issue = (code:string) => issues.push({part:part.path,code,name:node.name.qualifiedName});
    if (allowed.get(name)!==node.name.namespaceUri) { issue('unknown-core-property'); continue; }
    if (Object.hasOwn(core,name)) { issue('duplicate-core-property'); continue; }
    const value = node.children.filter((n:Child)=>n.kind==='text'||n.kind==='cdata').map((n:Child)=>n.value).join('');
    if (node.name.namespaceUri===terms) {
      const type = String(getOoxmlAttribute(node,xsi,'type')??'').trim();
      const prefix = type.includes(':') ? type.slice(0,type.indexOf(':')) : 'xmlns';
      const uri = getOoxmlAttribute(node,ns.xmlns,prefix) ?? getOoxmlAttribute(root,ns.xmlns,prefix);
      if (uri!==terms || !/^(?:[^:]+:)?W3CDTF$/u.test(type)) issue('invalid-core-date-type');
      if (!validDate(value,true)) issue('invalid-core-date');
    } else if (name==='lastPrinted' && !validDate(value,false)) issue('invalid-core-date');
    core[name]=value;
  }
  return {core,issues};
}

// Only the save pipeline can supply this symbol. User and Agent property
// commands continue to be limited to author and title.
const saveTime = Symbol('docx-save-time');
export function saveTimeProperty(value:string) {
  return {kind:'word.setCoreProperty', [saveTime]:value} as const;
}

export function editCoreProperty(entries:Parameters<typeof updateOoxmlPackageProperties>[0], model:Model,
  xmlParts:OoxmlPartDrafts, command:{kind:string;name?:unknown;value?:unknown;remove?:unknown}) {
  if (saveTime in command && typeof command[saveTime]==='string') {
    updateOoxmlPackageProperties(entries,{core:{modified:command[saveTime]}},{model,xmlParts});
    return;
  }
  const name = command.name;
  if (name!=='title' && name!=='creator') throw new Error('只能修改文档标题或作者');
  const value = command.remove===true ? null : command.value;
  if (value!==null && (typeof value!=='string'||value.length>32767||!value.isWellFormed()
    || /[\x00-\x08\x0b\x0c\x0e-\x1f\ufffe\uffff]/u.test(value))) throw new Error('无效的文档属性值');
  if (value===null && command.remove!==true) throw new Error('请明确选择删除属性');
  const path = (model.propertyParts as {core?:string}).core;
  if (!path) {
    if (value!==null) updateOoxmlPackageProperties(entries,{core:{[name]:value}},{model,xmlParts});
    return;
  }
  const tree = xmlParts.read(path);
  const root = childOoxmlElements(tree,ns.coreProperties,'coreProperties')[0];
  if (!root) throw new Error('无效的核心属性部件');
  const nodes = childOoxmlElements(root,dc,name);
  if (nodes.length>1) throw new Error('核心属性存在重复项，请先修复源文档');
  const node = nodes[0];
  if (value===null) {
    if (!node) return;
    root.children.splice(root.children.indexOf(node),1);
  } else if (node) {
    if (node.children.some((n:Child)=>n.kind==='element')) throw new Error('核心属性含有不支持的嵌套内容');
    const text = (n:Child)=>n.kind==='text'||n.kind==='cdata';
    if (node.children.filter(text).map((n:Child)=>n.value).join('')===value) return;
    node.children = [...node.children.filter((n:Child)=>!text(n)),{kind:'text',value}];
  } else {
    // Declare locally if the source uses a different prefix or shadows dc.
    const attributes = getOoxmlAttribute(root,ns.xmlns,'dc')===dc ? [] : [{name:ooxmlName('xmlns','dc',ns.xmlns),value:dc}];
    root.children.push({kind:'element',name:ooxmlName('dc',name,dc),attributes,children:[{kind:'text',value}]});
  }
  xmlParts.write(path,tree);
}
