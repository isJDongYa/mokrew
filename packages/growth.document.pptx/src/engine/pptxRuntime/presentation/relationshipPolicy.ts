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
import type { OoxmlContentTypesModel } from '@mokrew/document/opc/ooxml/index';
import { OOXML_NAMESPACE } from '@mokrew/document/opc/ooxml/namespaces';
import { ooxmlContentTypeForPart } from '@mokrew/document/opc/ooxml/packageModel';
import { childOoxmlElements, decodeOoxmlXmlSource, parseOoxmlXml, visitOoxmlElements } from '@mokrew/document/opc/ooxml/xmlAst';
import { pptxRelationshipRules, ruleForPptxOwner } from './relationshipRules.js';

type Link = { id:string; type:string; target:string; resolvedTarget:string; targetMode:string; diagnostic?:string };
type Model = {
  contentTypes:OoxmlContentTypesModel;
  relationshipSets: readonly { sourcePart:string; relationshipPart:string; relationships:readonly Link[] }[];
};
type Element = { name: {localName:string;namespaceUri:string}; attributes:{name:Element['name']; value:string}[] };
type Part = { root:string; namespace?:string; mime:string; references:Map<string,string[]>; invalidXml?:boolean };
type Row = { key:string; detail:Record<string,string|number|undefined> };
const unqualified = new Set(['dataModelExt:relId','textdata:id']);
const relationNamespaces = new Set<string>([OOXML_NAMESPACE.relationshipAttributes,OOXML_NAMESPACE.strictRelationshipAttributes]);
const pmlRoots = new Set(['presentation','presentationPr','cmAuthorLst','cmLst','handoutMaster','notesMaster',
  'notes','sld','sldLayout','sldMaster','sldSyncPr','tagLst','viewPr']);
function presentationNamespace(type:string) {
  if (type.startsWith(OOXML_NAMESPACE.relationshipAttributes+'/')) return OOXML_NAMESPACE.presentationml;
  if (type.startsWith(OOXML_NAMESPACE.strictRelationshipAttributes+'/')) return OOXML_NAMESPACE.strictPresentationml;
  return undefined;
}
// The same master can be used from many slides. Count distinct package targets,
// then check the required owner as well as the individual relationship sets.
const primaryOwners = new Map([['notesMaster','presentation'],['slideMaster','presentation'],
  ['slide','presentation'],['slideLayout','sldMaster']]);
const partPath = (link: Link) => itemAt(link.resolvedTarget.split(/[?#]/u,1), 0);
function accepts(media:string,mime:string) {
  const type=itemAt(mime.toLowerCase().split(';'), 0).trim();
  return !!type && media.toLowerCase().split(' ').some(template=>{
    const [start='',end]=template.split('*');
    return end===undefined ? type===start : type.startsWith(start) && type.endsWith(end);
  });
}
function extract(path:string,bytes:Uint8Array|undefined,mime:string):Part {
  const data:Part={root:'',mime,references:new Map<string, string[]>()};
  if (!path) { data.root='/'; return data; }
  if (mime.endsWith('digital-signature-origin')) { data.root='digital-signature-origin'; return data; }
  if (!bytes || !/xml$|vmlDrawing$/iu.test(mime)) return data;
  try {
    const doc=parseOoxmlXml(decodeOoxmlXmlSource(bytes),path);
    const [root]=childOoxmlElements(doc,undefined,undefined);
    data.root=root?.name.localName ?? '';
    if (root?.name.namespaceUri !== undefined) data.namespace=root.name.namespaceUri;
    visitOoxmlElements(doc,(element:Element)=>{
      for (const attribute of element.attributes) {
        const name=element.name.localName+':'+attribute.name.localName;
        const ns=attribute.name.namespaceUri;
        const vml=ns==='urn:schemas-microsoft-com:office:office' && attribute.name.localName==='relid';
        if (!vml && !relationNamespaces.has(ns) && (ns || !unqualified.has(name))) continue;
        const refs=data.references.get(attribute.value) ?? [];
        refs.push(name);
        data.references.set(attribute.value,refs);
      }
    });
  } catch { data.invalidXml=true; }
  return data;
}

// This is a separate read-only inventory. An unknown or compatibility-only
// relationship is preserved. No external resources are retrieved.
export function inspectPptxRelationshipRules(entries:ReadonlyMap<string,Uint8Array>,model:Model,signal?:AbortSignal) {
  const parts=new Map<string,Part>();
  const read=(path:string) => {
    const cached = parts.get(path);
    if (cached) return cached;
    signal?.throwIfAborted();
    const mime = path && ooxmlContentTypeForPart(model.contentTypes, path) || '';
    const part = extract(path, entries.get(path), mime);
    parts.set(path, part);
    return part;
  };
  const customXml=new Set<string>();
  const masterPaths=new Set<string>();
  const declared=new Map<string,Set<string>>();
  for (const set of model.relationshipSets) {
    for (const link of set.relationships) {
      if (link.targetMode!=='Internal') continue;
      const role=pptxRelationshipRules.get(link.type)?.role;
      if (!role) continue;
      const path=partPath(link);
      if (role==='customXml') customXml.add(path);
      if (role==='notesMaster') masterPaths.add(path);
      if (primaryOwners.has(role) && primaryOwners.get(role)===read(set.sourcePart).root) {
        const paths=declared.get(role) ?? new Set<string>();
        paths.add(path);
        declared.set(role,paths);
      }
    }
  }
  const rows:Row[]=[];
  const required: Record<string, readonly string[]> = {
    '/':['officeDocument'], presentation:['presProps','slideMaster'], sldMaster:['slideLayout'],
    sldLayout:['slideMaster'], notes:['slide','notesMaster'], sld:['slideLayout'], sldSyncPr:['slideUpdateUrl'],
    'digital-signature-origin':['signature'],
  };
  const checkedOwners=new Set<string>();
  function checkMinimum(source:string,kind:string,counts:Map<string,number>) {
    checkedOwners.add(source);
    for (const role of Object.hasOwn(required,kind) ? required[kind] ?? [] : []) {
      if (!counts.has(role)) rows.push({key:role,detail:{
        source:source||'/',sourceKind:kind,roleCount:0,roleLimit:role==='slideMaster'&&kind==='presentation'||
          role==='slideLayout'&&kind==='sldMaster'?'1..n':'1',roleIssues:'missing-required',ruleResult:'role-review',
      }});
    }
  }
  for (const set of model.relationshipSets) {
    const owner=read(set.sourcePart);
    const sourceKind=customXml.has(set.sourcePart)?'customXml':owner.root;
    const counts=new Map<string,number>();
    const diagrams:Part[]=[];
    for (const link of set.relationships) {
      const spec=pptxRelationshipRules.get(link.type);
      if (!spec) continue;
      counts.set(spec.role,(counts.get(spec.role)??0)+1);
      if (spec.role==='diagramData' && link.targetMode==='Internal') diagrams.push(read(partPath(link)));
    }
    checkMinimum(set.sourcePart,sourceKind,counts);
    const ids=new Set(set.relationships.map(link=>link.id));
    for (const [id,refs] of owner.references) {
      if (!id || ids.has(id) || refs.every(name=>name==='dataModelExt:relId')) continue;
      rows.push({key:id,detail:{source:set.sourcePart||'/',sourceKind,part:set.relationshipPart,
        referenceElements:refs.join(' '),referenceCount:refs.length,roleIssues:'missing-reference',ruleResult:'role-review'}});
    }
    for (const link of set.relationships) {
      signal?.throwIfAborted();
      const spec=ruleForPptxOwner(link.type,sourceKind);
      const internal=link.targetMode==='Internal';
      const target=internal ? read(partPath(link)) : undefined;
      const detail: Row['detail']={source:set.sourcePart||'/',sourceKind,type:link.type,mode:link.targetMode,
        part:set.relationshipPart,target:link.target,contentType:target?.mime,targetRoot:target?.root};
      rows.push({key:link.id,detail});
      if (!spec) {
        detail.ruleResult='role-unknown';
        continue;
      }
      const allowed=spec.references.split(' ');
      let refs=owner.references.get(link.id) ?? [];
      if (spec.use==='diagram-data-reference' && !refs.length) refs=diagrams.flatMap(d=>d.references.get(link.id)??[]);
      const matched=refs.filter(name=>allowed.includes(name));
      const count=counts.get(spec.role) ?? 0;
      const use=spec.use==='implicit' && matched.length?'explicit':spec.use;
      Object.assign(detail,{allowedOwners:spec.owners,allowedModes:spec.mode,allowedTypes:spec.media,
        expectedRoot:spec.targetRoot,relationshipUse:use,referenceElements:matched.join(' '),referenceCount:matched.length,
        roleCount:count,roleLimit:spec.count});
      const issues:string[]=[];
      if (spec.owners!=='*' && !spec.owners.split(' ').includes(sourceKind)) issues.push('owner');
      if (!spec.mode.split('/').includes(link.targetMode)) issues.push('mode');
      const expected=presentationNamespace(link.type);
      if (expected && pmlRoots.has(sourceKind) && !customXml.has(set.sourcePart) && owner.namespace!==expected) {
        issues.push('owner-namespace');
      }
      if (link.diagnostic) issues.push(link.diagnostic);
      if (target) {
        if (!entries.has(partPath(link))) issues.push('missing-target');
        else {
          if (!accepts(spec.media,target.mime)) issues.push('content-type');
          if (target.invalidXml || spec.targetRoot && target.root!==spec.targetRoot) issues.push('target-root');
          else if (expected && pmlRoots.has(spec.targetRoot) && target.namespace!==expected) {
            detail.expectedNamespace=expected;
            detail.targetNamespace=target.namespace;
            issues.push('target-namespace');
          }
          const requiredOwner=primaryOwners.get(spec.role);
          if (requiredOwner && !declared.get(spec.role)?.has(partPath(link))) {
            detail.requiredOwner=requiredOwner;
            issues.push('missing-primary-owner');
          }
          if (spec.role==='notesMaster' && masterPaths.size>1) {
            detail.packagePartCount=masterPaths.size;
            issues.push('package-cardinality');
          }
        }
      }
      if ((spec.count==='0..1'||spec.count==='1') && count>1) issues.push('cardinality');
      if ((use==='explicit'||use==='diagram-data-reference') && !matched.length) issues.push('reference');
      if (use==='compatibility-only'||use==='example') issues.push(use);
      detail.ruleResult=issues.length?'role-review':'role-matched';
      if (issues.length) detail.roleIssues=issues.join(' ');
    }
  }
  // A required owner can have no .rels item at all. Inspect actual target
  // parts already reached above. Do not infer owners from directory names.
  for (const [path,item] of parts) {
    if (!checkedOwners.has(path) && !customXml.has(path)) checkMinimum(path,item.root,new Map<string, number>());
  }
  return rows;
}
