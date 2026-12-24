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
import { optionalField } from '@mokrew/contracts/field-values';
import type { OoxmlXmlElement as Element, OoxmlXmlNode, OoxmlXmlDocument } from '@mokrew/document/opc/ooxml/index';
import { createHash } from 'node:crypto';
import { OOXML_NAMESPACE as ns } from '@mokrew/document/opc/ooxml/namespaces';
import { pptxIdentityExtension } from './nodeIdentity.js';


import type { PresentationSnapshot } from '../presentationTypes.js';
export type ComparisonExtension = Readonly<{
  partPath: string; hostKind: string; hostShapeId?: string; parent: string;
  name: string; position: number; key: string; fingerprint: string;
}>;
const hosts = new Map([
  ['presentation','presentation'], ['presentationPr','presentationProperties'], ['viewPr','viewProperties'],
  ['sldMaster','master'], ['sldLayout','layout'], ['notes','notes'], ['notesMaster','notesMaster'],
  ['handoutMaster','handoutMaster'],
]);
const p = new Set<string>([ns.presentationml,ns.strictPresentationml]);
const a = new Set<string>([ns.drawingml,ns.strictDrawingml]);
const shapes = new Set(['sp','grpSp','pic','cxnSp','graphicFrame','contentPart']);
const hash = (text: string) => createHash('sha256').update(text).digest('hex');
const attr = (node: Element, key: string) => node.attributes.find(t => t.name.qualifiedName === key)?.value;
const element = (node: OoxmlXmlNode): node is Element => node.kind === 'element';

// Values already represented by live AST fields must not be reported again as
// source-only differences after a cold reopen. Require the correct host, URI
// and expanded name; a foreign element with the same local name is unrelated.
const typed = new Map([
  ['{FD5EFAAD-0ECE-453E-9831-46B23BE46B34}', '2012/chartTrackingRefBased'],
  ['{D31A062A-798A-4329-ABDD-BBA856620510}', '2010/defaultImageDpi'],
  ['{E76CE94A-603C-4142-B9EB-6D1370010A27}', '2010/discardImageEditData'],
]);
function represented(kind: string, uri: string, child: Element) {
  const {localName,namespaceUri} = child.name;
  if (kind==='presentationProperties') {
    const id = typed.get(uri.toUpperCase());
    if (!id) return false;
    const [year,field] = id.split('/');
    return namespaceUri==='http://schemas.microsoft.com/office/powerpoint/'+year+'/main' && localName===field;
  }
  if (kind==='presentation') {
    if (uri===pptxIdentityExtension) return true;
    return uri.toUpperCase()==='{521415D9-36F7-43E2-AB2F-B90AF26B5E84}' && localName==='sectionLst' &&
      namespaceUri==='http://schemas.microsoft.com/office/powerpoint/2010/main';
  }
  return kind==='theme' && localName==='themeFamily' && namespaceUri==='http://schemas.microsoft.com/office/thememl/2012/main'
    && (uri===namespaceUri || uri==='{05A4C25C-085E-4340-85A3-A5531E510DB2}');
}

// Hash a single extension child, including all descendants exactly once.
// Prefixes, namespace declarations and attribute order do not identify an edit.
function fingerprint(node: Element) {
  const checksum = createHash('sha256');
  function visit(n: OoxmlXmlNode) {
    if (!element(n)) {
      if (n.kind==='text' || n.kind==='cdata') checksum.update(JSON.stringify(n.value));
      return;
    }
    const attrs = n.attributes.filter(t => t.name.namespaceUri!==ns.xmlns)
      .map(t => JSON.stringify([t.name.namespaceUri,t.name.localName,t.value])).sort();
    checksum.update(JSON.stringify([n.name.namespaceUri,n.name.localName,attrs]));
    for (const child of n.children) visit(child);
    checksum.update('/');
  }
  visit(node);
  return checksum.digest('hex');
}

// Called on the parser's existing trees, never on package bytes at comparison
// time. Restrict traversal to presentation hosts. A property part, comment,
// external relationship or verification record cannot enter this projection.
export function captureComparisonExtensions(document: OoxmlXmlDocument, partPath: string, output: ComparisonExtension[]) {
  const root = document.children.find(element);
  if (!root) return;
  const kind = p.has(root.name.namespaceUri) ? hosts.get(root.name.localName)
    : a.has(root.name.namespaceUri) && ['theme','themeOverride'].includes(root.name.localName) ? 'theme' : undefined;
  if (!kind) return;
  const hostKind: string = kind;
  const hostRoot = root.name.localName;
  const occurrences = new Map<string, number>();
  function inspect(list: Element, parent: string, hostShapeId?: string) {
    for (const slot of list.children) {
      if (!element(slot) || slot.name.namespaceUri!==list.name.namespaceUri || slot.name.localName!=='ext') continue;
      const uri = attr(slot,'uri') ?? '';
      const uriHash = hash(uri);
      for (const item of slot.children) {
        if (!element(item) || parent===hostRoot && represented(hostKind,uri,item)) continue;
        const { namespaceUri, localName, qualifiedName } = item.name;
        const key = hash(JSON.stringify([parent,uriHash,namespaceUri,localName]));
        const position = occurrences.get(key) ?? 0;
        occurrences.set(key,position+1);
        output.push(Object.freeze({ partPath,hostKind,...optionalField('hostShapeId', hostShapeId),parent,name:qualifiedName.slice(0,128),
          key,position,fingerprint:fingerprint(item) }));
      }
    }
  }
  function walk(node: Element, path: string, owner?: string) {
    let ordinals: Map<string,number> | undefined;
    for (const child of node.children) {
      if (!element(child)) continue;
      const {namespaceUri,localName} = child.name;
      if (!p.has(namespaceUri) && !a.has(namespaceUri)) continue;
      if (localName==='extLst') { inspect(child,path,owner); continue }
      if (!child.children.length || localName==='modifyVerifier') continue;
      const name = (p.has(namespaceUri)?'p:':'a:')+localName;
      let shapeId: string | undefined;
      if (p.has(namespaceUri) && shapes.has(localName)) {
        const nv = child.children.find(element)?.children.find((c): c is Element => element(c) && c.name.localName==='cNvPr');
        const id = nv && attr(nv,'id');
        if (id && /^\d{1,10}$/u.test(id)) shapeId = id;
      }
      ordinals ??= new Map<string, number>();
      const i = ordinals.get(name) ?? 0;
      ordinals.set(name,i+1);
      const parent = path+'/'+name+(shapeId?'#'+shapeId:'['+i+']');
      walk(child,parent.length>512?'@'+hash(parent):parent,shapeId ?? owner);
    }
  }
  walk(root,root.name.localName);
}

type Emit = (kind:string, target:{hostKind:string; partPath?:string; hostShapeId?:string; parent?:string; name?:string; position?:number; field?:string}, before?:unknown, after?:unknown)=>void;
export function comparePresentationExtensions(base: PresentationSnapshot, live: PresentationSnapshot, emit: Emit, signal?: AbortSignal) {
  const before = base.presentation, after = live.presentation;
  const partPath = live.source?.presentationPropertiesPart ?? base.source?.presentationPropertiesPart;
  const settings = {hostKind:'presentationProperties',...optionalField('partPath', partPath)};
  for (const field of ['defaultImageDpi','discardImageEditData'] as const) {
    emit('presentation',{...settings,field},before.properties?.[field],after.properties?.[field]);
  }
  emit('presentation',{...settings,field:'chartTrackingRefBased'},before.chartTrackingRefBased,after.chartTrackingRefBased);
  function owners(ast: PresentationSnapshot) {
    const {presentation,source} = ast;
    const paths = new Map<string,string>();
    function allow(record: {partPath?:string} | undefined, kind: string) {
      if (record?.partPath) paths.set(record.partPath,kind);
    }
    allow(presentation,'presentation');
    if (source?.presentationPropertiesPart) paths.set(source.presentationPropertiesPart,'presentationProperties');
    if (source?.viewPropertiesPart) paths.set(source.viewPropertiesPart,'viewProperties');
    for (const [kind,group] of [['master',presentation.masters],['layout',presentation.layouts],['notesMaster',presentation.notesMasters],['handoutMaster',presentation.handoutMasters]] as const) {
      for (const item of group) allow(item,kind);
    }
    for (const page of presentation.slides) {
      allow(page,'slide');
      allow(page.notes,'notes');
    }
    // The package may also carry detached themes. Only follow the native AST
    // relationships of a presentation host. No attachment or external reads.
    for (const links of source?.relationshipSets ?? []) {
      if (!paths.has(links.sourcePart)) continue;
      for (const r of links.relationships) {
        if (r.targetMode==='Internal' && /\/(?:theme|themeOverride)$/u.test(r.type)) paths.set(r.resolvedTarget,'theme');
      }
    }
    return paths;
  }
  const previousHosts = owners(base), currentHosts = owners(live);
  function families(doc: PresentationSnapshot['presentation'], hosts: Map<string,string>) {
    const byPart = new Map<string,string>();
    for (const theme of doc.themes ?? []) {
      if (theme.partPath && hosts.get(theme.partPath)==='theme' && theme.family) byPart.set(theme.partPath,hash(JSON.stringify(theme.family)));
    }
    return byPart;
  }
  const old = families(before,previousHosts), current = families(after,currentHosts);
  for (const partPath of new Set([...old.keys(),...current.keys()])) {
    emit('extension',{hostKind:'theme',partPath,field:'family',name:'thm15:themeFamily'},old.get(partPath),current.get(partPath));
  }
  if (base.source===live.source) return;
  function index(ast: PresentationSnapshot, hosts: Map<string,string>) {
    const records = new Map<string,ComparisonExtension>();
    for (const record of ast.source?.comparisonExtensions ?? []) {
      signal?.throwIfAborted();
      if (hosts.get(record.partPath)!==record.hostKind) continue;
      records.set(JSON.stringify([record.partPath,record.key,record.position]),record);
    }
    return records;
  }
  const left = index(base,previousHosts), right = index(live,currentHosts);
  for (const key of new Set([...left.keys(),...right.keys()])) {
    signal?.throwIfAborted();
    const l = left.get(key), r = right.get(key);
    const entry = r ?? l;
    if (!entry) continue;
    const {partPath,hostKind,hostShapeId,parent,name,position} = entry;
    emit('extension',{partPath,hostKind,...(hostShapeId ? {hostShapeId}:{}),parent,name,position},
      l?.fingerprint,r?.fingerprint);
  }
}
